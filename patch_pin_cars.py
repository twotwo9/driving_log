# -*- coding: utf-8 -*-
"""patch_pin_cars.py - 고정값 입력으로 실행할 때 첫 화면의 '처리 차량' 선택과 무관하게 고정값 차량을 처리하도록 main.py / engine.py 를 고친다.

[고치는 내용]
  main.py   고정값 차량이 '처리 차량'(ONLY_CARS)에 없으면 고정값을 버리던 부분을 없앤다 (안내 문구만 출력).
  engine.py run(): 처리 차량이 아니어도 고정값이 있는 차량은 "고정한 날짜가 속한 구간만" 처리한다.
            (처리 차량으로 고른 차량은 예전처럼 모든 구간을 처리, 고르지 않은 차량의 다른 구간은 건드리지 않음 / 마지막 구간 갱신·강제 실행 날짜도 고른 차량에만 적용)
[안전장치] 파일의 해당 부분이 예상과 다르면(직접 고치신 경우 등) 아무것도 바꾸지 않고 이유를 알려 준다.
          고치기 전 원본은 main.py.bak_pincars / engine.py.bak_pincars 로 남기고, 고친 뒤 문법 검사에 실패하면 원본으로 되돌린다. 여러 번 실행해도 안전하다.
사용:  python patch_pin_cars.py        (main.py, engine.py 가 있는 프로그램 폴더에서 실행)
"""
import os, py_compile, shutil, sys

HERE = os.path.dirname(os.path.abspath(__file__))

MAIN_EDITS = [(
"""            if settings.ONLY_CARS is not None:
                for c in list(pinned):
                    if c not in settings.ONLY_CARS:
                        print(f"[경고] 고정값 차량 {c} 는 ONLY_CARS 에 없어 무시합니다.")
                        del pinned[c]
""",
"""            if settings.ONLY_CARS is not None:                       # 처리 차량 선택과 무관하게 고정값 차량은 고정한 날짜의 구간만 처리한다 (engine.run)
                for c in sorted(pinned):
                    if c not in settings.ONLY_CARS:
                        print(f"[안내] 고정값 차량 {c} 는 '처리 차량'에 없지만, 고정한 날짜가 속한 구간만 따로 처리합니다. (처리 차량 선택과 무관)")
""")]

ENGINE_EDITS = [
(
"""    target_cars = {
        c: d for c, d in mileage.items()
        if settings.ONLY_CARS is None or c in settings.ONLY_CARS
    }
    total_periods = sum(max(0, len(d['records']) - 1) for d in target_cars.values())
""",
"""    target_cars = {
        c: d for c, d in mileage.items()
        if settings.ONLY_CARS is None or c in settings.ONLY_CARS
    }
    # 처리 차량으로 고르지 않았어도 고정값이 있는 차량은 처리 대상에 넣되, "고정한 날짜가 속한 구간만" 처리한다.
    # (고르지 않은 차량의 다른 구간·마지막 구간 갱신·강제 실행 날짜는 건드리지 않는다 - 구간 조회/고정값 입력 창이 처리 차량 선택과 무관하게 동작하도록)
    pin_only = set()
    for c, d in mileage.items():
        if c not in target_cars and pinned.get(c):
            target_cars[c] = d
            pin_only.add(c)

    def _has_pin(c, j, recs_):
        return any(recs_[j - 1]['date'] <= pd < recs_[j]['date'] for pd in pinned.get(c, {}))

    def _periods_of(c, d):
        recs_ = d['records']
        if c not in pin_only:
            return max(0, len(recs_) - 1)
        return sum(1 for j in range(1, len(recs_)) if _has_pin(c, j, recs_))

    total_periods = sum(_periods_of(c, d) for c, d in target_cars.items())
"""),
(
"""        print(f"\\n▶ [{car_name} - {car_no}] 차량 작업 진입 (구간 {max(0, len(recs)-1)}건)")
""",
"""        print(f"\\n▶ [{car_name} - {car_no}] 차량 작업 진입 (구간 {max(0, len(recs)-1)}건)"
              + (f" - 처리 차량이 아니므로 고정값이 있는 구간 {_periods_of(car_no, data)}건만 처리" if car_no in pin_only else ""))
"""),
(
"""            skipped_periods = max(0, len(recs) - 1)
""",
"""            skipped_periods = _periods_of(car_no, data)
"""),
(
"""        if settings.REPROCESS_LAST_PERIOD:
            def _has_logs(j):""",
"""        if settings.REPROCESS_LAST_PERIOD and car_no not in pin_only:        # 처리 차량으로 고른 차량에만 적용
            def _has_logs(j):"""),
(
"""        if force_on and not any(recs[j - 1]['date'] <= settings.FORCE_PERIOD_DATE < recs[j]['date'] for j in range(1, len(recs))):""",
"""        if force_on and car_no not in pin_only and not any(recs[j - 1]['date'] <= settings.FORCE_PERIOD_DATE < recs[j]['date'] for j in range(1, len(recs))):"""),
(
"""        for i in range(1, len(recs)):
            current_period_idx += 1
""",
"""        for i in range(1, len(recs)):
            if car_no in pin_only and not _has_pin(car_no, i, recs):
                continue                                     # 처리 차량이 아닌 차량은 고정한 날짜가 속한 구간만 처리
            current_period_idx += 1
"""),
(
"""                elif force_on and prev['date'] <= settings.FORCE_PERIOD_DATE < curr['date']:""",
"""                elif force_on and car_no not in pin_only and prev['date'] <= settings.FORCE_PERIOD_DATE < curr['date']:"""),
]

TARGETS = [('main.py', MAIN_EDITS), ('engine.py', ENGINE_EDITS)]


def load(path):
    raw = open(path, 'rb').read()
    bom = raw.startswith(b'\xef\xbb\xbf')
    text = raw[3:].decode('utf-8') if bom else raw.decode('utf-8')
    crlf = '\r\n' in text
    return text.replace('\r\n', '\n'), bom, crlf


def dump(path, text, bom, crlf):
    data = text.replace('\n', '\r\n') if crlf else text
    with open(path, 'wb') as f:
        f.write((b'\xef\xbb\xbf' if bom else b'') + data.encode('utf-8'))


def main():
    plans, problems = [], []
    for name, edits in TARGETS:
        path = os.path.join(HERE, name)
        if not os.path.isfile(path):
            problems.append(f"{name}: 파일이 없습니다. (이 스크립트는 main.py·engine.py 가 있는 폴더에 두고 실행하세요)")
            continue
        text, bom, crlf = load(path)
        new, applied, already = text, 0, 0
        for old, rep in edits:
            if new.count(old) == 1:
                new = new.replace(old, rep)
                applied += 1
            elif new.count(rep) == 1:
                already += 1
            else:
                first = old.strip().splitlines()[0][:70]
                problems.append(f"{name}: 고칠 부분을 찾지 못했습니다 ({new.count(old)}곳 발견) -> {first}")
        plans.append((name, path, text, new, bom, crlf, applied, already))
    if problems:
        print("고치지 않았습니다. (파일은 그대로입니다)")
        for p in problems:
            print(" -", p)
        print("main.py / engine.py 를 직접 고치셨다면 알려 주세요. 그 모양에 맞춰 다시 만들어 드립니다.")
        return 1
    for name, path, text, new, bom, crlf, applied, already in plans:
        if applied == 0:
            print(f"변경 없음 | {name} (이미 적용되어 있음)")
            continue
        bak = path + '.bak_pincars'
        if not os.path.exists(bak):
            shutil.copy2(path, bak)
        dump(path, new, bom, crlf)
        try:
            py_compile.compile(path, doraise=True)
        except py_compile.PyCompileError as e:
            shutil.copy2(bak, path)
            print(f"실패 | {name}: 문법 검사에 실패해 원본으로 되돌렸습니다.\n{e}")
            return 1
        print(f"수정 | {name}: {applied}곳 (원본은 {os.path.basename(bak)})")
    print("끝")
    return 0


if __name__ == '__main__':
    sys.exit(main())
