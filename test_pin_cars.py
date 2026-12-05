# -*- coding: utf-8 -*-
"""test_pin_cars.py - 고정값 입력(구간 조회로 입력 포함)이 첫 화면 '처리 차량' 선택과 무관하게 동작하는지 확인한다.
(먼저 patch_pin_cars.py 로 main.py / engine.py 를 고쳐야 통과한다)
- 처리 차량 A 만 골랐는데 다른 차량 B 의 고정값을 넣어도 B 의 "고정한 날짜가 속한 구간"만 처리되고, B 의 다른 구간은 건드리지 않는다
- 처리 차량 선택이 '전체'이거나 B 를 고른 경우, 고정값이 없는 경우는 예전과 같다
- 마지막 구간 갱신·강제 실행 날짜는 처리 차량으로 고른 차량에만 적용된다
- patch_pin_cars.py 의 안전장치(예상과 다른 파일은 건드리지 않음, 두 번 실행해도 안전, 줄바꿈(CRLF) 유지)
엑셀·실제 일지·실제 로그는 건드리지 않는다(가짜 함수와 임시 폴더만 사용).
사용:  python test_pin_cars.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, io, os, shutil, subprocess, sys, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import settings, engine
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

patched = 'pin_only' in open(os.path.join(HERE, 'engine.py'), encoding='utf-8').read()
check("engine.py 에 패치가 적용되어 있음 (아니면 먼저 python patch_pin_cars.py)", patched)

def rec(date, odo): return {'date': date, 'odo': float(odo), 'is_start_marker': False}
DATES = ['2026-09-01', '2026-09-15', '2026-10-01', '2026-10-15']
def car(name): return {'info': {'name': name, 'fuel_cap': 50.0}, 'records': [rec(d, 1000 + 100 * i) for i, d in enumerate(DATES)]}
def mileage(): return {'1799': car('A차'), '4474': car('B차')}
LOG_DATES = sorted(set(DATES + ['2026-09-02', '2026-09-10', '2026-09-20', '2026-09-25', '2026-10-05', '2026-10-10']))   # 시작·종료일 일지도 있어야 '마지막 구간 갱신' 대상이 됨
CALLS, SAVED = [], []
engine.find_car_folder = lambda c: ('/x/' + c) if c not in NOFOLDER else None
engine.collect_log_files = lambda folder, c, year: [{'date': d} for d in LOG_DATES]
def fake_update(xl, c, s, e, so, eo, fuel, is_initial, eff, pinned_dates=None, **k):
    CALLS.append((c, s, e, dict(pinned_dates or {}))); return 'ok'
engine.update_existing_logs = fake_update
engine.save_log_atomic = lambda path, data: SAVED.append(1)
NOFOLDER = set()
KEYS = {c: [f"{DATES[i]}_to_{DATES[i + 1]}" for i in range(3)] for c in ('1799', '4474')}
def go(only, pinned, processed=None, reprocess=False, force='', nofolder=()):
    global NOFOLDER
    NOFOLDER = set(nofolder); CALLS.clear(); SAVED.clear()
    sv = (settings.ONLY_CARS, settings.REPROCESS_LAST_PERIOD, settings.FORCE_PERIOD_DATE)
    settings.ONLY_CARS, settings.REPROCESS_LAST_PERIOD, settings.FORCE_PERIOD_DATE = only, reprocess, force
    proc = processed if processed is not None else {}
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            ret = engine.run(None, mileage(), proc, pinned)
    finally:
        settings.ONLY_CARS, settings.REPROCESS_LAST_PERIOD, settings.FORCE_PERIOD_DATE = sv
    return buf.getvalue(), proc, ret
def periods(c): return [(s, e) for (cc, s, e, _p) in CALLS if cc == c]
def key(s, e): return f"{s}_to_{e}"

PIN_B = {'4474': {'2026-09-20': 30}}
if patched:
    out, proc, ret = go({'1799'}, PIN_B)
    check("처리 차량 A 만 골라도 B 의 고정값 구간(09-15~10-01) 한 건만 처리하고, B 의 나머지 구간은 건드리지 않음", periods('4474') == [('2026-09-15', '2026-10-01')] and len(periods('1799')) == 3, str(CALLS))
    check("그 구간에는 고정값이 그대로 전달됨", [p for (c, s, e, p) in CALLS if c == '4474'] == [{'2026-09-20': 30}])
    check("처리 로그에도 B 는 그 구간만 기록되고 A 는 3구간 모두 기록됨", proc.get('4474') == [KEYS['4474'][1]] and proc.get('1799') == KEYS['1799'], str(proc))
    check("처리 현황 글: 총 주유 구간 4건(A 3 + B 1), B 는 '처리 차량이 아니므로 고정값이 있는 구간 1건만 처리' 안내, 차량 작업 진입 줄은 그대로",
          '총 주유 구간: 4건' in out and '처리 차량이 아니므로 고정값이 있는 구간 1건만 처리' in out and '[B차 - 4474] 차량 작업 진입' in out and '[A차 - 1799] 차량 작업 진입' in out, out[:400])
    check("진행률 표시가 4건 기준으로 끝까지 계산됨(100.0%)", '[100.0%] (4/4) [B차 - 4474]' in out, [l for l in out.splitlines() if '4/4' in l][:1])

    out, proc, ret = go(None, PIN_B)
    check("처리 차량 '전체'(None): 예전처럼 두 차량 모두 모든 구간 처리(6건), 고정값 전용 안내 없음", len(CALLS) == 6 and '처리 차량이 아니므로' not in out and '총 주유 구간: 6건' in out, str(len(CALLS)))
    out, proc, ret = go({'4474'}, PIN_B)
    check("처리 차량으로 B 를 고른 경우: B 의 모든 구간 처리, A 는 처리하지 않음(예전과 같음)", len(periods('4474')) == 3 and periods('1799') == [] and '처리 차량이 아니므로' not in out)
    out, proc, ret = go({'1799'}, {})
    check("고정값이 없으면 선택한 A 만 처리하고 B 는 나타나지도 않음(예전과 같음)", len(periods('1799')) == 3 and periods('4474') == [] and '4474' not in out and '총 주유 구간: 3건' in out)
    out, proc, ret = go({'1799'}, {'4474': {}})
    check("고정값 칸이 비어 있는 차량은 처리 대상에 넣지 않음", periods('4474') == [] and '4474' not in out)

    # 이미 처리된 구간 + 고정값 -> 다시 계산(원래 규칙), 같은 차량의 다른 미처리 구간은 건드리지 않음
    out, proc, ret = go({'1799'}, PIN_B, processed={'4474': [KEYS['4474'][1]]})
    check("B 의 고정값 구간이 이미 처리돼 있어도 고정값 때문에 다시 계산함, B 의 미처리 구간(1번째·3번째)은 그대로 둠", periods('4474') == [('2026-09-15', '2026-10-01')] and '고정값 적용' not in out and '고정값 {' in out, [l for l in out.splitlines() if '고정값' in l][:2])

    # 마지막 구간 갱신은 고른 차량에만
    allp = {c: list(KEYS[c]) for c in ('1799', '4474')}
    out, proc, ret = go({'1799'}, {'4474': {'2026-09-05': 20}}, processed=allp, reprocess=True)
    check("마지막 구간 갱신: 고른 차량 A 는 마지막 구간만 다시 계산하고, 고르지 않은 B 는 고정값 구간(1구간)만 다시 계산(B 의 마지막 구간은 갱신 안 함)",
          periods('1799') == [('2026-10-01', '2026-10-15')] and periods('4474') == [('2026-09-01', '2026-09-15')], str(CALLS))
    # 강제 실행 날짜는 고른 차량에만 적용되고, 고정값 전용 차량에는 경고도 내지 않음
    out, proc, ret = go({'1799'}, PIN_B, force='2027-01-01')
    check("강제 실행 날짜가 구간에 속하지 않으면 고른 차량 A 에만 경고하고 고정값 전용 차량 B 에는 경고하지 않음", out.count('강제 실행 날짜 2027-01-01 는') == 1 and '강제 실행 날짜 2027-01-01 는 1799' in out, [l for l in out.splitlines() if '강제 실행 날짜 2027' in l])
    # 폴더가 없는 차량 / 구간 밖 고정 날짜
    out, proc, ret = go({'1799'}, PIN_B, nofolder=['4474'])
    check("고정값 전용 차량의 일지 폴더가 없으면 건너뛰고(오류 없이) 진행률 계산이 이어짐", periods('4474') == [] and '[건너뜀] 4474 차량 일지 폴더' in out and len(periods('1799')) == 3)
    out, proc, ret = go({'1799'}, {'4474': {'2027-05-01': 10}})
    check("고정 날짜가 어느 구간에도 속하지 않으면 처리 없이 경고만 하고 A 는 정상 처리", periods('4474') == [] and '고정 날짜 2027-05-01 는 4474 의 어떤 주유 구간에도 속하지 않습니다' in out and len(periods('1799')) == 3 and '총 주유 구간: 3건' in out)

# ---- main.py ----
mtxt = open(os.path.join(HERE, 'main.py'), encoding='utf-8').read()
check("main.py: 처리 차량에 없다는 이유로 고정값을 버리지 않음(del pinned[c] 없음), 안내 문구만 출력", 'del pinned[c]' not in mtxt and "처리 차량 선택과 무관" in mtxt)

# ---- patch_pin_cars.py 안전장치 ----
base_main, base_engine = None, None
bak_m, bak_e = os.path.join(HERE, 'main.py.bak_pincars'), os.path.join(HERE, 'engine.py.bak_pincars')
if os.path.exists(bak_m) and os.path.exists(bak_e):
    base_main, base_engine = open(bak_m, 'rb').read(), open(bak_e, 'rb').read()
elif not patched:
    base_main, base_engine = open(os.path.join(HERE, 'main.py'), 'rb').read(), open(os.path.join(HERE, 'engine.py'), 'rb').read()
if base_main and os.path.exists(os.path.join(HERE, 'patch_pin_cars.py')):
    def sandbox(m, e):
        d = tempfile.mkdtemp(); shutil.copy(os.path.join(HERE, 'patch_pin_cars.py'), d)
        open(os.path.join(d, 'main.py'), 'wb').write(m); open(os.path.join(d, 'engine.py'), 'wb').write(e)
        return d
    def runpatch(d): return subprocess.run([sys.executable, os.path.join(d, 'patch_pin_cars.py')], capture_output=True, text=True, cwd=d)
    d = sandbox(base_main, base_engine); r = runpatch(d)
    after = (open(os.path.join(d, 'main.py'), 'rb').read(), open(os.path.join(d, 'engine.py'), 'rb').read())
    r2 = runpatch(d)
    check("patch_pin_cars.py: 원본 파일에 적용되고(main 1곳·engine 7곳), 원본은 .bak_pincars 로 남고, 두 번째 실행은 '이미 적용'으로 아무것도 안 바꿈",
          r.returncode == 0 and '1곳' in r.stdout and '7곳' in r.stdout and open(os.path.join(d, 'engine.py.bak_pincars'), 'rb').read() == base_engine and r2.stdout.count('이미 적용') == 2
          and (open(os.path.join(d, 'main.py'), 'rb').read(), open(os.path.join(d, 'engine.py'), 'rb').read()) == after, r.stdout[-200:] + r2.stdout[-120:])
    shutil.rmtree(d, ignore_errors=True)
    odd = base_engine.replace('if settings.REPROCESS_LAST_PERIOD:'.encode(), 'if settings.REPROCESS_LAST_PERIOD :  # 수정됨'.encode(), 1)
    d = sandbox(base_main, odd); r = runpatch(d)
    check("예상과 다른 파일(직접 고친 engine.py)이면 아무것도 바꾸지 않고 이유를 알려 줌(main.py 도 그대로)",
          r.returncode == 1 and '고치지 않았습니다' in r.stdout and open(os.path.join(d, 'main.py'), 'rb').read() == base_main and open(os.path.join(d, 'engine.py'), 'rb').read() == odd and not os.path.exists(os.path.join(d, 'main.py.bak_pincars')), r.stdout[-200:])
    shutil.rmtree(d, ignore_errors=True)
    crlf_m, crlf_e = base_main.replace(b'\r\n', b'\n').replace(b'\n', b'\r\n'), base_engine.replace(b'\r\n', b'\n').replace(b'\n', b'\r\n')
    d = sandbox(b'\xef\xbb\xbf' + crlf_m, crlf_e); r = runpatch(d)
    pm, pe = open(os.path.join(d, 'main.py'), 'rb').read(), open(os.path.join(d, 'engine.py'), 'rb').read()
    check("줄바꿈이 CRLF 이고 main.py 에 BOM 이 있어도 그대로 유지하며 고침(LF 만 있는 줄이 생기지 않음)", r.returncode == 0 and pm.startswith(b'\xef\xbb\xbf') and pm.count(b'\n') == pm.count(b'\r\n') and pe.count(b'\n') == pe.count(b'\r\n') and b'pin_only' in pe, r.stdout[-200:])
    shutil.rmtree(d, ignore_errors=True)
else:
    print('건너뜀 | patch_pin_cars.py 안전장치 시험 (패치 전 원본을 찾을 수 없음)')

print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
