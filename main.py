# -*- coding: utf-8 -*-
"""main.py - 시작점 (python main.py 로 실행 / exe 로 묶을 때의 진입 파일)

[역할] 프로그램 전체 흐름을 맡는다.
       1) 저장된 경로 적용(storage.init_saved_state)  2) 출력 모으기(sys.stdout/stderr -> ui_log._Tee -> 처리 현황 창)
       3) 첫 화면(ui_main) -> 엑셀 실행 점검(excel_io) -> 파일 읽기(engine.load_all) -> 고정값 입력(ui_pin)
          -> 전체 처리(engine.run, 엑셀은 excel_io.ExcelSession) -> 처리 현황 창(ui_log) -> 결과 요약 -> 다시 첫 화면
       4) python main.py --cli : 통합 출력(일지 전체 시트 -> 결과 엑셀)을 창 없이 콘솔로 실행 (logsheet_console)
[이 파일을 고치는 경우] 실행 순서나 흐름(예: 실행 전 점검 단계 추가), 처리 결과 요약 문구를 바꿀 때.
[불러다 쓰는 파일] 없음 (시작점)
[이 파일이 부르는 파일] 나머지 모든 파일
[폴더 구조] 파일은 폴더로 나뉘어 있다. 모듈 이름과 import 문은 그대로이고, 아래 '검색 경로 넣기'가 폴더들을 파이썬이 찾게 한다.
       main.py, build_exe.bat   프로그램 폴더 바로 아래 (시작점)
       config/  settings.py, specs.py                          설정값, 항목 표와 값 변환
       data/    storage.py, excel_io.py                        JSON 저장·불러오기, 엑셀(COM)
       core/    engine*.py, pin_period.py, stop_run.py         거리 배분·구간 계산·구간 단위 중단 (engine 은 engine_*.py 로 나뉨)
       ui/      ui_main, ui_pin*, ui_log, ui_screen, ui_paths, widgets, winutil   화면 (ui_pin 은 ui_pin_*.py 로 나뉨)
       tests/   동작 고정 시험 (python tests\\run_all_tests.py)
       (폴더 이름을 engine 으로 하지 않은 이유: engine.py 와 이름이 같으면 'import engine' 이 폴더를 가리킬 수 있다 -> core)
"""
import os
import sys
import traceback

# ---- 검색 경로 넣기 (폴더 구조 때문에 필요) -------------------------------------------------
# 폴더로 나눠도 'import settings' 처럼 모듈 이름만 쓰므로, 아래 폴더들을 sys.path 맨 앞에 넣는다.
#  - 맨 앞에 넣는 이유: 예전 위치(프로그램 폴더 바로 아래)에 옛 사본이 남아 있어도 새 폴더의 파일이 먼저 쓰이게 하려는 것이다.
#  - exe(PyInstaller)로 묶인 실행에서는 모듈이 이미 exe 안에 들어 있으므로 하지 않는다. (빌드 때는 build_exe.bat 의 --paths 가 같은 일을 한다)
_APP_FOLDERS = ('config', 'data', 'core', 'ui')
if not getattr(sys, 'frozen', False):
    _ROOT = os.path.dirname(os.path.abspath(__file__))
    for _name in reversed(_APP_FOLDERS):
        _p = os.path.join(_ROOT, _name)
        if os.path.isdir(_p) and _p not in sys.path:
            sys.path.insert(0, _p)
import settings
from engine import _RUN_REPORT, load_all, parse_mileage_data, run
from excel_io import ExcelSession, _prepare_excel
from logsheet_console import cli_main
from specs import _SETTING_DEFAULTS
from storage import init_saved_state, _init_saved_settings, _init_saved_ui, load_pinned_history, merge_pinned, remember_run_date, save_log_atomic, save_last_run
from ui_log import _LogHub, _Tee, _open_log_window
from ui_main import ask_runtime_settings
from ui_pin import PIN_BACK, PIN_CANCEL, ask_pinned_values
import ui_pin as _ui_pin
from winutil import _LAST_WIN_POS, _SETTINGS_UI, _close_settings_ui, _keep_original_ui


_STATUS_TEXT = {'ok': '성공', 'dry': '미리보기(저장 안 함)', 'nodata': '일지 없음(계산 안 함)', 'fail': '실패'}


def _print_run_summary(done_cnt, skipped):
    """처리 결과를 출력한다. 이미 처리된 구간을 다시 계산(마지막 구간 갱신 등)했다면 그 결과를 따로 보여 준다.
    반환: None 또는 (다시 계산한 구간 수, 그중 성공 수)  -> 처리 현황 창 상단 문구에 사용."""
    rows = list(_RUN_REPORT.get('refreshed') or [])
    ok_n = sum(1 for r in rows if r[2] == 'ok')
    new_n = max(done_cnt - ok_n, 0)                  # 새로 처리한 구간 = 전체 성공 - 다시 계산해서 성공한 구간
    print(f"\n총 {done_cnt}건의 주유 주기가 성공적으로 수정되었습니다." + (f" (새로 처리 {new_n}건 + 다시 계산 {ok_n}건)" if rows else ""))
    print(f"이미 처리되어 스킵한 주유 주기: {skipped}건")
    if not rows:
        if settings.REPROCESS_LAST_PERIOD:
            print("\n[마지막 구간 갱신 결과] 다시 계산한 구간이 없습니다. (일지가 있는 구간이 없거나 앞 구간에서 중단됨 - 위의 [재갱신]/[알림] 줄을 확인하세요)")
        return (0, 0) if settings.REPROCESS_LAST_PERIOD else None
    count = {}
    for _c, _k, st, _why in rows:
        count[st] = count.get(st, 0) + 1
    print(f"\n{'='*75}")
    print(f" [다시 계산한 구간 결과] 대상 {len(rows)}구간 | " + " | ".join(f"{_STATUS_TEXT.get(k, k)} {v}건" for k, v in count.items()))
    print(f"{'='*75}")
    for car, key, st, why in rows:
        mark = '✔' if st == 'ok' else ('·' if st == 'dry' else '✖')
        print(f"  {mark} {car}  {key}  [{why}]  -> {_STATUS_TEXT.get(st, st)}")
    return (len(rows), ok_n)


def _stash_pin_draft(pinned):
    """엑셀 경고로 되돌아갈 때를 위해, 입력했던 운행거리 고정값 {차량: {날짜: km}} 를 고정값 입력 창이 다시 열릴 때 복원할 줄로 보관한다."""
    draft = getattr(_ui_pin, '_PIN_DRAFT', None)
    if draft is not None:
        draft[:] = [(str(c), str(d), str(v)) for c, dd in sorted(pinned.items()) for d, v in sorted(dd.items())]


def _clear_pin_draft():
    draft = getattr(_ui_pin, '_PIN_DRAFT', None)
    if draft is not None:
        draft.clear()


def _reopen_pin_resume(resume):
    """메인 화면을 다시 활성화하되, 곧바로 운행거리 고정값 입력 창까지 다시 열도록 하는 resume 함수를 만든다."""
    return lambda: resume(reopen_pin=True)


def _split_key(key):
    """처리 로그의 구간 키 '2026-10-08_to_2026-10-15' -> ('2026-10-08', '2026-10-15'). 형식이 다르면 ('', '')"""
    s, sep, e = str(key).partition('_to_')
    return (s, e) if sep else ('', '')


def _new_period_items(before, processed, refreshed_rows):
    """이번 실행에서 실제로 처리한 (차량, 시작일, 끝일) 목록.  before: 실행 전 {차량: set(구간 키)}, processed: 실행 후 {차량: [구간 키]},
    refreshed_rows: 이미 처리돼 있던 구간을 다시 계산한 내역 [(차량, 구간 키, 상태, 사유), ...] (상태 'ok' 만 셈)"""
    out = set()
    for car, keys in processed.items():
        old = before.get(car, set())
        for k in keys:
            if k not in old:
                out.add((str(car),) + _split_key(k))
    for row in refreshed_rows:
        if len(row) >= 3 and row[2] == 'ok':
            out.add((str(row[0]),) + _split_key(row[1]))
    return sorted(x for x in out if all(x))


def _main_impl(hub):
    _init_saved_settings()                 # 코드 기본 설정값 기억 + 저장된 설정값 적용
    _init_saved_ui()                       # 코드 기본 화면 설정 기억 + 저장된 화면 설정 적용
    if not _keep_original_ui():            # 실행구간 날짜는 한 번 쓰는 값: 예전에 저장돼 있던 날짜가 있어도 비운 채로 시작한다 (실행했던 날짜는 [날짜 이력]에서 불러옴)
        settings.FORCE_PERIOD_DATE = _SETTING_DEFAULTS.get('FORCE_PERIOD_DATE', '')
    notice = ''
    cars = []                              # 실행 설정 창과 공유하는 차량 목록 (경로를 바꾸면 창에서 갱신)
    try:
        cars = sorted(parse_mileage_data(settings.FILES['mileage_file']).keys())
    except Exception as e:
        notice = f"운행거리 파일을 읽지 못했습니다: {e}\n[경로 입력]에서 경로를 확인하세요."
    pinned = {}
    loaded = {}
    excel_draft = False                    # 엑셀 경고 뒤 되돌아가려고 고정값 입력 줄을 보관해 둔 상태인지

    def loader():
        """설정 창의 [운행거리 고정]에서 호출: 파일을 읽어 (mileage, 오류문구) 반환."""
        processed_, mileage_, err_ = load_all()
        if not err_:
            loaded['processed'], loaded['mileage'] = processed_, mileage_
        return mileage_, err_

    resume = None
    while True:                            # 처리가 끝나도 메인 화면(설정 창)으로 돌아와 계속 사용할 수 있게 하는 반복
        loaded.clear()
        if resume is None:
            _close_settings_ui()
            ret_ = ask_runtime_settings(cars, notice, loader)         # 실행 설정 창 (기본값 = 코드 설정값)
        else:
            ret_ = resume()                                           # 뒤에 남아 있던 메인 화면을 다시 활성화
        resume = None
        action, pinned = ret_ if isinstance(ret_, tuple) else (ret_, {})
        if action == 'rebuild':            # [화면 설정]에서 확인 -> 새 크기·색상으로 메인 화면을 다시 만든다
            if settings.CENTER_MAIN_WINDOW:
                _LAST_WIN_POS.clear()      # 크기가 바뀌었을 수 있으니 중앙에 다시 배치
            continue
        if action == 'cancel':
            print("[안내] 종료: 아무 작업 없이 종료합니다.")
            return

        # 안전장치: 실행 전에 엑셀이 열려 있는지 감지 (설정 창의 v 표시로 켜고 끔)
        # 미리보기(DRY_RUN)는 엑셀에 아무것도 저장하지 않으므로, 엑셀이 열려 있어도 확인·종료 없이 그대로 실행한다.
        if settings.DRY_RUN and settings.EXCEL_SAFETY_CHECK:
            print("[안내] 미리보기(DRY_RUN)라서 엑셀이 열려 있는지는 확인하지 않고 바로 실행합니다. (열려 있는 엑셀은 건드리지 않습니다)")
        if settings.EXCEL_SAFETY_CHECK and not settings.DRY_RUN and not _prepare_excel(_SETTINGS_UI.get('win')):
            if action is None:             # tkinter 없음 -> 돌아갈 화면이 없으므로 종료
                return
            resume = _SETTINGS_UI.get('resume')   # 메인 화면(기본 설정 창)으로 돌아감
            if resume is not None and action == 'pin' and pinned and not _keep_original_ui():
                # 고정값을 입력하고 [실행]한 뒤 엑셀 경고가 뜬 경우: 입력값을 그대로 둔 채 운행거리 고정값 입력 창으로 곧바로 돌아간다.
                # (엑셀을 닫고 다시 [실행]만 누르면 됨 - 설정값과 고정값을 처음부터 다시 입력하지 않는다)
                _stash_pin_draft(pinned)
                excel_draft = True
                resume = _reopen_pin_resume(resume)
                print("[안내] 입력한 운행거리 고정값을 유지한 채 고정값 입력 창으로 돌아갑니다. 엑셀을 닫은 뒤 [실행]을 다시 눌러 주세요.")
            hub.buffer.clear()
            hub.sink = None
            notice = ''
            continue

        if excel_draft:                                    # 엑셀 점검을 통과했으니 보관해 둔 입력 줄은 더 필요 없다
            _clear_pin_draft()
            excel_draft = False

        if action == 'pin' and 'mileage' in loaded:      # 설정 창 위에서 고정값 입력까지 끝난 경우
            processed, mileage = loaded['processed'], loaded['mileage']
        else:
            processed, mileage, err = load_all()
            if err:
                print(f"[오류] {err}")
                if action is None:         # tkinter 없음 -> 창에서 고칠 수 없으므로 종료
                    return
                _close_settings_ui()
                notice = f"{err}\n[경로 입력]에서 경로를 확인하세요."
                continue
            notice = ''
            cars[:] = sorted(mileage.keys())
            if action is None:             # tkinter 없음 -> 콘솔에서 y/n 질문
                pinned = ask_pinned_values(mileage)
            elif action == 'pin':          # (안전장치) 설정 창에서 입력이 안 이뤄졌다면 여기서 입력 창을 연다
                res = ask_pinned_values(mileage, ask_first=False, parent=_SETTINGS_UI.get('win'))
                if res == PIN_BACK:
                    continue
                if res == PIN_CANCEL:
                    print("[안내] 종료: 아무 작업 없이 종료합니다.")
                    return
                pinned = res
            else:
                pinned = {}                # [실행] -> 고정 없이 기존 방식

        if pinned:
            if settings.ONLY_CARS is not None:
                for c in list(pinned):
                    if c not in settings.ONLY_CARS:
                        print(f"[경고] 고정값 차량 {c} 는 ONLY_CARS 에 없어 무시합니다.")
                        del pinned[c]
            hist = merge_pinned(load_pinned_history(), pinned)
            try:
                save_log_atomic(settings._pinned_history_file(), hist)
            except OSError as e:
                print(f"[경고] 고정값 내역 저장 실패: {e}")
            print(f"[안내] 고정값 적용: {pinned}")

        if (settings.FORCE_PERIOD_DATE and settings.ONLY_CARS and len(settings.ONLY_CARS) == 1       # run() 이 실행구간 날짜를 실제로 쓰는 조건과 같음
                and not _keep_original_ui()):
            car_ = next(iter(settings.ONLY_CARS))
            try:
                remember_run_date(car_, settings.FORCE_PERIOD_DATE)                                   # 고정값 이력처럼 실행하는 날짜를 이력에 남긴다
                print(f"[안내] 실행 날짜 기록: {car_} {settings.FORCE_PERIOD_DATE}")
            except OSError as e:
                print(f"[경고] 실행 날짜 기록 저장 실패: {e}")

        print(f"[안내] 경로: 운행거리={settings.FILES['mileage_file']} | 거리표={settings.FILES['distance_table']} | 로그={settings.FILES['log_file']} | 일지폴더={settings.TARGET_BASE_DIR}")
        print(f"[안내] DRY_RUN={settings.DRY_RUN}, BASE_SEED={settings.BASE_SEED}, STRICT_CAP={settings.STRICT_CAP}, ONLY_CARS={settings.ONLY_CARS}, 마지막 구간 재갱신={settings.REPROCESS_LAST_PERIOD}, 강제 실행 날짜={settings.FORCE_PERIOD_DATE or '없음'}")
        if (settings.REPROCESS_LAST_PERIOD or settings.FORCE_PERIOD_DATE) and settings.BASE_SEED is not None:
            print("[안내] 난수 시드(BASE_SEED)가 지정돼 있어 다시 계산해도 매번 같은 값이 나옵니다. 값을 바꾸려면 시드를 비우세요.")

        log_win = _open_log_window(hub)      # 처리 현황 창(전체 로그 실시간 표시). tkinter 가 없으면 콘솔만
        done_cnt = skipped = 0
        error_text = None
        refresh_info = None
        before_keys = {c: set(v) for c, v in processed.items()}      # 실행 전 처리 현황 (이번 실행에서 새로 처리한 구간을 가려내기 위해)
        try:
            with ExcelSession() as xl:                       # 엑셀은 처리 1회마다 1번만 실행
                done_cnt, skipped = run(xl, mileage, processed, pinned)
            xl = None                                        # 처리가 끝나면 엑셀 참조를 놓는다 (엑셀 프로세스가 남지 않도록)
            refresh_info = _print_run_summary(done_cnt, skipped)
        except Exception:
            error_text = traceback.format_exc()
            print(f"\n[오류] 처리 중 예외가 발생해 중단되었습니다:\n{error_text}")
        if not settings.DRY_RUN and not _keep_original_ui():
            try:                                             # 이번 실행에서 처리한 (차량, 구간)을 남겨 둔다 -> 고정값 창의 [마지막 처리 조회]
                items_ = _new_period_items(before_keys, processed, list(_RUN_REPORT.get('refreshed') or []))
                if items_:
                    save_last_run(items_, pins=pinned)               # 이번 실행에서 적용한 고정값도 함께 남긴다 -> [마지막 처리 조회]가 그 값만 보여 준다
                    print(f"[안내] 마지막 처리 기록 저장: 구간 {len(items_)}개 (차량 {len({i[0] for i in items_})}대)")
            except OSError as e_:
                print(f"[경고] 마지막 처리 기록 저장 실패: {e_}")
        if log_win is not None:
            log_win.finish(done_cnt, skipped, error_text, refresh_info)     # [닫기]를 누를 때까지 창 유지

        # 현황 창을 닫아도 프로그램은 끝내지 않고 메인 화면으로 돌아간다. (종료는 메인 화면의 [종료])
        if action is None:                   # tkinter 가 없으면 1회 처리 후 종료
            break
        resume = _SETTINGS_UI.get('resume')
        if resume is None:
            break
        hub.buffer.clear()                   # 다음 처리의 현황 창에는 그 처리의 로그만 보이도록 비움
        hub.sink = None
        notice = ''


def main():
    """모든 print/오류 출력을 _LogHub 에 모아 두었다가 처리 현황 창에 보여 준다."""
    init_saved_state()                     # 저장된 경로 적용 (원래는 파일을 불러오는 순간 자동 실행되던 두 줄. 출력은 처리 현황 창에 모으기 전이라 콘솔에만 나온다)
    if '--cli' in sys.argv[1:]:            # 통합 출력을 창 없이 콘솔에서 실행: python main.py --cli (처리 현황 창은 쓰지 않는다)
        sys.exit(cli_main())
    hub = _LogHub()
    old_out, old_err = sys.stdout, sys.stderr
    sys.stdout, sys.stderr = _Tee(old_out, hub), _Tee(old_err, hub)
    try:
        _main_impl(hub)
    finally:
        sys.stdout, sys.stderr = old_out, old_err
        _close_settings_ui()                 # 뒤에 남겨 둔 메인 화면(설정 창) 정리


if __name__ == '__main__':
    main()
