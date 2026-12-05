# -*- coding: utf-8 -*-
"""test_last_run.py - 실행이 끝나면 "이번에 처리한 (차량, 구간)" 이 마지막 처리 기록 JSON 에 남는지 확인한다. ([마지막 처리 조회]의 자료)
(1) main._new_period_items : 실행 전/후 처리 현황 비교 + 다시 계산한 구간(refreshed)로 이번 실행의 구간 목록 만들기
(2) main 흐름 : 처리한 구간이 있을 때만 저장(이전 기록은 덮어씀) / 아무것도 처리 안 하면 이전 기록 유지 / 미리보기(DRY_RUN)는 저장 안 함 /
                 처리 중 예외가 나도 그때까지 처리한 구간은 저장 / 같은 차량의 여러 구간을 한꺼번에 처리하면 모두 저장
실제 엑셀·화면·설정 파일은 건드리지 않는다(임시 폴더와 시험용 껍데기만 사용).
사용:  python test_last_run.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, io, os, shutil, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
for _k in ('DRIVINGLOG_NO_ICON', 'DRIVINGLOG_ORIGINAL_UI'): os.environ.pop(_k, None)
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

import settings, storage, winutil
tmp = tempfile.mkdtemp()
saved_log = settings.FILES['log_file']
settings.FILES['log_file'] = os.path.join(tmp, 'log.json')
CALLS = {'effect': None}
def _stub(name, src):
    m = types.ModuleType(name); exec(src, m.__dict__); sys.modules[name] = m; return m
sys.modules['__calls__'] = CALLS
eng = _stub('engine', """
_RUN_REPORT = {'refreshed': []}
MIL = {'1799': {'info': {'name': 'a', 'fuel_cap': 50.0}, 'records': []}}
PROCESSED = {}
def parse_mileage_data(p): return MIL
def load_all(): return PROCESSED, MIL, None
def run(xl, mileage, processed, pinned=None):
    import sys
    fx = sys.modules['__calls__']['effect']
    if fx: fx(processed, _RUN_REPORT)
    return 0, 0
""")
_stub('excel_io', "class ExcelSession:\n    def __enter__(self): return object()\n    def __exit__(self, *a): return False\ndef _prepare_excel(parent=None): return True")
_stub('ui_log', """
class _LogHub:
    def __init__(self): self.buffer = []; self.sink = None
    def add(self, t): self.buffer.append(t)
class _Tee:
    def __init__(self, stream, hub): self.stream, self.hub = stream, hub
    def write(self, t):
        self.stream.write(t); self.hub.add(t); return len(t)
    def flush(self): pass
    def isatty(self): return False
def _open_log_window(hub): return None
""")
_stub('ui_pin', "PIN_BACK = '__BACK__'\nPIN_CANCEL = '__CANCEL__'\n_PIN_DRAFT = []\ndef ask_pinned_values(*a, **k): return {}")
_stub('ui_paths', "_PATH_SAVE_MSG = []\ndef ask_paths(p): return None")
_stub('ui_main', "def ask_runtime_settings(*a, **k): return None")
import main
main._open_log_window = lambda hub: None
def fake_resume(reopen_pin=False): return ('cancel', {})
def fake_ask(cars, notice='', loader=None):
    winutil._SETTINGS_UI.update(win=object(), resume=fake_resume)
    return ('run', {})
main.ask_runtime_settings = fake_ask

def run_main(effect, dry_run=False, processed_before=None):
    eng.PROCESSED.clear(); eng.PROCESSED.update({c: list(v) for c, v in (processed_before or {}).items()})
    eng._RUN_REPORT['refreshed'] = []
    CALLS['effect'] = effect
    saved = (settings.DRY_RUN, settings.EXCEL_SAFETY_CHECK, settings.FORCE_PERIOD_DATE, settings.ONLY_CARS)
    settings.DRY_RUN, settings.EXCEL_SAFETY_CHECK, settings.FORCE_PERIOD_DATE, settings.ONLY_CARS = dry_run, False, '', None
    buf, old = io.StringIO(), sys.stdout
    try:
        sys.stdout = buf
        with contextlib.suppress(Exception): winutil._SETTINGS_UI.clear()
        main._main_impl(main._LogHub())
    finally:
        sys.stdout = old
        settings.DRY_RUN, settings.EXCEL_SAFETY_CHECK, settings.FORCE_PERIOD_DATE, settings.ONLY_CARS = saved
    return buf.getvalue()
def reset_file():
    p = storage._last_run_file()
    if os.path.exists(p): os.remove(p)

# ---------- (1) 순수 함수 ----------
new = main._new_period_items({'1799': {'2026-10-01_to_2026-10-08'}}, {'1799': ['2026-10-01_to_2026-10-08', '2026-10-08_to_2026-10-15', '2026-10-15_to_2026-10-22'], '4474': ['2026-10-01_to_2026-10-09']}, [])
check('실행 전/후 비교: 새로 처리한 구간만(같은 차량 2개 구간 + 다른 차량), 차량·날짜 순', new == [('1799', '2026-10-08', '2026-10-15'), ('1799', '2026-10-15', '2026-10-22'), ('4474', '2026-10-01', '2026-10-09')], str(new))
new = main._new_period_items({'1799': {'2026-10-01_to_2026-10-08'}}, {'1799': ['2026-10-01_to_2026-10-08']}, [('1799', '2026-10-01_to_2026-10-08', 'ok', '다시 계산'), ('4474', '2026-10-01_to_2026-10-09', 'fail', 'x'), ('4474', '2026-10-09_to_2026-10-20', 'dry', 'x')])
check('이미 처리돼 있던 구간을 다시 계산한 것(refreshed)은 성공(ok)한 것만 포함', new == [('1799', '2026-10-01', '2026-10-08')], str(new))
check('아무것도 새로 처리하지 않았으면 빈 목록', main._new_period_items({'1799': {'a_to_b'}}, {'1799': ['a_to_b']}, []) == [])
check('형식이 이상한 구간 키는 건너뜀', main._new_period_items({}, {'1799': ['이상한키']}, []) == [])

# ---------- (2) main 흐름 ----------
reset_file()
def fx_two(processed, report):
    processed.setdefault('1799', []).extend(['2026-10-08_to_2026-10-15', '2026-10-15_to_2026-10-22'])       # 오랫동안 안 돌려서 같은 차량 2개 구간을 한꺼번에
    processed.setdefault('4474', []).append('2026-10-01_to_2026-10-09')
out = run_main(fx_two, processed_before={'1799': ['2026-10-01_to_2026-10-08']})
lr = storage.load_last_run()
check('같은 차량 2개 구간 + 다른 차량 1개를 한꺼번에 처리하면 모두 마지막 처리 기록에 저장(이미 처리돼 있던 구간은 제외)',
      lr and lr['items'] == [('1799', '2026-10-08', '2026-10-15'), ('1799', '2026-10-15', '2026-10-22'), ('4474', '2026-10-01', '2026-10-09')] and lr['when'], str(lr))
check('저장 안내 문구가 출력됨', '마지막 처리 기록 저장: 구간 3개 (차량 2대)' in out, out.strip()[-160:])
check('기록 파일은 처리 로그와 같은 폴더에 생김', os.path.dirname(storage._last_run_file()) == os.path.dirname(settings.FILES['log_file']) and os.path.isfile(storage._last_run_file()))

before = storage.load_last_run()
run_main(lambda p, r: None, processed_before={'1799': ['a_to_b']})
check('아무것도 처리하지 않은 실행은 이전 기록을 그대로 둠', storage.load_last_run() == before)

def fx_one(processed, report):
    processed.setdefault('5555', []).append('2026-10-30_to_2026-11-05')
run_main(fx_one)
lr = storage.load_last_run()
check('다음 실행에서 처리한 구간이 이전 기록을 덮어씀(마지막 실행분만 남음)', lr['items'] == [('5555', '2026-10-30', '2026-11-05')], str(lr))

reset_file()
run_main(fx_two, dry_run=True)
check('미리보기(DRY_RUN)는 저장하지 않음', storage.load_last_run() is None)

def fx_refresh(processed, report):
    report['refreshed'] = [('1799', '2026-10-08_to_2026-10-15', 'ok', '고정값'), ('1799', '2026-10-15_to_2026-10-22', 'fail', '오류')]
run_main(fx_refresh, processed_before={'1799': ['2026-10-08_to_2026-10-15', '2026-10-15_to_2026-10-22']})
check('이미 처리된 구간을 고정값 등으로 다시 계산해 성공한 것도 마지막 처리에 포함(실패한 것은 제외)', storage.load_last_run()['items'] == [('1799', '2026-10-08', '2026-10-15')], str(storage.load_last_run()))

reset_file()
def fx_error(processed, report):
    processed.setdefault('1799', []).append('2026-10-08_to_2026-10-15')
    raise RuntimeError('중간에 오류')
out = run_main(fx_error)
check('처리 중 예외가 나도 그때까지 처리한 구간은 저장', storage.load_last_run() and storage.load_last_run()['items'] == [('1799', '2026-10-08', '2026-10-15')] and '중단되었습니다' in out)

reset_file()
os.environ['DRIVINGLOG_ORIGINAL_UI'] = '1'
run_main(fx_two)
os.environ.pop('DRIVINGLOG_ORIGINAL_UI', None)
check('원본 비교용 스위치(ORIGINAL_UI)에서는 새 기록을 만들지 않음(예전과 같음)', storage.load_last_run() is None)

# 저장 실패해도 처리는 계속
reset_file()
orig_save = main.save_last_run
def boom(items, when=None): raise OSError('디스크가 가득 참')
main.save_last_run = boom
out = run_main(fx_two)
main.save_last_run = orig_save
check('기록 저장에 실패해도(OSError) 경고만 출력하고 계속 진행', '마지막 처리 기록 저장 실패' in out and '디스크가 가득 참' in out)

settings.FILES['log_file'] = saved_log
shutil.rmtree(tmp, ignore_errors=True)
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
