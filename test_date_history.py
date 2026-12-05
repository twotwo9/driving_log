# -*- coding: utf-8 -*-
"""test_date_history.py - "실행구간 날짜" 이력(저장·불러오기·지우기)과 main.py 의 기록 흐름을 확인한다.
(실제 엑셀·창·설정·일지 파일을 건드리지 않음. engine / excel_io / ui_log / ui_pin / ui_paths 는 시험용 껍데기로 대신한다)
사용:  python test_date_history.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import builtins, contextlib, copy, io, json, os, shutil, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
for _k in ('DRIVINGLOG_NO_ICON', 'DRIVINGLOG_ORIGINAL_UI'): os.environ.pop(_k, None)

CALLS = {'run': [], 'ask': []}
def _stub(name, src):
    m = types.ModuleType(name); exec(src, m.__dict__); sys.modules[name] = m; return m
_stub('engine', """
_RUN_REPORT = {'refreshed': []}
MIL = {'1799': {'info': {'name': 'a', 'fuel_cap': 50.0}, 'records': []}, '4474': {'info': {'name': 'b', 'fuel_cap': 60.0}, 'records': []}}
def parse_mileage_data(p): return MIL
def load_all(): return {}, MIL, None
def run(xl, mileage, processed, pinned=None):
    import settings, sys
    sys.modules['__calls__']['run'].append((settings.FORCE_PERIOD_DATE, settings.ONLY_CARS, settings.DRY_RUN))
    return 0, 0
""")
sys.modules['__calls__'] = CALLS
_stub('excel_io', """
class ExcelSession:
    def __enter__(self): return object()
    def __exit__(self, *a): return False
def _prepare_excel(parent=None): return True
""")
_stub('ui_log', """
class _LogHub:
    def __init__(self): self.buffer = []; self.sink = None
    def add(self, t): self.buffer.append(t)
class _Tee:
    def __init__(self, stream, hub): self.stream, self.hub = stream, hub
    def write(self, t):
        self.stream.write(t); self.hub.add(t); return len(t)             # 진짜 _Tee 처럼 콘솔과 현황 창 양쪽에 보낸다
    def flush(self): pass
    def isatty(self): return False
def _open_log_window(hub): return None
""")
_stub('ui_pin', "PIN_BACK = '__BACK__'\nPIN_CANCEL = '__CANCEL__'\ndef ask_pinned_values(*a, **k): return {}")
_stub('ui_paths', "_PATH_SAVE_MSG = []\ndef ask_paths(p): return None")
import settings, specs, storage, winutil, main

results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra, file=sys.__stdout__)

NAMES = [n for n, _l, _k in specs.SETTING_SPECS]


@contextlib.contextmanager
def sandbox(**kw):
    saved = {n: copy.deepcopy(getattr(settings, n)) for n in NAMES + ['PATH_CONFIG_FILE']}
    files = dict(settings.FILES); tmp = tempfile.mkdtemp()
    settings.PATH_CONFIG_FILE = os.path.join(tmp, 'cfg.json'); settings.FILES['log_file'] = os.path.join(tmp, 'log', 'log.json')
    os.makedirs(os.path.dirname(settings.FILES['log_file']))
    for k, v in kw.items(): setattr(settings, k, v)
    st = [specs._SETTING_DEFAULTS, specs._UI_DEFAULTS, winutil._SETTINGS_UI, winutil._LAST_WIN_POS]
    st_saved = [copy.deepcopy(s) for s in st]
    for s in st: s.clear()
    CALLS['run'].clear(); CALLS['ask'].clear()
    try:
        yield tmp
    finally:
        for n, v in saved.items(): setattr(settings, n, v)
        settings.FILES.clear(); settings.FILES.update(files)
        for s, v in zip(st, st_saved):
            s.clear()
            if isinstance(v, dict): s.update(v)
            else: s.extend(v)
        shutil.rmtree(tmp, ignore_errors=True)


def hist_file(): return storage._run_date_history_file()
def read_hist(): return json.load(open(hist_file(), encoding='utf-8')) if os.path.exists(hist_file()) else None


# ---------------- storage ----------------
with sandbox():
    check('이력 파일이 없으면 빈 이력', storage.load_run_date_history() == {})
    check('이력 파일은 로그 파일과 같은 폴더의 별도 파일', os.path.dirname(hist_file()) == os.path.dirname(settings.FILES['log_file']) and os.path.basename(hist_file()) == '차량운행일지_실행날짜.json', os.path.basename(hist_file()))
    storage.remember_run_date('1799', '2026-10-14', '2026-11-04 10:00')
    storage.remember_run_date('4474', '2026-10-02', '2026-11-04 11:00')
    storage.remember_run_date('1799', '2026-10-20', '2026-11-04 09:00')
    check('차량·날짜·실행 시각이 저장됨', read_hist() == {'1799': {'2026-10-14': '2026-11-04 10:00', '2026-10-20': '2026-11-04 09:00'}, '4474': {'2026-10-02': '2026-11-04 11:00'}}, str(read_hist()))
    ents = storage._run_date_entries(storage.load_run_date_history())
    check('목록은 가장 최근에 실행한 것이 위', [e[1] for e in ents] == ['2026-10-02', '2026-10-14', '2026-10-20'] and ents[0] == ('4474', '2026-10-02', '2026-11-04 11:00'), str(ents))
    storage.remember_run_date('1799', '2026-10-20', '2026-11-05 08:00')
    ents = storage._run_date_entries(storage.load_run_date_history())
    check('같은 날짜를 다시 실행하면 항목은 늘지 않고 시각만 새로 고침, 맨 위로 올라옴', len(ents) == 3 and ents[0][:2] == ('1799', '2026-10-20') and ents[0][2] == '2026-11-05 08:00', str(ents[0]))
    n = storage._delete_run_date_entries([('1799', '2026-10-14', 'x'), ('9999', '2026-01-01', 'x')])
    check('지우면 지운 개수를 돌려주고(없는 항목은 세지 않음) 파일에서 사라짐', n == 1 and '2026-10-14' not in read_hist()['1799'], str(read_hist()))
    storage._delete_run_date_entries([('1799', '2026-10-20', 'x'), ('4474', '2026-10-02', 'x')])
    check('차량의 마지막 날짜까지 지우면 차량 항목도 함께 정리됨', read_hist() == {}, str(read_hist()))
    for bad in ('{깨짐', '[1, 2]', '{"1799": ["a"], "4474": {"2026-10-02": "t"}}', '"문자열"'):
        open(hist_file(), 'w', encoding='utf-8').write(bad)
        got = storage.load_run_date_history()
        check(f'깨진/이상한 이력 파일({bad[:14]})도 오류 없이 읽음', isinstance(got, dict) and all(isinstance(v, dict) for v in got.values()), str(got))
    open(hist_file(), 'w', encoding='utf-8').write('{깨짐')
    storage.remember_run_date('1799', '2026-10-14', '2026-11-04 12:00')
    check('깨진 파일 위에도 새로 기록할 수 있음', read_hist() == {'1799': {'2026-10-14': '2026-11-04 12:00'}})
    shutil.rmtree(os.path.dirname(hist_file()))
    try: storage.remember_run_date('1799', '2026-10-14'); ok = False
    except OSError: ok = True
    check('폴더가 없어 저장하지 못하면 OSError', ok)


# ---------------- main.py 흐름 ----------------
def run_main(first_ask, tmp_cfg=None, patch=None, env=None):
    """main.main() 을 한 번 돌린다. first_ask(): 첫 화면이 설정을 정한 뒤 돌려줄 값을 만든다"""
    seq = [first_ask]
    def fake_ask(cars, notice='', loader=None):
        CALLS['ask'].append((settings.FORCE_PERIOD_DATE, list(cars)))
        fn = seq.pop(0) if seq else (lambda: ('cancel', {}))
        return fn()
    old_ask, old_remember = main.ask_runtime_settings, main.remember_run_date
    main.ask_runtime_settings = fake_ask
    for k, v in (patch or {}).items(): setattr(main, k, v)
    for k, v in (env or {}).items(): os.environ[k] = v
    out, err = io.StringIO(), io.StringIO()
    try:
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            main.main()
    finally:
        main.ask_runtime_settings, main.remember_run_date = old_ask, old_remember
        for k in (env or {}): os.environ.pop(k, None)
    return out.getvalue() + err.getvalue()


def go(date, cars, dry=False):
    def f():
        settings.FORCE_PERIOD_DATE, settings.ONLY_CARS, settings.DRY_RUN = date, cars, dry
        return ('run', {})
    return f


with sandbox(ONLY_CARS=None):
    out = run_main(go('2026-10-14', {'1799'}))
    h = read_hist()
    check('날짜+차량 1대로 실행하면 이력에 기록', h and list(h) == ['1799'] and list(h['1799']) == ['2026-10-14'] and len(h['1799']['2026-10-14']) == 16, str(h))
    check('실행(engine.run)에는 그 날짜가 그대로 전달됨', CALLS['run'] == [('2026-10-14', {'1799'}, False)], str(CALLS['run']))
    check('현황 창에 기록했다는 안내가 나옴', '[안내] 실행 날짜 기록: 1799 2026-10-14' in out)
with sandbox(ONLY_CARS=None):
    run_main(go('', None)); check('날짜가 없으면 이력을 만들지 않음', read_hist() is None)
with sandbox(ONLY_CARS=None):
    run_main(go('2026-10-14', None)); check('차량을 지정하지 않으면(날짜가 쓰이지 않음) 기록하지 않음', read_hist() is None)
with sandbox(ONLY_CARS=None):
    run_main(go('2026-10-14', {'1799', '4474'})); check('차량이 2대면(날짜가 쓰이지 않음) 기록하지 않음', read_hist() is None)
with sandbox(ONLY_CARS=None):
    run_main(go('2026-10-14', {'4474'}, dry=True)); check('미리보기로 실행해도 실행한 날짜로 기록(고정값 이력과 같음)', read_hist() and '2026-10-14' in read_hist().get('4474', {}), str(read_hist()))
with sandbox(ONLY_CARS=None):
    def boom(*a, **k): raise OSError('디스크 오류')
    out = run_main(go('2026-10-14', {'1799'}), patch={'remember_run_date': boom})
    check('기록을 저장하지 못해도 경고만 남기고 실행은 계속됨', '[경고] 실행 날짜 기록 저장 실패' in out and CALLS['run'] == [('2026-10-14', {'1799'}, False)], out[-200:])

# 예전에 설정으로 저장돼 있던 날짜는 시작할 때 비운다
with sandbox(ONLY_CARS=None, FORCE_PERIOD_DATE=''):
    json.dump({'_settings': {'FORCE_PERIOD_DATE': '2026-09-01', 'STRICT_CAP': 'True'}}, open(settings.PATH_CONFIG_FILE, 'w', encoding='utf-8'), ensure_ascii=False)
    run_main(lambda: ('cancel', {}))
    check('예전에 저장된 실행구간 날짜는 첫 화면이 뜰 때 비어 있음', CALLS['ask'][0][0] == '', str(CALLS['ask']))
    check('다른 저장된 설정(STRICT_CAP)은 그대로 적용됨', settings.STRICT_CAP is True)
# 시험 전용 스위치(원본 모양)에서는 이전 동작 그대로
with sandbox(ONLY_CARS=None, FORCE_PERIOD_DATE=''):
    json.dump({'_settings': {'FORCE_PERIOD_DATE': '2026-09-01'}}, open(settings.PATH_CONFIG_FILE, 'w', encoding='utf-8'), ensure_ascii=False)
    out = run_main(lambda: ('cancel', {}), env={'DRIVINGLOG_ORIGINAL_UI': '1'})
    check('시험 스위치가 켜져 있으면 저장된 날짜를 그대로 둠(원본 동작)', CALLS['ask'][0][0] == '2026-09-01', str(CALLS['ask']))
with sandbox(ONLY_CARS=None):
    run_main(go('2026-10-14', {'1799'}), env={'DRIVINGLOG_ORIGINAL_UI': '1'}); check('시험 스위치가 켜져 있으면 이력을 만들지 않음(원본 동작)', read_hist() is None)

print('\n결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})', file=sys.__stdout__)
sys.exit(0 if all(results) else 1)
