# -*- coding: utf-8 -*-
"""test_excel_return.py - 고정값 입력 후 [실행]했을 때 엑셀 경고가 뜨면, 입력값을 유지한 채 운행거리 고정값 입력 창으로 돌아가는지 확인한다.
(1) main.py 흐름: 엑셀 점검 실패 -> 고정값을 보관(_PIN_DRAFT) -> 설정 창을 다시 활성화하면서 고정값 입력 창을 다시 열도록(reopen_pin=True) 요청
    - 설정 창을 처음부터 다시 띄우지 않는다 / 엑셀을 닫고 다시 실행하면 보관해 둔 고정값 그대로 처리 / 점검을 통과하면 보관분 삭제
    - 고정값이 없는 일반 [실행]이나 미리보기(DRY_RUN)는 예전과 같다
(2) ui_pin.py: 보관된 줄이 있으면 고정값 입력 창이 열릴 때 그대로 복원
(3) ui_main.py: resume(reopen_pin=True) 가 [운행거리 고정]을 다시 누른 것처럼 동작하도록 연결돼 있는지 소스 점검
실제 엑셀·화면·설정 파일은 건드리지 않는다(시험용 껍데기와 가짜 창만 사용).
사용:  python test_excel_return.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import ast, contextlib, io, os, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
for _k in ('DRIVINGLOG_NO_ICON', 'DRIVINGLOG_ORIGINAL_UI'): os.environ.pop(_k, None)
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

import settings, specs, storage, winutil
_tmp = tempfile.mkdtemp()
_saved_log = settings.FILES['log_file']
settings.FILES['log_file'] = os.path.join(_tmp, 'log.json')                 # 마지막 처리 기록 등이 임시 폴더에만 쓰이도록
REAL_PIN = None
try:
    import ui_pin as REAL_PIN                    # 진짜 ui_pin 은 (2)번 시험용으로 먼저 불러 둔다
except Exception as e:
    print('안내 | ui_pin 을 불러오지 못했습니다:', e)

CALLS = {'run': [], 'ask': 0, 'resume': [], 'excel': [], 'draft_at_resume': []}
def _stub(name, src):
    m = types.ModuleType(name); exec(src, m.__dict__); sys.modules[name] = m; return m
sys.modules['__calls__'] = CALLS
_stub('engine', """
_RUN_REPORT = {'refreshed': []}
MIL = {'1799': {'info': {'name': 'a', 'fuel_cap': 50.0}, 'records': []}, '4474': {'info': {'name': 'b', 'fuel_cap': 60.0}, 'records': []}}
def parse_mileage_data(p): return MIL
def load_all(): return {}, MIL, None
def run(xl, mileage, processed, pinned=None):
    import sys
    sys.modules['__calls__']['run'].append(dict(pinned or {}))
    return 0, 0
""")
_stub('excel_io', """
class ExcelSession:
    def __enter__(self): return object()
    def __exit__(self, *a): return False
def _prepare_excel(parent=None):
    import sys
    q = sys.modules['__calls__']['excel']
    return q.pop(0) if q else True
""")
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

RESUME_QUEUE = []
FIRST = {'ret': None}
def fake_resume(reopen_pin=False):
    CALLS['resume'].append(reopen_pin)
    CALLS['draft_at_resume'].append(list(sys.modules['ui_pin']._PIN_DRAFT))
    if reopen_pin and FIRST.get('loader'):
        FIRST['loader']()                    # 진짜 ui_main 은 [운행거리 고정]을 다시 누른 것처럼 파일을 읽은 뒤(loader) 고정값 입력 창을 연다
    return RESUME_QUEUE.pop(0) if RESUME_QUEUE else ('cancel', {})
def fake_ask_runtime_settings(cars, notice='', loader=None):
    CALLS['ask'] += 1
    winutil._SETTINGS_UI.update(win=object(), resume=fake_resume)
    FIRST['loader'] = loader
    if FIRST['ret'] and FIRST['ret'][0] == 'pin' and loader:
        loader()                             # 진짜 ui_main 은 고정값 입력 창을 열기 전에 파일을 읽는다
    return FIRST['ret']
_stub('ui_main', "def ask_runtime_settings(*a, **k): return None")
sys.modules['ui_main'].ask_runtime_settings = fake_ask_runtime_settings
import main
main.ask_runtime_settings = fake_ask_runtime_settings
main._open_log_window = lambda hub: None
main._ui_pin = sys.modules['ui_pin']

def run_main(first_ret, excel_results, resume_returns, dry_run=False, safety=True):
    for k in ('run', 'resume', 'excel', 'draft_at_resume'): CALLS[k].clear()
    CALLS['ask'] = 0
    CALLS['excel'].extend(excel_results); RESUME_QUEUE[:] = resume_returns
    FIRST['ret'] = first_ret
    sys.modules['ui_pin']._PIN_DRAFT[:] = []
    saved = (settings.DRY_RUN, settings.EXCEL_SAFETY_CHECK, settings.FORCE_PERIOD_DATE, settings.ONLY_CARS)
    settings.DRY_RUN, settings.EXCEL_SAFETY_CHECK, settings.FORCE_PERIOD_DATE, settings.ONLY_CARS = dry_run, safety, '', None
    hub = main._LogHub()
    buf = io.StringIO()
    old = sys.stdout
    try:
        sys.stdout = buf
        with contextlib.suppress(Exception):
            winutil._SETTINGS_UI.clear()
        main._main_impl(hub)
    finally:
        sys.stdout = old
        settings.DRY_RUN, settings.EXCEL_SAFETY_CHECK, settings.FORCE_PERIOD_DATE, settings.ONLY_CARS = saved
    return buf.getvalue()

PINNED = {'4474': {'2026-10-02': 15}, '1799': {'2026-10-14': 30, '2026-10-15': 28}}

# ---------- (1) main.py 흐름 ----------
out = run_main(('pin', PINNED), [False, True], [('pin', PINNED)])
check('엑셀 경고 뒤 설정 창을 처음부터 다시 띄우지 않음(첫 설정 창 1번만)', CALLS['ask'] == 1, str(CALLS['ask']))
check('설정 창을 다시 활성화할 때 고정값 입력 창도 다시 열도록 요청(reopen_pin=True)', CALLS['resume'][:1] == [True], str(CALLS['resume']))
check('그때 입력했던 고정값(차량·날짜·km)이 모두 보관되어 있음', CALLS['draft_at_resume'][0] == [('1799', '2026-10-14', '30'), ('1799', '2026-10-15', '28'), ('4474', '2026-10-02', '15')], str(CALLS['draft_at_resume'][:1]))
check('엑셀을 닫고 다시 [실행]하면 보관해 둔 고정값 그대로 처리함(입력을 다시 하지 않음)', CALLS['run'] == [PINNED], str(CALLS['run']))
check('엑셀 점검은 2번(실패 -> 통과), 안내 문구 출력', CALLS['excel'] == [] and '고정값을 유지한 채' in out, out.strip()[-120:])
check('점검을 통과해 처리를 시작하면 보관한 줄은 지움(다음에 고정값 창을 열 때 남지 않음)', sys.modules['ui_pin']._PIN_DRAFT == [])
check('처리가 끝난 뒤 메인 화면으로 돌아갈 때는 일반 resume(고정값 창 자동 열기 없음)', CALLS['resume'] == [True, False], str(CALLS['resume']))

run_main(('pin', PINNED), [False, False, True], [('pin', PINNED), ('pin', PINNED)])
check('엑셀이 계속 열려 있으면 그 때마다 고정값 입력 창으로 돌아가고 값은 유지됨', CALLS['resume'][:2] == [True, True] and CALLS['draft_at_resume'][0] == CALLS['draft_at_resume'][1] and CALLS['run'] == [PINNED] and CALLS['ask'] == 1, str(CALLS['resume']))

run_main(('pin', PINNED), [False], [('cancel', {})])
check('돌아간 입력 창에서 [뒤로가기]/종료(cancel)하면 처리하지 않고 끝남', CALLS['run'] == [] and CALLS['resume'] == [True])

run_main(('run', {}), [False, True], [('run', {})])
check('고정값 없는 일반 [실행]은 예전과 같음(고정값 창 자동 열기 없음, 보관 없음)', CALLS['resume'][0] is False and CALLS['draft_at_resume'][0] == [] and CALLS['run'] == [{}], str((CALLS['resume'], CALLS['run'])))

run_main(('pin', {}), [False, True], [('run', {})])
check('고정 줄을 하나도 입력하지 않았다면 고정값 창을 다시 열지 않음', CALLS['resume'][0] is False and CALLS['draft_at_resume'][0] == [])

run_main(('pin', PINNED), [False], [('cancel', {})], dry_run=True)
check('미리보기(DRY_RUN)는 엑셀 점검을 하지 않고 바로 실행(예전과 같음)', CALLS['run'] == [PINNED] and CALLS['excel'] == [False])

run_main(('pin', PINNED), [False], [('cancel', {})], safety=False)
check('엑셀 안전 점검을 끄면 점검 없이 바로 실행(예전과 같음)', CALLS['run'] == [PINNED] and CALLS['excel'] == [False])

os.environ['DRIVINGLOG_ORIGINAL_UI'] = '1'
run_main(('pin', PINNED), [False, True], [('pin', PINNED)])
os.environ.pop('DRIVINGLOG_ORIGINAL_UI', None)
check('원본 비교용 스위치(ORIGINAL_UI)에서는 새 동작을 끄고 예전처럼 메인 화면으로만 돌아감', CALLS['resume'][0] is False and CALLS['draft_at_resume'][0] == [], str(CALLS['resume']))

# ---------- (2) 고정값 입력 창이 보관된 줄을 복원 ----------
if REAL_PIN is not None:
    class W:
        def __init__(self, *a, **k):
            self.kw = dict(k); self.children = []; self._v = ''; self.master = a[0] if a and isinstance(a[0], W) else None
            if self.master is not None: self.master.children.append(self)
            self.command = k.get('command')
        def __getattr__(self, n):
            if n.startswith('__'): raise AttributeError(n)
            return lambda *a, **k: None
        def config(self, **k):
            self.kw.update(k); self.command = k.get('command', self.command)
        configure = config
        def get(self): return self._v
        def set(self, v): self._v = str(v)
        def insert(self, i, v): self._v = str(v)
        def delete(self, a, b=None): self._v = ''
        def destroy(self): pass
        def wait_window(self, w):
            if SCRIPTS: SCRIPTS.pop(0)(w)
    SCRIPTS = []
    def mk(n): return type(n, (W,), {})
    fake = types.ModuleType('tkinter')
    for n in ('Toplevel', 'Label', 'Frame', 'Entry', 'Button', 'Canvas', 'Scrollbar'): setattr(fake, n, mk(n))
    fttk = types.ModuleType('tkinter.ttk'); fttk.Combobox = mk('Combobox')
    class MB:
        log = []
        def showwarning(self, *a, **k): pass
        def showinfo(self, *a, **k): pass
        def askyesno(self, t, m, **k): MB.log.append(m); return True
    fmb = MB(); fake.ttk = fttk; fake.messagebox = fmb
    sys.modules.update({'tkinter': fake, 'tkinter.ttk': fttk, 'tkinter.messagebox': fmb})
    REAL_PIN._center_on_parent = lambda *a, **k: None
    mil = {'1799': {'records': [{'date': '2026-10-15', 'odo': 1.0}]}, '4474': {'records': [{'date': '2026-10-15', 'odo': 1.0}]}}
    def walk(w):
        for c in w.children:
            yield c; yield from walk(c)
    shown = {}
    def script(win):
        cbs = [x for x in walk(win) if type(x).__name__ == 'Combobox']
        ents = [x for x in walk(win) if type(x).__name__ == 'Entry']
        shown['rows'] = [(c.get(), d.get(), k.get()) for c, d, k in zip(cbs, ents[0::2], ents[1::2])]
        [b for b in walk(win) if type(b).__name__ == 'Button' and b.kw.get('text') == '실행'][0].command()
    REAL_PIN._PIN_DRAFT[:] = []
    main._ui_pin = REAL_PIN
    main._stash_pin_draft(PINNED)
    class P(fake.Toplevel):
        def wait_window(self, w):
            script(w)
    with contextlib.redirect_stdout(io.StringIO()):
        res = REAL_PIN.ask_pinned_values(mil, ask_first=False, parent=P())
    check('고정값 입력 창이 열리면 보관해 둔 줄(차량·날짜·km)이 그대로 복원됨', shown['rows'] == [('1799', '2026-10-14', '30'), ('1799', '2026-10-15', '28'), ('4474', '2026-10-02', '15')], str(shown['rows']))
    check('복원된 값으로 [실행]하면 같은 고정값이 그대로 나옴', res == PINNED, str(res))
    REAL_PIN._PIN_DRAFT[:] = []
    shown.clear()
    with contextlib.redirect_stdout(io.StringIO()):
        REAL_PIN.ask_pinned_values(mil, ask_first=False, parent=P())
    check('보관분이 없으면 예전처럼 빈 줄 1개로 시작', shown['rows'] == [('', '', '')], str(shown['rows']))

# ---------- (3) ui_main.py 소스 점검 ----------
src = open(os.path.join(HERE, 'ui_main.py'), encoding='utf-8').read()
tree = ast.parse(src)
fn = next((n for n in ast.walk(tree) if isinstance(n, ast.FunctionDef) and n.name == 'resume'), None)
args = [a.arg for a in fn.args.args] if fn else []
defaults = [getattr(d, 'value', None) for d in fn.args.defaults] if fn else []
body_src = ast.get_source_segment(src, fn) if fn else ''
check('ui_main.resume 가 reopen_pin(기본 False) 인자를 받음', args == ['reopen_pin'] and defaults == [False], str((args, defaults)))
check("reopen_pin 이 켜지면 [운행거리 고정]과 같은 on_ok('pin') 을 실행하고, 그 뒤 wait_user 로 입력을 기다림", "if reopen_pin:" in body_src and "on_ok('pin')" in body_src and body_src.index("on_ok('pin')") < body_src.rindex('wait_user()'))

settings.FILES['log_file'] = _saved_log
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
