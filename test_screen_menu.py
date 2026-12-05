# -*- coding: utf-8 -*-
"""test_screen_menu.py - 화면 설정 창 메뉴 이름 변경, 구간 조회 화면 메뉴의 구분선, 구간 조회 창의 [설정] 단추를 확인한다.
- 메뉴 이름: '현황 창' -> '현황 화면', '구간 조회 창' -> '구간 조회 화면' (항목 수·순서는 그대로)
- '구간 조회 화면' 메뉴: 원래 있던 창 크기·색상 항목 아래, 나중에 추가한 '현재 운행거리' 항목 위에 구분선(+작은 제목)
- 구간 조회 창 오른쪽 위 단추 이름 '설정'(예전 '화면 설정'), 누르면 '구간 조회 화면' 메뉴가 먼저 열림
- update_old_tests.py 가 이전 시험 파일의 이름을 올바르게 고치는지
실제 엑셀·화면·설정 파일은 건드리지 않는다(임시 폴더와 가짜 창만 사용).
사용:  python test_screen_menu.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, importlib, io, os, shutil, subprocess, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import settings, specs, storage
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

# ---------- 항목 표 ----------
tabs = []
for k in specs.UI_SPECS:
    if k[3] not in tabs: tabs.append(k[3])
by_tab = {t: [k[0] for k in specs.UI_SPECS if k[3] == t] for t in tabs}
check("메뉴 이름·순서: 메인 화면 / 현황 화면 / 색상·글자 / 구간 조회 화면", tabs == ['메인 화면', '현황 화면', '색상·글자', '구간 조회 화면'], str(tabs))
check("옛 이름('현황 창', '구간 조회 창')은 메뉴 이름으로 더 이상 쓰지 않음", '현황 창' not in tabs and '구간 조회 창' not in tabs)
check("'현황 화면' 메뉴 항목 6개 그대로(가로·세로·최소 가로·최소 세로·창 크기 조절·중앙에 맞추기)", by_tab['현황 화면'] == ['LOG_WINDOW_WIDTH', 'LOG_WINDOW_HEIGHT', 'LOG_WINDOW_MIN_SIZE[0]', 'LOG_WINDOW_MIN_SIZE[1]', 'LOG_WINDOW_RESIZABLE', 'CENTER_LOG_WINDOW'], str(by_tab['현황 화면']))
check("'구간 조회 화면' 메뉴: 원래 항목 13개(PIN_WINDOW_WIDTH ~ PIN_RO_FG) 다음에 현재 운행거리 항목 8개", len(by_tab['구간 조회 화면']) == 21 and by_tab['구간 조회 화면'][0] == 'PIN_WINDOW_WIDTH' and by_tab['구간 조회 화면'][12] == 'PIN_RO_FG' and by_tab['구간 조회 화면'][13:] == [f'PIN_KM_{k}{i}' for i in (1, 2, 3, 4) for k in ('T', 'C')], str(by_tab['구간 조회 화면']))
sep = specs.UI_SEPARATORS
check("구분선 표(UI_SEPARATORS): '구간 조회 화면' 메뉴의 현재 운행거리 첫 항목(PIN_KM_T1) 위 한 곳뿐이고 제목이 있음", list(sep) == ['PIN_KM_T1'] and sep['PIN_KM_T1'].startswith('현재 운행거리') and 'PIN_KM_T1' in by_tab['구간 조회 화면'], str(sep))
check("항목 이름(키)이 중복되지 않음", len({k[0] for k in specs.UI_SPECS}) == len(specs.UI_SPECS))

# ---------- 화면 설정 창 만들기(가짜 tkinter) ----------
class W:
    def __init__(self, *a, **k):
        self.kw = dict(k); self.children = []; self.text = k.get('text', ''); self.command = k.get('command')
        self._val = ''; self.tv = k.get('textvariable'); self.binds = {}; self.grid_kw = {}; self.pack_kw = {}; self.geoms = []
        self.master = a[0] if a and isinstance(a[0], W) else None
        if self.master is not None: self.master.children.append(self)
    def __getattr__(self, n):
        if n.startswith('__'): raise AttributeError(n)
        return lambda *a, **k: None
    def grid(self, **k): self.grid_kw = k
    def pack(self, **k): self.pack_kw = k
    def bind(self, ev, cb, add=None): self.binds[ev] = cb
    def register(self, fn): return fn
    def config(self, **k):
        self.kw.update(k)
        if 'command' in k: self.command = k['command']
        if 'text' in k: self.text = k['text']
    configure = config
    def get(self): return self.tv.get() if self.tv is not None else self._val
    def set(self, v):
        if self.tv is not None: self.tv.set(v)
        else: self._val = v
    def insert(self, i, v): self.set(v)
    def delete(self, a, b=None): self.set('')
    def winfo_children(self): return list(self.children)
    def destroy(self):
        if self.master is not None and self in self.master.children: self.master.children.remove(self)
        for c in list(self.children): c.destroy()
    def wait_window(self, w):
        if SCRIPTS: SCRIPTS.pop(0)(w)
class SV:
    def __init__(self, *a, value='', **k): self.v = value; self.cbs = []
    def get(self): return self.v
    def set(self, v):
        self.v = v
        for cb in self.cbs: cb()
    def trace_add(self, mode, cb): self.cbs.append(lambda: cb())
class Tabs(W):
    """widgets._make_color_tabs 의 가짜: add(프레임, text=이름) 로 메뉴를 추가하고 select 로 고른 메뉴를 기억"""
    def __init__(self, *a, **k):
        W.__init__(self, *a, **k); self.added = []; self.selected = None
    def add(self, child, text=''): self.added.append((child, text)); self.selected = self.selected or child
    def select(self, child): self.selected = child
def mk(name, base=W): return type(name, (base,), {})
SCRIPTS = []
tk = types.SimpleNamespace(Toplevel=mk('Toplevel'), Label=mk('Label'), Entry=mk('Entry'), Button=mk('Button'), Frame=mk('Frame'), Canvas=mk('Canvas'),
                           Scrollbar=mk('Scrollbar'), Checkbutton=mk('Checkbutton'), StringVar=SV, BooleanVar=SV)
ttk = types.SimpleNamespace(Combobox=mk('Combobox'), Separator=mk('Separator'))
MSG = []
messagebox = types.SimpleNamespace(showwarning=lambda t, m, **k: MSG.append(m), showinfo=lambda *a, **k: None, showerror=lambda t, m, **k: MSG.append(m), askyesno=lambda *a, **k: True)
fake_tk = types.ModuleType('tkinter'); fake_tk.__dict__.update(vars(tk))
fake_ttk = types.ModuleType('tkinter.ttk'); fake_ttk.__dict__.update(vars(ttk))
fake_mb = types.ModuleType('tkinter.messagebox'); fake_mb.__dict__.update(vars(messagebox))
fake_tk.ttk, fake_tk.messagebox = fake_ttk, fake_mb
real_mods = {k: sys.modules.get(k) for k in ('tkinter', 'tkinter.ttk', 'tkinter.messagebox')}
sys.modules.update({'tkinter': fake_tk, 'tkinter.ttk': fake_ttk, 'tkinter.messagebox': fake_mb})
sys.modules['engine'] = types.ModuleType('engine')
import ui_screen
ui_screen._make_color_tabs = lambda tk_, master: Tabs(master)
ui_screen._center_on_parent = lambda *a, **k: None
ui_screen._hide_until_ready = lambda *a, **k: None
ui_screen._schedule_fade_in = lambda *a, **k: None
tmp = tempfile.mkdtemp()
saved_log, saved_cfg = settings.FILES['log_file'], settings.PATH_CONFIG_FILE
settings.FILES['log_file'] = os.path.join(tmp, 'data', 'log.json'); os.makedirs(os.path.dirname(settings.FILES['log_file']))
settings.PATH_CONFIG_FILE = os.path.join(tmp, 'cfg', settings.PATH_CONFIG_NAME); os.makedirs(os.path.dirname(settings.PATH_CONFIG_FILE))
specs._UI_DEFAULTS.clear()
def walk(w):
    for c in w.children:
        yield c; yield from walk(c)
def find(root, cls, text=None):
    return [x for x in walk(root) if type(x).__name__ == cls and (text is None or x.text == text)]
st = {}
def build(start_tab=None, ok=False):
    def script(dlg):
        nb = [c for c in dlg.children if type(c).__name__ == 'Tabs'][0]
        st['nb_texts'] = [t for _f, t in nb.added]
        st['frames'] = {t.strip(): f for f, t in nb.added}
        st['selected'] = [t.strip() for f, t in nb.added if f is nb.selected]
        st['snap'] = {tt.strip(): {'seps': [(x.grid_kw.get('row'), x.grid_kw.get('columnspan'), x.grid_kw.get('sticky'), x.kw.get('orient')) for x in find(f, 'Separator')],
                                    'caps': [(x.grid_kw['row'], x.text) for x in find(f, 'Label') if x.grid_kw.get('columnspan') == 3],
                                    'labels': {x.text: x.grid_kw['row'] for x in find(f, 'Label') if x.grid_kw.get('column') == 0 and not x.grid_kw.get('columnspan')},
                                    'checks': [(x.grid_kw.get('row'), x.grid_kw.get('column')) for x in find(f, 'Checkbutton')]} for f, tt in nb.added}
        if ok:
            find(dlg, 'Button', '확인')[0].command()
        else:
            find(dlg, 'Button', '취소')[0].command()
    SCRIPTS[:] = [script]
    class P(tk.Toplevel):
        def wait_window(self, d):
            if SCRIPTS: SCRIPTS.pop(0)(d)
    with contextlib.redirect_stdout(io.StringIO()):
        return ui_screen.ask_screen_options(P(), start_tab=start_tab) if start_tab else ui_screen.ask_screen_options(P())
build()
check("화면 설정 창 위쪽 메뉴 단추 이름: 메인 화면 / 현황 화면 / 색상·글자 / 구간 조회 화면", [t.strip() for t in st['nb_texts']] == ['메인 화면', '현황 화면', '색상·글자', '구간 조회 화면'], str(st['nb_texts']))
check("처음에는 첫 메뉴(메인 화면)가 열려 있음", st['selected'] == ['메인 화면'])
snap = st['snap']
sn = snap['구간 조회 화면']
spec_label = {k[0]: k[1] for k in specs.UI_SPECS}
check("'구간 조회 화면' 메뉴에 구분선이 정확히 1개 있고 가로로 가득(3열, 좌우 늘림)", len(sn['seps']) == 1 and sn['seps'][0][1:] == (3, 'ew', 'horizontal'), str(sn['seps']))
sep_row = sn['seps'][0][0]
check("구분선 바로 아래에 작은 제목(현재 운행거리(km) 칸 색 ...)이 있음", sn['caps'] == [(sep_row + 1, specs.UI_SEPARATORS['PIN_KM_T1'])], str(sn['caps']))
labels = sn['labels']
check("구분선 위에는 원래 항목 13개(0~12행), 아래에는 현재 운행거리 항목 8개(구분선+2행부터)", sep_row == 13 and labels[spec_label['PIN_WINDOW_WIDTH']] == 0 and labels[spec_label['PIN_RO_FG']] == sep_row - 1
      and labels[spec_label['PIN_KM_T1']] == sep_row + 2 and labels[spec_label['PIN_KM_C4']] == sep_row + 9, str((sep_row, labels)))
rows_of_km = [labels[spec_label[f'PIN_KM_{k}{i}']] for i in (1, 2, 3, 4) for k in ('T', 'C')]
check("현재 운행거리 항목은 단계별로 기준값 -> 색 순서로 한 줄씩 이어짐", rows_of_km == list(range(sep_row + 2, sep_row + 10)), str(rows_of_km))
check("다른 메뉴(메인 화면·현황 화면·색상·글자)에는 구분선이 없음", all(not snap[t_]['seps'] for t_ in ('메인 화면', '현황 화면', '색상·글자')))
main_rows = snap['메인 화면']['labels']
check("'메인 화면' 메뉴의 한 줄 안 체크(글자 비율 조정)는 '창 크기 조절' 줄 오른쪽에 그대로 있음", snap['메인 화면']['checks'] and snap['메인 화면']['checks'][0] == (main_rows[spec_label['MAIN_WINDOW_RESIZABLE']], 2), str(snap['메인 화면']['checks']))
build('구간 조회 화면')
check("start_tab='구간 조회 화면' 이면 그 메뉴가 먼저 열림", st['selected'] == ['구간 조회 화면'], str(st['selected']))
build('없는메뉴')
check("없는 메뉴 이름이면 첫 메뉴가 열림(오류 없음)", st['selected'] == ['메인 화면'])
specs._UI_DEFAULTS.clear()
before = {k[0]: specs._ui_get(k[0]) for k in specs.UI_SPECS}
with contextlib.redirect_stdout(io.StringIO()):
    ok = build('구간 조회 화면', ok=True)
after = {k[0]: specs._ui_get(k[0]) for k in specs.UI_SPECS}
check("구분선이 있어도 [확인]은 모든 항목을 그대로 읽어 저장함(값 변화 없음, 오류 없음)", ok is True and before == after and not MSG, str(MSG))

# ---------- 구간 조회 창 [설정] 단추 ----------
import ui_pin
ui_pin._center_on_parent = lambda *a, **k: None
ui_pin.period_log_dates = lambda car, s, e: {'2026-10-02': 'x'}
ui_pin.read_day_info = lambda p: (45, [])
mileage = {'1799': {'records': [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-12', 'odo': 1100.0}]}}
CALLS = []
def fake_screen(changes=None, ret=True):
    def ask(parent, start_tab=None):
        CALLS.append((parent, start_tab))
        for k, v in (changes or {}).items() if ret else []: setattr(settings, k, v)
        return ret
    m = types.ModuleType('ui_screen'); m.ask_screen_options = ask; sys.modules['ui_screen'] = m
def run_pin(script):
    SCRIPTS[:] = [script]
    class P(tk.Toplevel):
        def wait_window(self, d):
            if SCRIPTS: SCRIPTS.pop(0)(d)
    with contextlib.redirect_stdout(io.StringIO()):
        return ui_pin._ask_period_pins(tk, ttk, messagebox, P(), mileage, {'1799': '2026'}, {})
def s_btn(dlg):
    btn = find(dlg, 'Button', '설정')
    st['btn_n'] = (len(btn), len(find(dlg, 'Button', '화면 설정')))
    tb = btn[0].master
    st['order'] = ([b.text for b in tb.children if type(b).__name__ == 'Button'], [b.pack_kw.get('side') for b in tb.children if type(b).__name__ == 'Button'], tb.grid_kw.get('row'), btn[0].master is find(dlg, 'Button', '운행거리 색 설정')[0].master)
    find(dlg, 'Combobox')[0].set('1799'); find(dlg, 'Entry')[0].set('2026-10-05'); find(dlg, 'Button', '조회')[0].command()
    cell = lambda: [x for x in find(dlg, 'Label') if x.grid_kw.get('column') == 3 and x.master.master is not None and type(x.master.master).__name__ == 'Canvas' and not x.grid_kw.get('columnspan')]
    st['before_bg'] = [x.kw.get('bg') for x in cell()]
    fake_screen({'PIN_KM_C1': '#123456'}); find(dlg, 'Button', '설정')[0].command()
    st['call'] = (CALLS[-1][0] is dlg, CALLS[-1][1])
    st['after_bg'] = [x.kw.get('bg') for x in cell()]
    find(dlg, 'Button', '취소')[0].command()
saved_km = settings.PIN_KM_C1
run_pin(s_btn)
settings.PIN_KM_C1 = saved_km
check("구간 조회 창 오른쪽 위 단추 이름은 '설정'이고 예전 '화면 설정' 단추는 없음", st['btn_n'] == (1, 0), str(st['btn_n']))
check("[운행거리 색 설정] 단추와 같은 줄(맨 윗줄) 오른쪽에 있고 그 오른쪽 끝에 놓임", st['order'] == (['설정', '운행거리 색 설정'], ['right', 'right'], 0, True), str(st['order']))
check("[설정]을 누르면 화면 설정 창이 '구간 조회 화면' 메뉴로 열리고(부모는 이 창), 확인하면 표에 즉시 적용됨", st['call'] == (True, '구간 조회 화면') and st['after_bg'] != st['before_bg'] and st['after_bg'][0] == '#123456', str((st['call'], st['before_bg'], st['after_bg'])))
check("ui_pin 의 메뉴 이름이 specs.py 의 메뉴 이름과 같음", ui_pin._SCREEN_TAB == '구간 조회 화면' and ui_pin._SCREEN_TAB in tabs)

# ---------- update_old_tests.py ----------
d = tempfile.mkdtemp()
shutil.copy(os.path.join(HERE, 'update_old_tests.py'), d)
sample = {
    'test_period_pins.py': "button(dlg, '화면 설정').command()\nPIN_NAMES = [k for k in specs.UI_SPECS if k[3] == '구간 조회 창']\ncheck(\"[화면 설정]은 화면 설정 창을 '구간 조회 창' 메뉴로 열고\", st['sc_call'] == (True, '구간 조회 창'))\n",
    'test_km_dialog.py': "check('x', st['pos'] == (['화면 설정', '운행거리 색 설정'], ['right', 'right']))\n",
    'test_km_colors.py': "button(dlg, '화면 설정').command()\nCALLS[-1] == '구간 조회 창'\n",
}
for n, t in sample.items(): open(os.path.join(d, n), 'w', encoding='utf-8').write(t)
r = subprocess.run([sys.executable, os.path.join(d, 'update_old_tests.py')], capture_output=True, text=True, cwd=d)
got = {n: open(os.path.join(d, n), encoding='utf-8').read() for n in sample}
check("update_old_tests.py: 단추 '화면 설정' -> '설정', 메뉴 '구간 조회 창' -> '구간 조회 화면' 으로 고치고 원본은 .bak 으로 남김",
      r.returncode == 0 and "button(dlg, '설정')" in got['test_period_pins.py'] and "== '구간 조회 화면']" in got['test_period_pins.py'] and "(True, '구간 조회 화면')" in got['test_period_pins.py']
      and "(['설정', '운행거리 색 설정']" in got['test_km_dialog.py'] and "CALLS[-1] == '구간 조회 화면'" in got['test_km_colors.py']
      and all(os.path.isfile(os.path.join(d, n + '.bak')) for n in sample) and open(os.path.join(d, 'test_km_colors.py.bak'), encoding='utf-8').read() == sample['test_km_colors.py'], r.stdout[-300:] + r.stderr[-200:])
r2 = subprocess.run([sys.executable, os.path.join(d, 'update_old_tests.py')], capture_output=True, text=True, cwd=d)
check("update_old_tests.py 를 다시 실행해도 안전함(변경 없음으로 표시)", r2.returncode == 0 and r2.stdout.count('변경 없음') == 3 and {n: open(os.path.join(d, n), encoding='utf-8').read() for n in sample} == got, r2.stdout[-200:])
r3 = subprocess.run([sys.executable, os.path.join(d, 'update_old_tests.py')], capture_output=True, text=True, cwd=tempfile.mkdtemp())
shutil.rmtree(d, ignore_errors=True)

settings.FILES['log_file'], settings.PATH_CONFIG_FILE = saved_log, saved_cfg
shutil.rmtree(tmp, ignore_errors=True)
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
