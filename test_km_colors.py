# -*- coding: utf-8 -*-
"""test_km_colors.py - "현재 운행거리(km)" 칸 색상(기준값 이상이면 단계별 색, 숫자가 잘 보이도록 글자색 자동, 기준값·색 사용자 설정)을 확인한다.
- 기본: 40 이상 엷은 초록 / 50 이상 엷은 노랑 / 60 이상 엷은 분홍 / 70 이상 빨강 (여러 단계에 해당하면 가장 큰 기준값의 색)
- 글자색은 배경색에 맞춰 검정/흰색 중 명암비가 큰 쪽(굵게), 기준 미만·값 없음은 기존 모양 그대로
- 기준값·색을 바꾸면(순서가 뒤섞여도, 0=사용 안 함, 색을 비워도) 그대로 따름 / 화면 설정 단추로 바꾸면 즉시 반영
- 화면 설정 항목(specs.py), settings.py 값, 저장/불러오기
실제 엑셀·화면·설정 파일은 건드리지 않는다(임시 폴더와 가짜 창만 사용).
사용:  python test_km_colors.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, io, os, shutil, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import settings, specs, storage
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

KEYS = [f'PIN_KM_{k}{i}' for i in (1, 2, 3, 4) for k in ('T', 'C')]
SAVED = {k: getattr(settings, k, None) for k in KEYS}
tmp = tempfile.mkdtemp()
saved_log = settings.FILES['log_file']
settings.FILES['log_file'] = os.path.join(tmp, 'data', 'log.json'); os.makedirs(os.path.dirname(settings.FILES['log_file']))

SCRIPTS = []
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
    def geometry(self, v=None): self.geoms.append(v)
    def bind(self, ev, cb, add=None): self.binds[ev] = cb
    def config(self, **k):
        self.kw.update(k)
        if 'command' in k: self.command = k['command']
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
def mk(name): return type(name, (W,), {})
tk = types.SimpleNamespace(Toplevel=mk('Toplevel'), Label=mk('Label'), Entry=mk('Entry'), Button=mk('Button'), Frame=mk('Frame'),
                           Canvas=mk('Canvas'), Scrollbar=mk('Scrollbar'), Checkbutton=mk('Checkbutton'), StringVar=SV, BooleanVar=SV)
ttk = types.SimpleNamespace(Combobox=mk('Combobox'))
MSG = []
messagebox = types.SimpleNamespace(showwarning=lambda t, m, **k: MSG.append(m), showinfo=lambda *a, **k: None, showerror=lambda t, m, **k: MSG.append(m), askyesno=lambda *a, **k: True)
def walk(w):
    for c in w.children:
        yield c
        yield from walk(c)
def find(root, cls, text=None):
    return [x for x in walk(root) if type(x).__name__ == cls and (text is None or x.text == text)]
def button(dlg, text): return find(dlg, 'Button', text)[0]
def inner_of(dlg): return [f for f in find(dlg, 'Frame') if f.master is not None and type(f.master).__name__ == 'Canvas'][0]
def km_cells(dlg):
    cells = [x for x in inner_of(dlg).children if type(x).__name__ == 'Label' and x.grid_kw.get('column') == 3 and not x.grid_kw.get('columnspan')]
    return sorted(cells, key=lambda x: x.grid_kw['row'])
def cells_in_col(dlg, col):
    return [x for x in inner_of(dlg).children if type(x).__name__ == 'Label' and x.grid_kw.get('column') == col and not x.grid_kw.get('columnspan')]

sys.modules['engine'] = types.ModuleType('engine')
import ui_pin
ui_pin._center_on_parent = lambda *a, **k: None
VALUES = [None, 5, 39.9, 40, 49.9, 50, 59, 60, 69.9, 70, 120]                  # 2026-10-01 ~ 10-11 의 '현재 운행거리'
DATES = [f'2026-10-{d:02d}' for d in range(1, 12)]
KMAP = dict(zip(DATES, VALUES))
ui_pin.period_log_dates = lambda car, s, e: {d: d for d in DATES}
ui_pin.read_day_info = lambda path: (KMAP[path], [])
mileage = {'1799': {'records': [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-12', 'odo': 1200.0}]}}
class Parent(tk.Toplevel):
    def wait_window(self, dlg):
        if SCRIPTS: SCRIPTS.pop(0)(dlg)
def run(script):
    SCRIPTS[:] = [script]; MSG.clear()
    with contextlib.redirect_stdout(io.StringIO()):
        return ui_pin._ask_period_pins(tk, ttk, messagebox, Parent(), mileage, {'1799': '2026'}, {})
def use(**kw):
    for k in KEYS:
        setattr(settings, k, ui_pin._PIN_DEFAULTS[k])
    for k, v in kw.items():
        setattr(settings, k, v)
def look(dlg):
    """11개 칸의 (글자, 배경, 글자색, 굵기) 목록"""
    return [(c.text, c.kw.get('bg'), c.kw.get('fg'), (c.kw.get('font') or ('', 0, ''))[2] == 'bold') for c in km_cells(dlg)]
def query(dlg):
    c = find(dlg, 'Combobox')[0]; e = find(dlg, 'Entry')[0]; c.set('1799'); e.set('2026-10-05'); button(dlg, '조회').command()
RO = settings.PIN_RO_BG if hasattr(settings, 'PIN_RO_BG') else ui_pin._PIN_DEFAULTS['PIN_RO_BG']
RO_FG = settings.PIN_RO_FG if hasattr(settings, 'PIN_RO_FG') else ui_pin._PIN_DEFAULTS['PIN_RO_FG']
D = ui_pin._PIN_DEFAULTS
st = {}

# ---------- 기본 색 ----------
use()
def s1(dlg):
    query(dlg); st['d'] = look(dlg)
    st['others'] = {col: {c.kw.get('bg') for c in cells_in_col(dlg, col)} for col in (0, 2, 5)}
    button(dlg, '취소').command()
run(s1)
exp = {None: RO, 5: RO, 39.9: RO, 40: D['PIN_KM_C1'], 49.9: D['PIN_KM_C1'], 50: D['PIN_KM_C2'], 59: D['PIN_KM_C2'], 60: D['PIN_KM_C3'], 69.9: D['PIN_KM_C3'], 70: D['PIN_KM_C4'], 120: D['PIN_KM_C4']}
got = {v: look_[1] for v, look_ in zip(VALUES, st['d'])}
check('기본값: 40 미만은 기존 색, 40 이상 엷은 초록, 50 이상 엷은 노랑, 60 이상 엷은 분홍, 70 이상 빨강 (기준값 경계 포함)', got == exp, str(got))
check('기본 색 이름: 1단계 엷은 초록 / 2단계 엷은 노랑 / 3단계 엷은 분홍 / 4단계 빨강 계열', (D['PIN_KM_T1'], D['PIN_KM_T2'], D['PIN_KM_T3'], D['PIN_KM_T4']) == (40, 50, 60, 70)
      and D['PIN_KM_C1'] == '#DFF5DF' and D['PIN_KM_C2'] == '#FFF7BF' and D['PIN_KM_C3'] == '#FFD6E5' and D['PIN_KM_C4'] == '#E53935')
plain = [x for x, v in zip(st['d'], VALUES) if v is None or v < 40]
check('기준 미만·값 없음(-)은 기존 모양(읽기 전용 색·글자색·굵게 아님) 그대로', all(x[1] == RO and x[2] == RO_FG and x[3] is False for x in plain) and st['d'][0][0] == '-', str(plain[:2]))
colored = [x for x, v in zip(st['d'], VALUES) if v is not None and v >= 40]
check('색이 들어간 칸은 글자를 굵게 표시하고 글자색을 따로 정함', all(x[3] is True and x[2] in ('#000000', '#FFFFFF') for x in colored), str(colored[:2]))
ok = all(ui_pin._contrast_ratio(x[2], x[1]) >= 4.5 for x in colored)
check('모든 단계에서 글자와 배경의 명암비가 4.5 이상(숫자가 잘 보임)', ok, str([(x[1], x[2], round(ui_pin._contrast_ratio(x[2], x[1]), 2)) for x in colored[::3]]))
check('연번·날짜·목적지 수 등 다른 칸의 색은 바뀌지 않음', st['others'][0] == {None} and st['others'][2] == {None} and st['others'][5] == {RO}, str(st['others']))

# ---------- 글자색 계산 ----------
check('글자색 자동: 밝은 배경은 검정, 아주 어두운 배경은 흰색, 읽을 수 없는 색은 검정', ui_pin._readable_text('#FFFFFF') == '#000000' and ui_pin._readable_text('#DFF5DF') == '#000000'
      and ui_pin._readable_text('#000000') == '#FFFFFF' and ui_pin._readable_text('#1F2F5C') == '#FFFFFF' and ui_pin._readable_text('이상한색') == '#000000' and ui_pin._readable_text('#FFF') == '#000000')
check('명암비 계산: 검정/흰색 21, 같은 색 1', abs(ui_pin._contrast_ratio('#000000', '#FFFFFF') - 21) < 0.01 and abs(ui_pin._contrast_ratio('#808080', '#808080') - 1) < 0.001)
check('값 종류: 문자·True·None·빈 값은 색 없음, 숫자 문자열은 숫자로 취급', (use(), ui_pin._km_style('abc') == {} and ui_pin._km_style(True) == {} and ui_pin._km_style(None) == {} and ui_pin._km_style('55')['bg'] == D['PIN_KM_C2'])[1])

# ---------- 사용자 설정 ----------
use(PIN_KM_T1=30, PIN_KM_T2=45, PIN_KM_T3=65, PIN_KM_T4=100, PIN_KM_C1='#CCFFCC', PIN_KM_C4='#00AA00')
def s2(dlg):
    query(dlg); st['u'] = {v: x[1] for v, x in zip(VALUES, look(dlg))}; st['u_fg'] = {v: x[2] for v, x in zip(VALUES, look(dlg))}; button(dlg, '취소').command()
run(s2)
exp = {None: RO, 5: RO, 39.9: '#CCFFCC', 40: '#CCFFCC', 49.9: D['PIN_KM_C2'], 50: D['PIN_KM_C2'], 59: D['PIN_KM_C2'], 60: D['PIN_KM_C2'], 69.9: D['PIN_KM_C3'], 70: D['PIN_KM_C3'], 120: '#00AA00'}
check('기준값·색을 바꾸면(30/45/65/100, 1단계·4단계 색 변경) 그대로 따름', st['u'] == exp, str(st['u']))
check('바꾼 색에도 글자색이 자동으로 맞음(진한 초록 배경이면 명암비가 큰 쪽)', st['u_fg'][120] == ui_pin._readable_text('#00AA00') and ui_pin._contrast_ratio(st['u_fg'][120], '#00AA00') >= 4.5, str(st['u_fg'][120]))
use(PIN_KM_T1=70, PIN_KM_C1='#111111', PIN_KM_T4=40, PIN_KM_C4='#222222')
check('단계 순서가 뒤섞여도 가장 큰 기준값의 색이 적용됨(75 -> 70 기준, 45 -> 40 기준)', ui_pin._km_style(75)['bg'] == '#111111' and ui_pin._km_style(45)['bg'] == '#222222' and ui_pin._km_style(55)['bg'] == D['PIN_KM_C2'] and ui_pin._km_style(39) == {})
use(PIN_KM_T2=0)
check('기준값 0 은 그 단계를 쓰지 않음(55 는 2단계가 없으니 1단계 색)', ui_pin._km_style(55)['bg'] == D['PIN_KM_C1'] and [t for t, _c in ui_pin._km_levels()] == [40.0, 60.0, 70.0])
use(PIN_KM_T1=0, PIN_KM_T2=0, PIN_KM_T3=0, PIN_KM_T4=0)
check('모든 기준값이 0 이면 색을 쓰지 않음(모두 기존 모양)', all(ui_pin._km_style(v) == {} for v in (0, 40, 100, 500)) and ui_pin._km_levels() == [])
use(PIN_KM_C3='', PIN_KM_T4='abc')
check('색이 비었거나 기준값이 숫자가 아니면 그 단계만 건너뜀', [t for t, _c in ui_pin._km_levels()] == [40.0, 50.0] and ui_pin._km_style(65)['bg'] == D['PIN_KM_C2'])
use(PIN_KM_T1=40.5)
check('기준값에 소수가 있어도 비교(40.5 이상)', ui_pin._km_style(40.4) == {} and ui_pin._km_style(40.5)['bg'] == D['PIN_KM_C1'])

# ---------- 화면 설정 단추로 바꾸면 즉시 반영 ----------
use()
CALLS = []
def make_fake_screen(changes, ret=True):
    def fake_ask(parent, start_tab=None):
        CALLS.append(start_tab)
        if ret:
            for k, v in changes.items(): setattr(settings, k, v)
        return ret
    mod = types.ModuleType('ui_screen'); mod.ask_screen_options = fake_ask
    sys.modules['ui_screen'] = mod
def s3(dlg):
    query(dlg)
    ids0 = [id(c) for c in km_cells(dlg)]
    make_fake_screen({'PIN_KM_T1': 5}, ret=False); button(dlg, '화면 설정').command()
    st['cancel'] = ([id(c) for c in km_cells(dlg)] == ids0, look(dlg)[1][1])
    make_fake_screen({'PIN_KM_T1': 5, 'PIN_KM_C1': '#ABCDEF', 'PIN_KM_T4': 100}); button(dlg, '화면 설정').command()
    st['live'] = look(dlg)
    button(dlg, '취소').command()
run(s3)
check('화면 설정을 취소하면 칸 색 그대로', st['cancel'] == (True, RO), str(st['cancel']))
check('화면 설정에서 기준값·색을 바꾸고 확인하면 이 창의 칸 색이 즉시 바뀜(5 이상 새 1단계 색, 70 은 4단계 해제)', st['live'][1][1] == '#ABCDEF' and st['live'][3][1] == '#ABCDEF' and st['live'][9][1] == D['PIN_KM_C3'] and st['live'][10][1] == D['PIN_KM_C4'] and CALLS[-1] == '구간 조회 창', str([x[1] for x in st['live']]))

# ---------- 화면 설정 항목 / settings.py / 저장 ----------
spec = {k[0]: k for k in specs.UI_SPECS}
order = [k[0] for k in specs.UI_SPECS if k[0].startswith('PIN_KM_')]
check("화면 설정 '구간 조회 창' 메뉴에 기준값 4개 + 색 4개(단계별로 기준값 -> 색 순서)가 있음", order == KEYS and all(spec[k][3] == '구간 조회 창' for k in KEYS) and all(spec[k][2][0] == 'px' for k in KEYS if '_T' in k) and all(spec[k][2] == ('color',) for k in KEYS if '_C' in k), str(order))
check('항목 이름(키)이 중복되지 않음', len({k[0] for k in specs.UI_SPECS}) == len(specs.UI_SPECS))
check('settings.py 에 8개 값이 있고(기준값은 0 이상 숫자, 색은 글자) 화면 설정 값 읽기(_ui_get)가 같은 값을 돌려줌', all(hasattr(settings, k) for k in KEYS) and all(specs._ui_get(k) == getattr(settings, k) for k in KEYS), '')
kind_t = spec['PIN_KM_T1'][2]
bad = 0
for txt in ('-5', '4.5', 'abc'):
    try:
        specs._ui_from_text(kind_t, txt)
    except ValueError:
        bad += 1
check('기준값 입력 검사: 0 과 양의 정수는 통과, 음수·소수·글자는 오류', specs._ui_from_text(kind_t, '0') == 0 and specs._ui_from_text(kind_t, '85') == 85 and bad == 3)
check('색 값은 글자 <-> 색 변환이 왕복해도 같음', all(specs._ui_from_text(spec[k][2], specs._ui_to_text(spec[k][2], getattr(settings, k))) == getattr(settings, k) for k in KEYS if '_C' in k))
check("기준값 보기 목록에 0(사용 안 함)과 30~100 이 있음", specs._PIN_KM_LIST[0] == 0 and 40 in specs._PIN_KM_LIST and 70 in specs._PIN_KM_LIST and specs._PIN_KM_LIST[-1] == 100)
use()
os.makedirs(os.path.join(tmp, 'cfg'), exist_ok=True)
saved_cfg = settings.PATH_CONFIG_FILE; settings.PATH_CONFIG_FILE = os.path.join(tmp, 'cfg', settings.PATH_CONFIG_NAME)
specs._UI_DEFAULTS.clear()
with contextlib.redirect_stdout(io.StringIO()):
    storage._init_saved_ui()
    msg = storage._save_ui({'PIN_KM_T1': 35, 'PIN_KM_C1': '#A0F0A0', 'PIN_KM_T4': 90})
    settings.PIN_KM_T1, settings.PIN_KM_C1, settings.PIN_KM_T4 = D['PIN_KM_T1'], D['PIN_KM_C1'], D['PIN_KM_T4']
    storage._init_saved_ui()
check('화면 설정에서 바꾼 기준값·색은 저장되고 다음 실행에 다시 적용됨', (settings.PIN_KM_T1, settings.PIN_KM_C1, settings.PIN_KM_T4) == (35, '#A0F0A0', 90) and ui_pin._km_style(35)['bg'] == '#A0F0A0', msg)
settings.PATH_CONFIG_FILE = saved_cfg
saved_attrs = {k: getattr(settings, k) for k in KEYS}
for k in KEYS: delattr(settings, k)
check('settings 에 값이 없어도(예전 settings.py) 코드 기본값(40/50/60/70)으로 동작', ui_pin._km_style(45)['bg'] == D['PIN_KM_C1'] and ui_pin._km_style(75)['bg'] == D['PIN_KM_C4'] and ui_pin._km_style(10) == {})
for k, v in saved_attrs.items(): setattr(settings, k, v)

for k, v in SAVED.items():
    if v is not None: setattr(settings, k, v)
settings.FILES['log_file'] = saved_log
shutil.rmtree(tmp, ignore_errors=True)
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
