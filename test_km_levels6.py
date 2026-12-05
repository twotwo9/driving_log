# -*- coding: utf-8 -*-
"""test_km_levels6.py - (1) 현재 운행거리 색 5·6단계(기본 기준값 0)가 settings.py / specs.py 에 들어 있고 동작하는지
(2) 구간 조회 창 [설정] 단추가 모든 메뉴를 보여 주는지 시험. 가짜 창과 임시 설정 파일만 사용한다. (실제 화면·설정 파일·엑셀은 건드리지 않음)
사용:  python test_km_levels6.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, io, os, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

SCRIPTS = []
class W:
    def __init__(self, *a, **k):
        self.kw = dict(k); self.children = []; self.text = k.get('text', ''); self.command = k.get('command')
        self._val = ''; self.tv = k.get('textvariable'); self.binds = {}; self.grid_kw = {}; self.pack_kw = {}
        self.master = a[0] if a and isinstance(a[0], W) else None
        if self.master is not None: self.master.children.append(self)
    def __getattr__(self, n):
        if n.startswith('__'): raise AttributeError(n)
        return lambda *a, **k: None
    def grid(self, **k): self.grid_kw = k
    def pack(self, **k): self.pack_kw = k
    def bind(self, ev, cb, add=None): self.binds[ev] = cb
    def config(self, **k):
        self.kw.update(k)
        if 'command' in k: self.command = k['command']
        if 'text' in k: self.text = k['text']
    configure = config
    def get(self): return self.tv.get() if self.tv is not None else self._val
    def set(self, v):
        if self.tv is not None: self.tv.set(v)
        else: self._val = v
    def insert(self, i, v, tag=None): self.set(v)
    def delete(self, a, b=None): self.set('')
    def winfo_children(self): return list(self.children)
    def register(self, f): return 'reg'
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
tk = types.SimpleNamespace(Toplevel=mk('Toplevel'), Label=mk('Label'), Entry=mk('Entry'), Button=mk('Button'), Frame=mk('Frame'), Canvas=mk('Canvas'),
                           Scrollbar=mk('Scrollbar'), Checkbutton=mk('Checkbutton'), Text=mk('Text'), StringVar=SV, BooleanVar=SV)
ttk = types.SimpleNamespace(Combobox=mk('Combobox'))
MSG, YES = [], []
def _mb(kind):
    def f(title='', msg='', **k):
        MSG.append((kind, title, msg))
        return (YES.pop(0) if YES else True) if kind == 'askyesno' else None
    return f
messagebox = types.SimpleNamespace(showwarning=_mb('showwarning'), showinfo=_mb('showinfo'), showerror=_mb('showerror'), askyesno=_mb('askyesno'))
def walk(w):
    for c in w.children:
        yield c; yield from walk(c)
def find(root, cls, text=None):
    return [x for x in walk(root) if type(x).__name__ == cls and (text is None or x.text == text)]
class Parent(tk.Toplevel):
    def wait_window(self, d):
        if SCRIPTS: SCRIPTS.pop(0)(d)

sys.modules['engine'] = sys.modules.get('engine') or types.ModuleType('engine')
import settings, specs, storage, ui_pin
ui_pin._center_on_parent = lambda *a, **k: None
ui_pin._hide_until_ready = lambda *a, **k: None
ui_pin._schedule_fade_in = lambda *a, **k: None
cap = io.StringIO()
DEF = {f'PIN_KM_T{i}': v for i, v in zip(range(1, 7), (40, 50, 60, 70, 0, 0))}
C = {f'PIN_KM_C{i}': getattr(settings, f'PIN_KM_C{i}') for i in range(1, 7)}       # settings.py 에 적힌 기본 색 (시험 끝에 되돌림)

# ===== 1) settings.py / specs.py 에 5·6단계가 들어 있음 =====
keys = [s[0] for s in specs.UI_SPECS]
i4 = keys.index('PIN_KM_C4')
check("specs.py UI_SPECS: 5·6단계 기준값·배경색이 4단계 바로 뒤에 순서대로 있음", keys[i4 + 1:i4 + 5] == ['PIN_KM_T5', 'PIN_KM_C5', 'PIN_KM_T6', 'PIN_KM_C6'], str(keys[i4:i4 + 6]))
sp = {s[0]: s for s in specs.UI_SPECS}
check("5·6단계 항목은 4단계와 같은 종류·같은 메뉴('구간 조회 화면')이고 이름은 5단계·6단계", sp['PIN_KM_T5'][2] == sp['PIN_KM_T4'][2] and sp['PIN_KM_C6'][2] == sp['PIN_KM_C4'][2]
      and sp['PIN_KM_T6'][3] == sp['PIN_KM_T4'][3] and '5단계' in sp['PIN_KM_T5'][1] and '6단계' in sp['PIN_KM_C6'][1], str((sp['PIN_KM_T5'], sp['PIN_KM_C6'])))
check("settings.py 기본값: 기준값 40/50/60/70/0/0, 5단계 보라·6단계 짙은 회색", [getattr(settings, f'PIN_KM_T{i}') for i in range(1, 7)] == [40, 50, 60, 70, 0, 0] and C['PIN_KM_C5'] == '#8E24AA' and C['PIN_KM_C6'] == '#212121')
check("ui_pin.py 는 더 이상 항목을 대신 등록하지 않음 (specs.py/settings.py 가 원래 자리)", not hasattr(ui_pin, '_register_extra_km_levels'))
check("화면 설정 값 읽기/쓰기(_ui_get/_ui_set)가 5·6단계에서도 동작", specs._ui_get('PIN_KM_T5') == 0 and (specs._ui_set('PIN_KM_T5', 77), specs._ui_get('PIN_KM_T5'))[1] == 77 and (specs._ui_set('PIN_KM_T5', 0), True)[1])
check("기본 상태에서는 예전과 똑같이 4단계만 사용(5·6단계 0)", [t for t, c in ui_pin._km_levels()] == [40, 50, 60, 70])

# ===== 2) 색 판정 =====
def style(v): return ui_pin._km_style(v).get('bg')
check("기본값: 39 없음 / 40 초록 / 55 노랑 / 65 분홍 / 100 4단계색 (예전과 같음)", [style(39), style(40), style(55), style(65), style(100)] == [None, C['PIN_KM_C1'], C['PIN_KM_C2'], C['PIN_KM_C3'], C['PIN_KM_C4']])
settings.PIN_KM_T5, settings.PIN_KM_T6 = 80, 90
check("5단계 기준값 80, 6단계 90: 79 -> 4단계, 80~89 -> 5단계, 90 이상 -> 6단계", [style(79), style(80), style(89), style(90), style(120)] == [C['PIN_KM_C4'], C['PIN_KM_C5'], C['PIN_KM_C5'], C['PIN_KM_C6'], C['PIN_KM_C6']])
check("진한 배경(5·6단계)에서는 글자가 흰색으로 자동 선택됨", ui_pin._km_style(85)['fg'] == '#FFFFFF' and ui_pin._km_style(95)['fg'] == '#FFFFFF')
settings.PIN_KM_T5, settings.PIN_KM_T6 = 45, 0
check("단계 순서가 섞여도(5단계 45) 값이 큰 기준값의 색이 적용됨: 46 -> 5단계, 50 -> 2단계(50)", [style(46), style(50)] == [C['PIN_KM_C5'], C['PIN_KM_C2']])
settings.PIN_KM_T5, settings.PIN_KM_T6 = 0, 0

# ===== 3) 저장·불러오기 =====
tmp = tempfile.mkdtemp(); settings.PATH_CONFIG_FILE = os.path.join(tmp, 'cfg.json')
_old_side = storage._side_file_path
storage._side_file_path = lambda kind: os.path.join(tmp, f'{kind}.json')      # 설정 파일을 임시 폴더로
specs._UI_DEFAULTS.clear(); specs._UI_DEFAULTS.update(ui_pin._ui_snapshot())
settings.PIN_KM_T5, settings.PIN_KM_C5, settings.PIN_KM_T6 = 85, '#00FF00', 95
with contextlib.redirect_stdout(cap): storage._save_ui(ui_pin._ui_snapshot())
saved = storage._read_config().get('_ui', {})
check("바꾼 5·6단계 값만 설정 파일에 저장됨(기본값과 같은 항목은 저장 안 함)", set(saved) == {'PIN_KM_T5', 'PIN_KM_C5', 'PIN_KM_T6'}, str(saved))
settings.PIN_KM_T5, settings.PIN_KM_C5, settings.PIN_KM_T6 = 0, C['PIN_KM_C5'], 0
with contextlib.redirect_stdout(cap): storage._init_saved_ui()
check("다음 실행에서 저장된 5·6단계 값이 그대로 복원됨", (settings.PIN_KM_T5, settings.PIN_KM_C5, settings.PIN_KM_T6) == (85, '#00FF00', 95), str((settings.PIN_KM_T5, settings.PIN_KM_C5, settings.PIN_KM_T6)))
settings.PIN_KM_T5, settings.PIN_KM_C5, settings.PIN_KM_T6 = 0, C['PIN_KM_C5'], 0
storage._side_file_path = _old_side

# ===== 4) [운행거리 색 설정] 창 =====
def open_km(script):
    SCRIPTS[:] = [script]; MSG.clear()
    snap = []
    ui_pin._save_ui = lambda new: (snap.append(dict(new)), '저장함')[1]
    with contextlib.redirect_stdout(cap):
        ret = ui_pin._ask_km_colors(tk, ttk, messagebox, Parent())
    return ret, snap
st = {}
def k1(dlg):
    cbs = find(dlg, 'Combobox')
    st['n'] = len(cbs); st['labels'] = [l.text for l in find(dlg, 'Label') if l.text.endswith('단계') and l.text[0].isdigit()]
    st['t'] = [cbs[2 * i].get() for i in range(len(cbs) // 2)]
    st['prev'] = [(l.text, l.kw.get('bg')) for l in find(dlg, 'Label') if l.kw.get('width') == 12]
    st['rows'] = [l.grid_kw.get('row') for l in find(dlg, 'Label') if l.text.endswith('단계') and l.text[0].isdigit()]
    st['bar_row'] = [f.grid_kw.get('row') for f in find(dlg, 'Frame')]
    find(dlg, 'Button', '취소')[0].command()
open_km(k1)
check("[운행거리 색 설정] 창에 6단계 줄(1~6단계)이 있음", st['labels'] == ['1단계', '2단계', '3단계', '4단계', '5단계', '6단계'] and st['n'] == 12, str(st['labels']))
check("열린 값: 기준값 40/50/60/70/0/0, 5·6단계 미리보기는 '사용 안 함'", st['t'] == ['40', '50', '60', '70', '0', '0'] and [p[0] for p in st['prev']] == ['40', '50', '60', '70', '사용 안 함', '사용 안 함'], str(st['prev']))
check("줄 위치(3~8)와 아래 단추 줄이 겹치지 않음", st['rows'] == [3, 4, 5, 6, 7, 8] and max(st['bar_row']) == 11, str((st['rows'], st['bar_row'])))
def k2(dlg):
    cbs = find(dlg, 'Combobox')
    cbs[8].set('80'); cbs[9].set('#112233'); cbs[10].set('90'); cbs[11].set('#445566')
    find(dlg, 'Button', '확인')[0].command()
ret, snap = open_km(k2)
check("5·6단계 기준값·색을 넣고 [확인] -> 적용되고 저장됨(저장 항목에 5·6단계 포함)", ret is True and (settings.PIN_KM_T5, settings.PIN_KM_C5, settings.PIN_KM_T6, settings.PIN_KM_C6) == (80, '#112233', 90, '#445566')
      and snap and snap[0]['PIN_KM_T6'] == 90 and snap[0]['PIN_KM_C5'] == '#112233')
check("적용 직후 표 색 판정에도 반영됨 (85 -> #112233, 95 -> #445566)", [style(85), style(95)] == ['#112233', '#445566'])
def k3(dlg):
    cbs = find(dlg, 'Combobox')
    cbs[10].set('-5'); find(dlg, 'Button', '확인')[0].command()
    st['err'] = [m for m in MSG if m[0] == 'showerror']
    cbs[10].set('90'); cbs[11].set('빨강아님'); find(dlg, 'Button', '확인')[0].command()
    st['err2'] = [m for m in MSG if m[0] == 'showerror']
    find(dlg, 'Button', '취소')[0].command()
ret, _ = open_km(k3)
check("6단계에 잘못된 값(음수·색 오류)이면 '6단계' 오류 안내 후 창이 그대로 열려 있음", ret is False and st['err'] and '6단계 기준값' in st['err'][0][2] and len(st['err2']) == 2 and '6단계 배경색' in st['err2'][1][2])
def k4(dlg):
    cbs = find(dlg, 'Combobox')
    find(dlg, 'Button', '기본값 복원')[0].command()
    st['reset'] = [cbs[2 * i].get() for i in range(6)], [cbs[2 * i + 1].get().upper() for i in range(6)]
    find(dlg, 'Button', '취소')[0].command()
open_km(k4)
check("[기본값 복원]: 5·6단계도 기준값 0·기본 색으로 돌아감", st['reset'][0] == ['40', '50', '60', '70', '0', '0'] and '#8E24AA' in st['reset'][1][4] and '#212121' in st['reset'][1][5] and C['PIN_KM_C4'].upper() in st['reset'][1][3], str(st['reset']))
for i in range(1, 7): setattr(settings, f'PIN_KM_T{i}', DEF[f'PIN_KM_T{i}']); setattr(settings, f'PIN_KM_C{i}', C[f'PIN_KM_C{i}'])

# ===== 5) [설정] 단추: 모든 메뉴 =====
TABS = ['메인 화면', '색상·글자', '현황 화면', '구간 조회 화면']
class FakeTabs:
    def __init__(self): self.items = []; self.sel = None; self.afters = []
    def add(self, frame, text=''):
        b = W(text=text); b.cget = lambda k, t=text: t
        self.items.append((b, frame)); self.sel = self.sel or frame
    def select(self, frame): self.sel = frame
    def after(self, ms, cb): self.afters.append(cb)
CALLS = []
fake_screen = types.ModuleType('ui_screen')
def orig_tabs(tk_, master): return FakeTabs()
fake_screen._make_color_tabs = orig_tabs
def fake_ask(parent, *a, **k):
    nb = fake_screen._make_color_tabs(None, parent)           # 실제 화면 설정 창처럼 메뉴 틀을 만들고 메뉴를 추가한 뒤 이벤트가 돈다
    frames = {t: object() for t in TABS}
    for t in TABS: nb.add(frames[t], text=f"  {t}  ")
    for cb in list(nb.afters): cb()
    CALLS.append((a, k, TABS, [b.text.strip() for b, f in nb.items if f is nb.sel]))
    return fake_screen.result
fake_screen.ask_screen_options = fake_ask
sys.modules['ui_screen'] = fake_screen
fake_screen.result = True
r = ui_pin._open_screen_settings(Parent())
check("[설정]: 화면 설정 창을 인자 없이(모든 메뉴 표시) 열고 반환값(True)을 그대로 돌려줌", r is True and CALLS[-1][0] == () and CALLS[-1][1] == {}, str(CALLS[-1][:2]))
check("모든 메뉴(메인 화면·색상·글자·현황 화면·구간 조회 화면)가 만들어지고 처음에 '구간 조회 화면'이 선택됨", CALLS[-1][2] == TABS and CALLS[-1][3] == ['구간 조회 화면'], str(CALLS[-1][2:]))
check("호출이 끝나면 화면 설정 창의 메뉴 틀 함수가 원래대로 복구됨", fake_screen._make_color_tabs is orig_tabs)
fake_screen.result = False
check("화면 설정 창을 취소하면 False", ui_pin._open_screen_settings(Parent()) is False and fake_screen._make_color_tabs is orig_tabs)
fake_screen._make_color_tabs = lambda tk_, master: W()        # 구조가 달라 메뉴를 고를 수 없는 경우
def ask2(parent): fake_screen._make_color_tabs(None, parent); return True
fake_screen.ask_screen_options = ask2
try: ok = ui_pin._open_screen_settings(Parent())
finally: fake_screen._make_color_tabs = orig_tabs; fake_screen.ask_screen_options = fake_ask
check("메뉴 틀 구조가 달라도 오류 없이 화면 설정 창이 열리고 함수는 복구됨", ok is True and fake_screen._make_color_tabs is orig_tabs)
def ask_err(parent): raise RuntimeError('x')
fake_screen.ask_screen_options = ask_err
try:
    try: ui_pin._open_screen_settings(Parent()); raised = False
    except RuntimeError: raised = True
finally: fake_screen.ask_screen_options = fake_ask
check("화면 설정 창에서 예외가 나도 메뉴 틀 함수는 반드시 복구됨", raised and fake_screen._make_color_tabs is orig_tabs)

# ===== 6) 구간 조회 창의 [설정] 단추 -> 표가 새 설정으로 다시 그려짐 =====
mileage2 = {'1799': {'records': [{'date': '2026-09-01', 'odo': 1000.0}, {'date': '2026-09-15', 'odo': 1100.0}]}}
ui_pin.period_log_dates = lambda car, s, e: {'2026-09-02': 'x', '2026-09-03': 'y'}
ui_pin.read_day_info = lambda p: (45, [])
def p1(dlg):
    find(dlg, 'Combobox')[0].set('1799'); find(dlg, 'Entry')[0].set('2026-09-05'); find(dlg, 'Button', '조회')[0].command()
    st['before'] = [l.kw.get('bg') for l in find(dlg, 'Label') if l.text == '45']
    def ask_change(parent, *a, **k):
        settings.PIN_KM_T1 = 46; return True
    fake_screen.ask_screen_options = ask_change
    find(dlg, 'Button', '설정')[0].command()
    st['after'] = [l.kw.get('bg') for l in find(dlg, 'Label') if l.text == '45']
    find(dlg, 'Button', '취소')[0].command()
SCRIPTS[:] = [p1]; MSG.clear()
try:
    with contextlib.redirect_stdout(cap): ui_pin._ask_period_pins(tk, ttk, messagebox, Parent(), mileage2, {'1799': '2026'}, {})
finally:
    settings.PIN_KM_T1 = 40; fake_screen.ask_screen_options = fake_ask
check("[설정] 단추 -> 화면 설정 창에서 [확인]하면 표가 새 설정으로 다시 그려짐(45km: 40 기준 색 -> 46 기준 색 없음)", st['before'] == [C['PIN_KM_C1']] * 2 and st['after'] and all(b != C['PIN_KM_C1'] for b in st['after']), str((st['before'], st['after'])))
check("설명 글에 6단계와 모든 메뉴가 보인다는 안내가 있음", any('6단계' in ln for _h, ls in ui_pin._HELP_SECTIONS for ln in ls) and any('메인 화면·색상·글자·현황 화면·구간 조회 화면' in ln for _h, ls in ui_pin._HELP_SECTIONS for ln in ls))
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
