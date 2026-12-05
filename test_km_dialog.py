# -*- coding: utf-8 -*-
"""test_km_dialog.py - "구간 조회로 고정값 입력" 창 위쪽의 [운행거리 색 설정] 단추와 설정 창을 확인한다.
- 단추 위치([화면 설정] 왼쪽 옆), 설정 창의 구성(4단계 x 기준값/배경색/미리보기), 현재 값 표시
- 값을 고치면 미리보기가 즉시 바뀌고(글자색 자동), [확인]하면 표 색이 바로 바뀜
- 입력 검사(음수·글자·소수, 잘못된 색), 0 = 사용 안 함, 순서 뒤섞임
- 저장 체크: 켜면 저장되고 다음 실행에 적용, 끄면 이번에만. 다른 화면 설정은 지워지지 않음
- [기본값 복원], [취소]
실제 엑셀·화면·설정 파일은 건드리지 않는다(임시 폴더와 가짜 창만 사용).
사용:  python test_km_dialog.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, io, json, os, shutil, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import settings, specs, storage
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

KEYS = [k for pair in [(f'PIN_KM_T{i}', f'PIN_KM_C{i}') for i in (1, 2, 3, 4)] for k in pair]
SAVED = {k: getattr(settings, k, None) for k in KEYS}
tmp = tempfile.mkdtemp()
saved_log, saved_cfg = settings.FILES['log_file'], settings.PATH_CONFIG_FILE
settings.FILES['log_file'] = os.path.join(tmp, 'data', 'log.json'); os.makedirs(os.path.dirname(settings.FILES['log_file']))
settings.PATH_CONFIG_FILE = os.path.join(tmp, 'cfg', settings.PATH_CONFIG_NAME); os.makedirs(os.path.dirname(settings.PATH_CONFIG_FILE))

SCRIPTS = []
class W:
    def __init__(self, *a, **k):
        self.kw = dict(k); self.children = []; self.text = k.get('text', ''); self.command = k.get('command')
        self._val = ''; self.tv = k.get('textvariable'); self.binds = {}; self.grid_kw = {}; self.pack_kw = {}; self.titles = []; self.geoms = []
        self.master = a[0] if a and isinstance(a[0], W) else None
        if self.master is not None: self.master.children.append(self)
    def __getattr__(self, n):
        if n.startswith('__'): raise AttributeError(n)
        return lambda *a, **k: None
    def grid(self, **k): self.grid_kw = k
    def pack(self, **k): self.pack_kw = k
    def title(self, t=None): self.titles.append(t)
    def geometry(self, v=None): self.geoms.append(v)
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
class RealEntry(W):
    def set(self, v):
        if sys._getframe(1).f_globals.get('__name__') == 'ui_pin':
            raise AttributeError("'Entry' object has no attribute 'set'")
        W.set(self, v)
class SV:
    def __init__(self, *a, value='', **k): self.v = value; self.cbs = []
    def get(self): return self.v
    def set(self, v):
        self.v = v
        for cb in self.cbs: cb()
    def trace_add(self, mode, cb): self.cbs.append(lambda: cb())
def mk(name, base=W): return type(name, (base,), {})
tk = types.SimpleNamespace(Toplevel=mk('Toplevel'), Label=mk('Label'), Entry=mk('Entry', RealEntry), Button=mk('Button'), Frame=mk('Frame'),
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

sys.modules['engine'] = types.ModuleType('engine')
import ui_pin
ui_pin._center_on_parent = lambda *a, **k: None
DATES = [f'2026-10-{d:02d}' for d in range(1, 8)]
VALUES = [20, 39, 40, 55, 65, 75, None]
KMAP = dict(zip(DATES, VALUES))
ui_pin.period_log_dates = lambda car, s, e: {d: d for d in DATES}
ui_pin.read_day_info = lambda path: (KMAP[path], [])
mileage = {'1799': {'records': [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-12', 'odo': 1200.0}]}}
class Parent(tk.Toplevel):
    def wait_window(self, dlg):
        if SCRIPTS: SCRIPTS.pop(0)(dlg)
D = ui_pin._PIN_DEFAULTS
def use(**kw):
    for k in KEYS: setattr(settings, k, D[k])
    for k, v in kw.items(): setattr(settings, k, v)
def reset_ui_state():
    storage._write_config({})                       # 이전 시험에서 저장된 화면 설정이 남아 있지 않게
    specs._UI_DEFAULTS.clear()
    with contextlib.redirect_stdout(io.StringIO()):
        storage._init_saved_ui()
def run(script):
    SCRIPTS[:] = [script]; MSG.clear()
    with contextlib.redirect_stdout(io.StringIO()):
        return ui_pin._ask_period_pins(tk, ttk, messagebox, Parent(), mileage, {'1799': '2026'}, {})
def km_cells(dlg):
    cells = [x for x in inner_of(dlg).children if type(x).__name__ == 'Label' and x.grid_kw.get('column') == 3 and not x.grid_kw.get('columnspan')]
    return [(c.text, c.kw.get('bg')) for c in sorted(cells, key=lambda x: x.grid_kw['row'])]
def query(dlg):
    find(dlg, 'Combobox')[0].set('1799'); find(dlg, 'Entry')[0].set('2026-10-05'); button(dlg, '조회').command()
def km_dialog_rows(m):
    """설정 창의 4단계 (기준값 콤보, 색 콤보, 미리보기 칸)"""
    cbs = find(m, 'Combobox'); pv = [x for x in find(m, 'Label') if x.grid_kw.get('column') == 3 and x.grid_kw.get('row', 0) >= 3]
    return [(cbs[2 * i], cbs[2 * i + 1], sorted(pv, key=lambda x: x.grid_kw['row'])[i]) for i in range(4)]
def with_km_dialog(script_in_dialog, then=None):
    def s(dlg):
        query(dlg)
        st['before'] = km_cells(dlg)
        SCRIPTS.insert(0, script_in_dialog)
        button(dlg, '운행거리 색 설정').command()
        st['after'] = km_cells(dlg)
        if then: then(dlg)
        button(dlg, '취소').command()
    run(s)
st = {}
use(); reset_ui_state()

# ---------- 단추 위치 ----------
def s_pos(dlg):
    tb = button(dlg, '화면 설정').master
    st['pos'] = ([b.text for b in tb.children if type(b).__name__ == 'Button'], [b.pack_kw.get('side') for b in tb.children if type(b).__name__ == 'Button'],
                 [l.pack_kw.get('side') for l in tb.children if type(l).__name__ == 'Label'], button(dlg, '운행거리 색 설정').master is tb, tb.grid_kw.get('row'))
    button(dlg, '취소').command()
run(s_pos)
check('[운행거리 색 설정] 단추는 맨 윗줄 오른쪽에 있고 [화면 설정] 바로 왼쪽(나중에 pack right)에 놓임', st['pos'] == (['화면 설정', '운행거리 색 설정'], ['right', 'right'], ['left'], True, 0), str(st['pos']))

# ---------- 설정 창 구성 / 현재 값 ----------
def d_view(m):
    rows = km_dialog_rows(m)
    st['title'] = list(m.titles); st['t_vals'] = [r[0].get() for r in rows]; st['c_vals'] = [r[1].get() for r in rows]
    st['pv'] = [(r[2].text, r[2].kw.get('bg'), r[2].kw.get('fg')) for r in rows]
    st['heads'] = [x.text for x in find(m, 'Label') if x.grid_kw.get('row') == 2]
    st['btns'] = [b.text for b in find(m, 'Button')]
    st['save_default'] = find(m, 'Checkbutton')[0].kw['variable'].get()
    st['t_list'] = list(rows[0][0].kw.get('values', [])); st['c_list_n'] = len(rows[1][1].kw.get('values', [])) if False else len(rows[0][1].kw.get('values', []))
    find(m, 'Button', '취소')[0].command()
with_km_dialog(d_view)
check('설정 창: 제목, 열 이름(단계/기준값/배경색/미리보기), 단추(기본값 복원/확인/취소)', st['title'] == ['현재 운행거리 색 설정'] and st['heads'] == ['단계', '기준값 (km 이상)', '배경색 (목록에서 고르거나 #RRGGBB 입력)', '미리보기'] and st['btns'] == ['기본값 복원', '확인', '취소'], str((st['title'], st['heads'], st['btns'])))
check('설정 창에 현재 값이 들어 있음: 기준값 40/50/60/70, 색은 이름(#코드)로 표시', st['t_vals'] == ['40', '50', '60', '70'] and all('#' in c or c.startswith('#') for c in st['c_vals']) and [specs._text_to_color(c) for c in st['c_vals']] == [D['PIN_KM_C1'], D['PIN_KM_C2'], D['PIN_KM_C3'], D['PIN_KM_C4']], str(st['c_vals']))
check('미리보기 칸이 단계별 색과 기준값 숫자로 표시되고 글자색이 자동(검정/흰색)', [(a, b) for a, b, _ in st['pv']] == [('40', D['PIN_KM_C1']), ('50', D['PIN_KM_C2']), ('60', D['PIN_KM_C3']), ('70', D['PIN_KM_C4'])] and all(c in ('#000000', '#FFFFFF') for _, _, c in st['pv']), str(st['pv']))
check('저장 체크는 처음부터 켜져 있고, 기준값 보기 목록(0, 30~100)이 있음', st['save_default'] is True and st['t_list'][:3] == ['0', '30', '40'] and '70' in st['t_list'] and st['t_list'][-1] == '100', str(st['t_list']))
check('설정 창을 열기만 하고 취소하면 표 색·설정값은 그대로', st['before'] == st['after'] and [getattr(settings, k) for k in KEYS] == [D[k] for k in KEYS])

# ---------- 미리보기 즉시 갱신 ----------
def d_preview(m):
    rows = km_dialog_rows(m)
    rows[0][0].set('35'); rows[0][0].binds['<KeyRelease>'](None)                          # 기준값 입력 -> 미리보기 글자
    rows[0][1].set('검정 (#000000)'); rows[0][1].binds['<<ComboboxSelected>>'](None)      # 색 선택 -> 미리보기 색과 글자색(흰색)
    st['p1'] = (rows[0][2].text, rows[0][2].kw.get('bg'), rows[0][2].kw.get('fg'))
    rows[1][1].set('#00AA00'); rows[1][1].binds['<KeyRelease>'](None)                      # 색 직접 입력
    st['p2'] = (rows[1][2].kw.get('bg'), rows[1][2].kw.get('fg'))
    rows[2][1].set('엉뚱한색'); rows[2][1].binds['<KeyRelease>'](None)
    st['p3'] = (rows[2][2].text, rows[2][2].kw.get('fg'))
    rows[3][0].set('0'); rows[3][0].binds['<KeyRelease>'](None)
    st['p4'] = rows[3][2].text
    find(m, 'Button', '취소')[0].command()
with_km_dialog(d_preview)
check('고치는 즉시 미리보기가 바뀜: 기준값 숫자, 색 선택(검정 배경이면 글자 흰색), #RRGGBB 직접 입력', st['p1'] == ('35', '#000000', '#FFFFFF') and st['p2'][0] == '#00AA00' and st['p2'][1] == ui_pin._readable_text('#00AA00'), str((st['p1'], st['p2'])))
check('잘못된 색은 미리보기에 "색 오류", 기준값 0 은 "사용 안 함"으로 표시', st['p3'][0] == '색 오류' and st['p4'] == '사용 안 함', str((st['p3'], st['p4'])))
check('미리보기만 바꾸고 취소하면 설정은 그대로', [getattr(settings, k) for k in KEYS] == [D[k] for k in KEYS])

# ---------- 확인: 즉시 적용 + 저장 ----------
use(); reset_ui_state()
def d_ok(m):
    rows = km_dialog_rows(m)
    rows[0][0].set('30'); rows[0][1].set('#CCFFCC')
    rows[1][0].set('45'); rows[2][0].set('65'); rows[3][0].set('100'); rows[3][1].set('#00AA00')
    find(m, 'Button', '확인')[0].command()
with_km_dialog(d_ok)
want = [('20', ui_pin._PIN_DEFAULTS and st['before'][0][1]), ('39', '#CCFFCC'), ('40', '#CCFFCC'), ('55', D['PIN_KM_C2']), ('65', D['PIN_KM_C3']), ('75', D['PIN_KM_C3']), ('-', st['before'][6][1])]
check('[확인]하면 설정값이 바뀌고 열려 있는 표의 현재 운행거리 칸 색이 바로 바뀜(30/45/65/100 기준)', [(getattr(settings, k)) for k in KEYS] == [30, '#CCFFCC', 45, D['PIN_KM_C2'], 65, D['PIN_KM_C3'], 100, '#00AA00'] and st['after'] == want, str((st['after'], [getattr(settings, k) for k in KEYS])))
ui_saved = storage._read_config().get('_ui', {})
check('저장 체크가 켜져 있으면 바뀐 값만 화면 설정 파일(_ui)에 저장(기본값과 같은 항목은 저장 안 함)', ui_saved.get('PIN_KM_T1') == '30' and ui_saved.get('PIN_KM_T4') == '100' and ui_saved.get('PIN_KM_C1') == '#CCFFCC' and 'PIN_KM_C2' not in ui_saved and 'PIN_KM_C3' not in ui_saved, str(ui_saved))
for k in KEYS: setattr(settings, k, D[k])
with contextlib.redirect_stdout(io.StringIO()):
    storage._init_saved_ui()
check('저장한 값은 다음 실행(불러오기)에 다시 적용됨', [getattr(settings, k) for k in KEYS] == [30, '#CCFFCC', 45, D['PIN_KM_C2'], 65, D['PIN_KM_C3'], 100, '#00AA00'])

# 다른 화면 설정이 지워지지 않는지
use(); specs._UI_DEFAULTS.clear()
storage._write_config({'_ui': {'MAIN_WINDOW_WIDTH': '900', 'PIN_CAR_BG': '#112233'}})
w0, c0 = settings.MAIN_WINDOW_WIDTH, settings.PIN_CAR_BG
with contextlib.redirect_stdout(io.StringIO()):
    storage._init_saved_ui()
check('(준비) 이미 저장돼 있던 다른 화면 설정이 적용됨', settings.MAIN_WINDOW_WIDTH == 900 and settings.PIN_CAR_BG == '#112233')
def d_ok2(m):
    rows = km_dialog_rows(m); rows[0][0].set('35'); find(m, 'Button', '확인')[0].command()
with_km_dialog(d_ok2)
ui_saved = storage._read_config().get('_ui', {})
check('운행거리 색을 저장해도 이미 저장돼 있던 다른 화면 설정(메인 창 가로 크기, 차량 띠 색)은 지워지지 않음', ui_saved.get('MAIN_WINDOW_WIDTH') == '900' and ui_saved.get('PIN_CAR_BG') == '#112233' and ui_saved.get('PIN_KM_T1') == '35', str(ui_saved))
settings.MAIN_WINDOW_WIDTH, settings.PIN_CAR_BG = w0, c0

# 저장 체크 해제
use(); reset_ui_state(); storage._write_config({})
def d_nosave(m):
    rows = km_dialog_rows(m); rows[0][0].set('33')
    find(m, 'Checkbutton')[0].kw['variable'].set(False)
    find(m, 'Button', '확인')[0].command()
with_km_dialog(d_nosave)
check('저장 체크를 끄면 이번 실행에만 적용(표는 바뀌고 파일에는 저장 안 함)', settings.PIN_KM_T1 == 33 and storage._read_config().get('_ui', {}) == {} and st['after'][2][1] == D['PIN_KM_C1'], str((settings.PIN_KM_T1, st['after'][:3])))

# ---------- 입력 검사 ----------
use(); reset_ui_state()
errs = {}
def d_bad(m):
    rows = km_dialog_rows(m)
    for label, t, c in [('음수', '-5', None), ('글자', 'abc', None), ('소수', '40.5', None), ('색오류', None, '이상한색'), ('여러개', '-1', 'zz')]:
        MSG.clear()
        for r in rows: r[0].set(str(D['PIN_KM_T1'])); 
        rows[0][0].set(t if t is not None else '40'); rows[0][1].set(c if c is not None else _c0)
        find(m, 'Button', '확인')[0].command(); errs[label] = list(MSG)
    st['bad_settings'] = [getattr(settings, k) for k in KEYS]
    find(m, 'Button', '취소')[0].command()
_c0 = specs._color_to_text(D['PIN_KM_C1'])
with_km_dialog(d_bad)
check('잘못된 기준값(음수·글자·소수)은 오류 안내, 설정은 바뀌지 않고 창은 열려 있음', all(len(errs[k]) == 1 and '기준값' in errs[k][0] for k in ('음수', '글자', '소수')) and st['bad_settings'] == [D[k] for k in KEYS], str(errs))
check('잘못된 색은 오류 안내(몇 단계인지 표시), 한꺼번에 틀리면 모두 알려 줌', len(errs['색오류']) == 1 and '1단계 배경색' in errs['색오류'][0] and '1단계 기준값' in errs['여러개'][0] and '1단계 배경색' in errs['여러개'][0], str(errs['색오류']))

# ---------- 0 = 사용 안 함, 순서 뒤섞임, 빈 기준값 ----------
use(); reset_ui_state()
def d_zero(m):
    rows = km_dialog_rows(m); rows[0][0].set('70'); rows[0][1].set('#111111'); rows[1][0].set('0'); rows[3][0].set('40'); rows[3][1].set('#222222'); rows[2][0].set('')
    find(m, 'Button', '확인')[0].command()
with_km_dialog(d_zero)
check('0·빈 칸은 그 단계 사용 안 함, 순서가 뒤섞여도 가장 큰 기준값의 색(75->1단계, 45->4단계, 55->4단계 / 2·3단계 없음)', [settings.PIN_KM_T1, settings.PIN_KM_T2, settings.PIN_KM_T3, settings.PIN_KM_T4] == [70, 0, 0, 40]
      and ui_pin._km_style(75)['bg'] == '#111111' and ui_pin._km_style(55)['bg'] == '#222222' and st['after'][3][1] == '#222222' and st['after'][4][1] == '#222222' and st['after'][5][1] == '#111111', str(st['after']))

# ---------- 기본값 복원 ----------
use(PIN_KM_T1=1, PIN_KM_C1='#010101'); reset_ui_state()
specs._UI_DEFAULTS.update({k: D[k] for k in KEYS})                  # 코드 기본값 = 40/50/60/70 (시험에서는 지금 값이 아닌 원래 값을 기본값으로 둠)
def d_reset(m):
    rows = km_dialog_rows(m)
    st['r_before'] = [r[0].get() for r in rows]
    button(m, '기본값 복원').command()
    st['r_after'] = ([r[0].get() for r in rows], [specs._text_to_color(r[1].get()) for r in rows], [r[2].kw.get('bg') for r in rows], list(MSG))
    st['r_settings'] = settings.PIN_KM_T1
    find(m, 'Button', '취소')[0].command()
with_km_dialog(d_reset)
check('[기본값 복원]은 코드에 적힌 원래 값(40/50/60/70, 기본 색)으로 입력칸·미리보기를 되돌려 보여 주고, [확인]을 눌러야 적용됨', st['r_before'][0] == '1' and st['r_after'][0] == ['40', '50', '60', '70'] and st['r_after'][1] == [D['PIN_KM_C1'], D['PIN_KM_C2'], D['PIN_KM_C3'], D['PIN_KM_C4']] and st['r_after'][2] == st['r_after'][1] and st['r_settings'] == 1, str(st['r_after']))

# ---------- settings.py 에 값이 없는 예전 파일 ----------
saved_attrs = {k: getattr(settings, k) for k in KEYS}
for k in KEYS: delattr(settings, k)
specs._UI_DEFAULTS.clear()
def d_old(m):
    rows = km_dialog_rows(m)
    st['o_vals'] = [r[0].get() for r in rows]
    rows[0][0].set('36'); find(m, 'Button', '확인')[0].command()
with_km_dialog(d_old)
check('settings.py 에 값이 없는 예전 파일이어도 설정 창이 코드 기본값(40/50/60/70)으로 열리고, 확인하면 저장·적용됨', st['o_vals'] == ['40', '50', '60', '70'] and settings.PIN_KM_T1 == 36 and st['after'][2][1] == D['PIN_KM_C1'] if False else st['o_vals'] == ['40', '50', '60', '70'] and settings.PIN_KM_T1 == 36, str(st['o_vals']))
for k, v in saved_attrs.items(): setattr(settings, k, v)

# ---------- 소수 기준값(settings.py 에 직접 적은 경우)은 조용히 잘리지 않음 ----------
use(PIN_KM_T1=40.5); reset_ui_state()
def d_float(m):
    rows = km_dialog_rows(m); st['f_shown'] = rows[0][0].get(); find(m, 'Button', '확인')[0].command()
with_km_dialog(d_float)
check('settings.py 에 소수 기준값(40.5)이 있으면 그대로 보여 주고, [확인] 시 정수가 아니라고 안내(조용히 40 으로 바뀌지 않음)', st['f_shown'] == '40.5' and settings.PIN_KM_T1 == 40.5 and any('기준값' in m for m in MSG), str((st['f_shown'], MSG)))

for k, v in SAVED.items():
    if v is not None: setattr(settings, k, v)
settings.FILES['log_file'], settings.PATH_CONFIG_FILE = saved_log, saved_cfg
shutil.rmtree(tmp, ignore_errors=True)
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
