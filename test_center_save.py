# -*- coding: utf-8 -*-
"""test_center_save.py - 구간 조회 창의 위치(정중앙)와 화면 설정 창의 [저장] 단추를 확인한다.
1) 구간 조회 창: 만들 때 투명 -> 정중앙 -> 서서히 표시, 표가 그려져 창이 늘어나면 다시 정중앙(사용자가 옮겼으면 그대로), 크기 설정이 바뀌면 다시 정중앙
2) 화면 설정 창: 체크 '이 화면 설정을 다음에도 계속 사용'이 없고, [확인]=이번 실행에만, [저장]=적용+설정 파일 저장
3) 구간 조회 창의 [설정]: '구간 조회 화면' 메뉴만 열리고, 숨겨진 메뉴의 값은 그대로 보존되며 저장 때도 전체 값이 저장됨
4) update_old_tests.py 규칙(이전 시험 파일 기대값 보정)
실제 엑셀·화면·설정 파일은 건드리지 않는다(임시 폴더와 가짜 창만 사용).
사용:  python test_center_save.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, io, os, shutil, subprocess, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import settings, specs, storage
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

SCRIPTS = []
class W:
    def __init__(self, *a, **k):
        self.kw = dict(k); self.children = []; self.text = k.get('text', ''); self.command = k.get('command')
        self._val = ''; self.tv = k.get('textvariable'); self.binds = {}; self.grid_kw = {}; self.pack_kw = {}; self.titles = []; self.geoms = []
        self.size = (900, 500); self.pos = (100, 100)
        self.master = a[0] if a and isinstance(a[0], W) else None
        if self.master is not None: self.master.children.append(self)
    def __getattr__(self, n):
        if n.startswith('__'): raise AttributeError(n)
        return lambda *a, **k: None
    def grid(self, **k): self.grid_kw = k
    def pack(self, **k): self.pack_kw = k
    def title(self, t=None): self.titles.append(t)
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
    def destroy(self):
        if self.master is not None and self in self.master.children: self.master.children.remove(self)
        for c in list(self.children): c.destroy()
    def geometry(self, g=None):
        if g is not None: self.geoms.append(g)
    def winfo_width(self): return self.size[0]
    def winfo_height(self): return self.size[1]
    def winfo_x(self): return self.pos[0]
    def winfo_y(self): return self.pos[1]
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
    def __init__(self, *a, **k): W.__init__(self, *a, **k); self.added = []; self.selected = None
    def add(self, child, text=''): self.added.append((child, text)); self.selected = self.selected or child
    def select(self, child): self.selected = child
def mk(name): return type(name, (W,), {})
tk = types.SimpleNamespace(Toplevel=mk('Toplevel'), Label=mk('Label'), Entry=mk('Entry'), Button=mk('Button'), Frame=mk('Frame'), Canvas=mk('Canvas'),
                           Scrollbar=mk('Scrollbar'), Checkbutton=mk('Checkbutton'), Text=mk('Text'), StringVar=SV, BooleanVar=SV)
ttk = types.SimpleNamespace(Combobox=mk('Combobox'), Separator=mk('Separator'))
MSG = []
messagebox = types.SimpleNamespace(showwarning=lambda t, m, **k: MSG.append(m), showinfo=lambda *a, **k: None, showerror=lambda t, m, **k: MSG.append(m), askyesno=lambda *a, **k: True)
fake_tk = types.ModuleType('tkinter'); fake_tk.__dict__.update(vars(tk))
fake_ttk = types.ModuleType('tkinter.ttk'); fake_ttk.__dict__.update(vars(ttk))
fake_mb = types.ModuleType('tkinter.messagebox'); fake_mb.__dict__.update(vars(messagebox))
fake_tk.ttk, fake_tk.messagebox = fake_ttk, fake_mb
def walk(w):
    for c in w.children:
        yield c; yield from walk(c)
def find(root, cls, text=None):
    return [x for x in walk(root) if type(x).__name__ == cls and (text is None or x.text == text)]

sys.modules['engine'] = types.ModuleType('engine')
import ui_pin
tmp = tempfile.mkdtemp()
saved_log, saved_cfg = settings.FILES['log_file'], settings.PATH_CONFIG_FILE
settings.FILES['log_file'] = os.path.join(tmp, 'data', 'log.json'); os.makedirs(os.path.dirname(settings.FILES['log_file']))
settings.PATH_CONFIG_FILE = os.path.join(tmp, 'cfg', settings.PATH_CONFIG_NAME); os.makedirs(os.path.dirname(settings.PATH_CONFIG_FILE))
specs._UI_DEFAULTS.clear()

# ================= 1) 구간 조회 창의 위치 =================
ORDER = []
orig = {n: getattr(ui_pin, n) for n in ('_hide_until_ready', '_schedule_fade_in', '_center_on_parent', '_recenter', '_keep_centered', '_outer_box', '_monitor_work_area')}
ui_pin._hide_until_ready = lambda w: ORDER.append('hide')
ui_pin._schedule_fade_in = lambda w, *a, **k: ORDER.append('fade')
ui_pin._center_on_parent = lambda w, p: ORDER.append('center')
ui_pin.period_log_dates = lambda car, s, e: {'2026-10-02': 'x'}
ui_pin.read_day_info = lambda p: (45, [])
mileage = {'1799': {'records': [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-12', 'odo': 1100.0}]}}
class Parent(tk.Toplevel):
    def wait_window(self, d):
        ORDER.append('wait')
        if SCRIPTS: SCRIPTS.pop(0)(d)
def run_pin(script):
    SCRIPTS[:] = [script]; MSG.clear()
    with contextlib.redirect_stdout(io.StringIO()):
        return ui_pin._ask_period_pins(tk, ttk, messagebox, Parent(), mileage, {'1799': '2026'}, {})
st = {}
def s_open(dlg):
    st['order_at_open'] = list(ORDER)
    find(dlg, 'Button', '취소')[0].command()
run_pin(s_open)
check("창을 만들 때 투명 -> 정중앙 -> 서서히 표시 -> 대기 순서", st['order_at_open'] == ['hide', 'center', 'fade', 'wait'], str(st['order_at_open']))

# _recenter 계산
class Win(W): pass
parent = Win(); win = Win()
ui_pin._outer_box = lambda w: (500, 200, 1000, 700) if w is parent else (0, 0, 1000, 600)       # (x, y, 폭, 높이) 바깥 상자
ui_pin._monitor_work_area = lambda x, y: (0, 0, 1920, 1040)
win.size = (1000, 600)
ui_pin._recenter(win, parent)
check("_recenter: 부모 정중앙 = 부모 x + (부모 폭-창 폭)/2, y + (부모 높이-창 높이)/2", win.geoms[-1] == '+500+250', str(win.geoms))
ui_pin._outer_box = lambda w: (0, 0, 1700, 600) if w is win else (100, 200, 800, 700)
ui_pin._recenter(win, parent)
check("_recenter: 창이 부모보다 넓어 모니터 왼쪽 밖으로 나가면 모니터 안으로 밀어 넣음(x=0)", win.geoms[-1] == '+0+250', str(win.geoms[-1]))
ui_pin._outer_box = lambda w: (0, 0, 1700, 600) if w is win else (1500, 200, 800, 700)
ui_pin._recenter(win, parent)
check("_recenter: 오른쪽 밖으로 나가면 모니터 안으로 밀어 넣음(x = 1920-1700)", win.geoms[-1] == '+220+250', str(win.geoms[-1]))
ui_pin._outer_box = orig['_outer_box']; ui_pin._monitor_work_area = orig['_monitor_work_area']

# _keep_centered 규칙
calls = []
ui_pin._recenter = lambda w, p: (calls.append('recenter'), setattr(w, 'pos', (50, 60)))
w1 = Win(); w1.size, w1.pos = (800, 500), (200, 100); tr = {'size': None, 'pos': None}
ui_pin._keep_centered(w1, parent, tr)
check("_keep_centered: 처음 부르면 기준(크기·위치)만 기록하고 움직이지 않음", tr == {'size': (800, 500), 'pos': (200, 100)} and calls == [], str(tr))
ui_pin._keep_centered(w1, parent, tr)
check("크기가 같으면 아무것도 안 함", calls == [])
w1.size = (1100, 640)                                     # 표가 그려져 창이 오른쪽·아래로 늘어남
ui_pin._keep_centered(w1, parent, tr)
check("창이 늘어났고 사용자가 옮기지 않았으면 정중앙으로 다시 맞추고 기준을 새로 기록", calls == ['recenter'] and tr == {'size': (1100, 640), 'pos': (50, 60)}, str((calls, tr)))
w1.size, w1.pos = (1300, 700), (400, 300)                  # 사용자가 옮긴 뒤 다시 늘어남
ui_pin._keep_centered(w1, parent, tr)
check("사용자가 창을 직접 옮겼다면(위치가 다름) 늘어나도 건드리지 않음", calls == ['recenter'] and tr['pos'] == (400, 300) and tr['size'] == (1300, 700), str((calls, tr)))
w2 = Win(); w2.size, w2.pos = (None, None), (None, None); tr2 = {'size': None, 'pos': None}
ui_pin._keep_centered(w2, parent, tr2); ui_pin._keep_centered(w2, parent, tr2)
check("크기를 알 수 없는 환경(가짜 창 등)에서도 오류 없이 지나감", calls == ['recenter'])
ui_pin._recenter, ui_pin._keep_centered = orig['_recenter'], orig['_keep_centered']

# 통합: 조회하면 그리기 전·후에 _keep_centered 호출, 크기 설정이 바뀌면 _recenter
KC, RC = [], []
ui_pin._keep_centered = lambda w, p, t: KC.append(1)
ui_pin._recenter = lambda w, p: RC.append(1)
def s_query(dlg):
    find(dlg, 'Combobox')[0].set('1799'); find(dlg, 'Entry')[0].set('2026-10-05')
    n0 = len(KC); find(dlg, 'Button', '조회')[0].command()
    st['kc_per_show'] = len(KC) - n0
    fake = types.ModuleType('ui_screen')
    def ask(parent_, start_tab=None):
        st['ask_args'] = start_tab; settings.PIN_WINDOW_WIDTH, settings.PIN_WINDOW_HEIGHT = 1100, 700; return True
    fake.ask_screen_options = ask; sys.modules['ui_screen'] = fake
    RC.clear(); find(dlg, 'Button', '설정')[0].command()
    st['rc_after_size'] = len(RC); st['geom'] = list(dlg.geoms)
    settings.PIN_WINDOW_WIDTH, settings.PIN_WINDOW_HEIGHT = 0, 0
    fake.ask_screen_options = lambda parent_, start_tab=None: True
    RC.clear(); find(dlg, 'Button', '설정')[0].command()
    st['rc_after_reset'] = len(RC); st['geom2'] = list(dlg.geoms)
    RC.clear(); fake.ask_screen_options = lambda parent_, start_tab=None: True
    find(dlg, 'Button', '설정')[0].command()
    st['rc_nochange'] = len(RC)
    find(dlg, 'Button', '취소')[0].command()
saved_w, saved_h = settings.PIN_WINDOW_WIDTH, settings.PIN_WINDOW_HEIGHT
run_pin(s_query)
settings.PIN_WINDOW_WIDTH, settings.PIN_WINDOW_HEIGHT = saved_w, saved_h
check("조회로 표를 그릴 때 그리기 전·후 두 번 정중앙을 확인함(_keep_centered)", st['kc_per_show'] == 2, str(st['kc_per_show']))
check("[설정]으로 창 크기를 바꾸면(가로 1100·세로 700) 그 크기로 맞추고 정중앙에 다시 맞춤, 메뉴 이름은 구간 조회 화면", st['ask_args'] == '구간 조회 화면' and '1100x700' in st['geom'] and st['rc_after_size'] == 1, str((st['ask_args'], st['geom'], st['rc_after_size'])))
check("크기를 다시 자동(0)으로 되돌려도 정중앙에 다시 맞춤(원래 크기로 복귀)", st['rc_after_reset'] == 1 and '' in st['geom2'], str(st['geom2'][-1:]))
check("크기 설정을 바꾸지 않았다면(색만 변경 등) 창을 다시 옮기지 않음", st['rc_nochange'] == 0, str(st['rc_nochange']))
for n, f in orig.items(): setattr(ui_pin, n, f)

# ================= 2)·3) 화면 설정 창 =================
import ui_screen
importlib = __import__('importlib'); sys.modules.pop('ui_screen', None); ui_screen = importlib.import_module('ui_screen')
sys.modules.update({'tkinter': fake_tk, 'tkinter.ttk': fake_ttk, 'tkinter.messagebox': fake_mb})
ui_screen._make_color_tabs = lambda tk_, master: Tabs(master)
ui_screen._center_on_parent = lambda *a, **k: None
ui_screen._hide_until_ready = lambda *a, **k: None
ui_screen._schedule_fade_in = lambda *a, **k: None
SAVED = []
ui_screen._save_ui = lambda new: (SAVED.append(dict(new)), '설정을 저장했습니다.')[1]
def build(start_tab=None, script=None):
    SCRIPTS[:] = [script]
    class P(tk.Toplevel):
        def wait_window(self, d):
            if SCRIPTS: SCRIPTS.pop(0)(d)
    MSG.clear(); SAVED.clear()
    with contextlib.redirect_stdout(io.StringIO()) as out:
        ok = ui_screen.ask_screen_options(P(), start_tab=start_tab) if start_tab else ui_screen.ask_screen_options(P())
    return ok, out.getvalue()
def snapshot(dlg):
    nb = [c for c in dlg.children if type(c).__name__ == 'Tabs'][0]
    bar = find(dlg, 'Button', '확인')[0].master
    return {'tabs': [t.strip() for _f, t in nb.added], 'btn': [b.text for b in bar.children if type(b).__name__ == 'Button'], 'sides': [b.pack_kw.get('side') for b in bar.children],
            'checks': [(x.text, x.grid_kw.get('row'), x.grid_kw.get('column')) for x in find(dlg, 'Checkbutton')], 'labels': [x.text for x in find(dlg, 'Label')],
            'combos': len(find(dlg, 'Combobox')), 'selected': [t.strip() for f, t in nb.added if f is nb.selected]}
def s_full(dlg):
    st['full'] = snapshot(dlg); find(dlg, 'Button', '취소')[0].command()
build(script=s_full)
f = st['full']
check("화면 설정 창(모든 메뉴): 메뉴 4개와 체크 '이 화면 설정을 다음에도 계속 사용'이 없어짐(남은 체크는 글자 비율 하나뿐)", f['tabs'] == ['메인 화면', '현황 화면', '색상·글자', '구간 조회 화면'] and not any('다음에도 계속 사용' in t for t, _r, _c in f['checks']) and len(f['checks']) == 1 and not any('다음에도 계속 사용 (체크' in t for t in f['labels']), str(f['checks']))
check("단추 구성: [기본값 복원] [확인] [저장] ... [취소(오른쪽 끝)]", f['btn'] == ['기본값 복원', '확인', '저장', '취소'] and f['sides'] == ['left', 'left', 'left', 'right'], str((f['btn'], f['sides'])))
check("저장 위치 안내 글은 그대로 있고, 확인/저장 차이 설명 글이 생김", any(t.startswith('저장 위치:') for t in f['labels']) and any('[확인]' in t and '[저장]' in t for t in f['labels']), str([t for t in f['labels'] if '[' in t][:2]))

def s_ok(dlg):
    find(dlg, 'Combobox')[0].set('900'); find(dlg, 'Button', '확인')[0].command()
before = {k[0]: specs._ui_get(k[0]) for k in specs.UI_SPECS}
ok, out = build(script=s_ok)
changed = [k for k in before if specs._ui_get(k) != before[k]]
check("[확인]: 적용만 하고 저장하지 않음(이번 실행에만 적용 안내, 저장 호출 없음)", ok is True and SAVED == [] and '이번 실행에만 적용' in out and len(changed) == 1, str((ok, SAVED, changed, out.strip())))
for k in changed: specs._ui_set(k, before[k])
def s_save(dlg):
    find(dlg, 'Combobox')[0].set('900'); find(dlg, 'Button', '저장')[0].command()
ok, out = build(script=s_save)
changed = [k for k in before if specs._ui_get(k) != before[k]]
check("[저장]: 적용하고 설정 파일에도 저장(저장 1번, 모든 항목 포함, 바꾼 값 반영)", ok is True and len(SAVED) == 1 and set(SAVED[0]) == set(before) and SAVED[0][changed[0]] == specs._ui_get(changed[0]) and len(changed) == 1 and '설정을 저장했습니다' in out, str((ok, len(SAVED), changed)))
for k in changed: specs._ui_set(k, before[k])
def s_bad(dlg):
    find(dlg, 'Combobox')[0].set('abc'); find(dlg, 'Button', '저장')[0].command(); st['bad'] = (list(MSG), list(SAVED)); find(dlg, 'Button', '취소')[0].command()
ok, out = build(script=s_bad)
check("잘못된 입력이면 [저장]해도 저장하지 않고 오류 안내만 함(창은 그대로, 취소하면 False)", ok is False and st['bad'][1] == [] and len(st['bad'][0]) == 1, str(st['bad']))

# 구간 조회 화면만 열기
def s_only(dlg):
    st['only'] = snapshot(dlg)
    nb = [c for c in dlg.children if type(c).__name__ == 'Tabs'][0]
    st['only_boxes'] = len(find(dlg, 'Combobox'))
    cb = find(dlg, 'Combobox')
    cb[2].set('#123456')                                      # 컬럼명 줄 배경색
    st['reset_before'] = cb[2].get()
    find(dlg, 'Button', '기본값 복원')[0].command()
    st['reset_after'] = cb[2].get()
    cb[2].set('#123456'); find(dlg, 'Button', '저장')[0].command()
before = {k[0]: specs._ui_get(k[0]) for k in specs.UI_SPECS}
ok, out = build('구간 조회 화면', s_only)
o = st['only']
check("start_tab='구간 조회 화면': 그 메뉴 하나만 보이고(21항목), 글자 비율 체크 등 다른 메뉴 항목은 만들지 않음", o['tabs'] == ['구간 조회 화면'] and st['only_boxes'] == 21 and o['checks'] == [] and o['selected'] == ['구간 조회 화면'], str((o['tabs'], st['only_boxes'], o['checks'])))
check("그 메뉴 전용 안내 제목이 보임", any(t.startswith("'구간 조회 화면' 메뉴") for t in o['labels']), str([t for t in o['labels'] if '메뉴' in t][:1]))
check("[기본값 복원]은 보이는 항목만 되돌림", st['reset_before'] == '#123456' and st['reset_after'] != '#123456', str((st['reset_before'], st['reset_after'])))
after = {k[0]: specs._ui_get(k[0]) for k in specs.UI_SPECS}
diff = [k for k in before if before[k] != after[k]]
check("보이지 않는 메뉴의 값은 그대로이고, [저장]하면 모든 항목(숨긴 메뉴 포함)이 저장됨, 바꾼 것은 PIN_HEAD_BG 하나", ok is True and diff == ['PIN_HEAD_BG'] and len(SAVED) == 1 and set(SAVED[0]) == set(before) and all(SAVED[0][k] == before[k] for k in before if k != 'PIN_HEAD_BG'), str((diff, len(SAVED))))
specs._ui_set('PIN_HEAD_BG', before['PIN_HEAD_BG'])
def s_unknown(dlg):
    st['unk'] = snapshot(dlg)['tabs']; find(dlg, 'Button', '취소')[0].command()
build('없는메뉴', s_unknown)
check("없는 메뉴 이름이면 모든 메뉴를 보여 줌", st['unk'] == ['메인 화면', '현황 화면', '색상·글자', '구간 조회 화면'], str(st['unk']))
def s_sep(dlg):
    nb = [c for c in dlg.children if type(c).__name__ == 'Tabs'][0]
    fr = nb.added[0][0]; st['sep'] = len(find(fr, 'Separator')); find(dlg, 'Button', '취소')[0].command()
build('구간 조회 화면', s_sep)
check("구분선(원래 항목 / 현재 운행거리 항목)은 이 메뉴만 열어도 그대로 그려짐", st['sep'] == 1, str(st['sep']))

# ================= 4) update_old_tests.py =================
d = tempfile.mkdtemp()
shutil.copy(os.path.join(HERE, 'update_old_tests.py'), d)
sample = {'test_help_button.py': "existing = st['buttons'] | {'확인'}                                      # [확인] 은 운행거리 색 설정 창의 단추\n"}
for n, t in sample.items(): open(os.path.join(d, n), 'w', encoding='utf-8').write(t)
r = subprocess.run([sys.executable, os.path.join(d, 'update_old_tests.py')], capture_output=True, text=True, cwd=d)
got = open(os.path.join(d, 'test_help_button.py'), encoding='utf-8').read()
check("update_old_tests.py: 설명 글의 단추 이름 시험에 [저장]을 허용하도록 고침", r.returncode == 0 and "{'확인', '저장'}" in got, r.stdout[-200:] + r.stderr[-200:])
shutil.rmtree(d, ignore_errors=True)

settings.FILES['log_file'], settings.PATH_CONFIG_FILE = saved_log, saved_cfg
shutil.rmtree(tmp, ignore_errors=True)
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
