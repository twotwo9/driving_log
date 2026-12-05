# -*- coding: utf-8 -*-
"""test_line1_align.py - "구간 조회로 고정값 입력" 창에서 '차량번호'가 있는 줄과 [사용 설명] 등 단추가 같은 줄·같은 높이에 놓이는지 확인한다.
- 별도의 맨 윗 제목줄이 없고, 한 줄(line1)에 왼쪽 차량번호·날짜·[조회]·[조회 이력 관리], 오른쪽 끝 [사용 설명][운행거리 색 설정][설정]
- 두 묶음이 모두 세로 가운데(anchor=center)로 놓이고 위쪽 여백이 따로 없어 높이가 같음 (간단한 배치 계산으로 세로 가운데 위치를 비교)
- 단추 3개가 그대로 동작(설명 창 / 운행거리 색 설정 창 / 화면 설정 창)하고 아래 [기간 조회] 줄은 line1 아래에 있음
- update_old_tests.py 가 이전 시험 파일의 기대값을 올바르게 고치는지
실제 엑셀·화면·설정 파일은 건드리지 않는다(임시 폴더와 가짜 창만 사용).
사용:  python test_line1_align.py        (프로그램 파일과 같은 폴더에서 실행)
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
        self._val = ''; self.tv = k.get('textvariable'); self.binds = {}; self.grid_kw = {}; self.pack_kw = {}; self.titles = []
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
MSG = []
messagebox = types.SimpleNamespace(showwarning=lambda t, m, **k: MSG.append(m), showinfo=lambda *a, **k: None, showerror=lambda t, m, **k: MSG.append(m), askyesno=lambda *a, **k: True)
def walk(w):
    for c in w.children:
        yield c; yield from walk(c)
def find(root, cls, text=None):
    return [x for x in walk(root) if type(x).__name__ == cls and (text is None or x.text == text)]

sys.modules['engine'] = types.ModuleType('engine')
import ui_pin
ui_pin._center_on_parent = lambda *a, **k: None
mileage = {'1799': {'records': [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-12', 'odo': 1100.0}]}}
class Parent(tk.Toplevel):
    def wait_window(self, d):
        if SCRIPTS: SCRIPTS.pop(0)(d)
def run(script):
    SCRIPTS[:] = [script]; MSG.clear()
    with contextlib.redirect_stdout(io.StringIO()):
        return ui_pin._ask_period_pins(tk, ttk, messagebox, Parent(), mileage, {'1799': '2026'}, {})

# 간단한 pack 배치 계산: 같은 줄 안에서 side=left/right 로 놓은 자식들은 가장 높은 자식의 높이(+위아래 여백)를 줄 높이로 하고,
# anchor 가 center(기본) 이면 줄 안에서 세로 가운데에 놓인다. 위젯 높이(px)는 종류별 대략값.
HEIGHT = {'Label': 18, 'Entry': 22, 'Combobox': 24, 'Button': 26}
def pad_y(w):
    p = w.pack_kw.get('pady', 0)
    return (p, p) if isinstance(p, int) else tuple(p)
def height_of(w):
    if type(w).__name__ == 'Frame':
        return (max((height_of(c) + sum(pad_y(c)) for c in w.children), default=0))
    return HEIGHT[type(w).__name__]
def center_y(target, root):
    """root(맨 위 줄)에서 target 위젯의 세로 가운데 위치(px). 경로 위 각 줄에서 anchor 가 center 인 것만 가운데로 놓는다고 계산."""
    path, w = [], target
    while w is not root:
        path.append(w); w = w.master
    path.append(root); path.reverse()
    y = 0.0
    for parent, child in zip(path, path[1:]):
        line_h = height_of(parent)
        child_h = height_of(child) + sum(pad_y(child))
        anchor = child.pack_kw.get('anchor', 'center')
        top = {'center': (line_h - child_h) / 2, 'n': 0, 'nw': 0, 'ne': 0, 's': line_h - child_h, 'sw': line_h - child_h, 'se': line_h - child_h}.get(anchor, (line_h - child_h) / 2)
        y += top + pad_y(child)[0]
    return y + height_of(target) / 2

st = {}
def s_layout(dlg):
    lab = find(dlg, 'Label', '차량번호')[0]
    help_btn = find(dlg, 'Button', '사용 설명')[0]
    top, btns = lab.master, help_btn.master
    line1 = top.master
    st['common'] = (line1 is btns.master, line1.master.grid_kw.get('row'), line1.pack_kw.get('side'), line1.pack_kw.get('fill'))
    st['sides'] = (top.pack_kw.get('side'), top.pack_kw.get('anchor'), btns.pack_kw.get('side'), btns.pack_kw.get('anchor'))
    st['direct_grid_rows'] = sorted({c.grid_kw.get('row') for c in dlg.children if c.grid_kw.get('row') is not None})
    st['no_titlebar'] = not any(type(c).__name__ == 'Frame' and c.grid_kw.get('row') == 0 for c in dlg.children)
    st['btn_texts'] = ([b.text for b in btns.children], [b.pack_kw.get('side') for b in btns.children], [pad_y(b) for b in btns.children])
    st['left_texts'] = [type(c).__name__ + ':' + (c.text if type(c).__name__ in ('Label', 'Button') else '') for c in top.children]
    st['left_pady'] = {pad_y(c) for c in top.children}
    qb = line1.master
    st['qb_children'] = ([c.pack_kw.get('side') for c in qb.children], [find(c, 'Button', '기간 조회') != [] for c in qb.children])
    root = line1
    st['cy'] = {w.text or type(w).__name__: center_y(w, root) for w in (lab, find(dlg, 'Entry')[0], find(dlg, 'Combobox')[0], find(dlg, 'Button', '조회')[0], help_btn,
                                                                         find(dlg, 'Button', '운행거리 색 설정')[0], find(dlg, 'Button', '설정')[0])}
    st['line_h'] = height_of(line1)
    # 단추 3개가 그대로 동작
    for name in ('사용 설명', '운행거리 색 설정', '설정'):
        pass
    opened = []
    def watch(win):
        opened.append(list(win.titles)); win.master.children  # 설명 창/운행거리 색 설정 창이 열렸음을 기록
        for b in find(win, 'Button'):
            if b.text in ('닫기', '취소'):
                b.command(); return
    SCRIPTS.insert(0, watch); help_btn.command()
    SCRIPTS.insert(0, watch); find(dlg, 'Button', '운행거리 색 설정')[0].command()
    called = []
    m = types.ModuleType('ui_screen'); m.ask_screen_options = lambda parent, start_tab=None: (called.append((parent is dlg, start_tab)), False)[1]
    sys.modules['ui_screen'] = m
    find(dlg, 'Button', '설정')[0].command()
    st['opened'] = opened; st['called'] = called
    find(dlg, 'Button', '취소')[0].command()
run(s_layout)
check('차량번호 줄과 [사용 설명] 단추는 같은 한 줄(line1)에 있고, 그 줄은 창의 첫 줄(1행)에 위로 가득 늘어남', st['common'] == (True, 1, 'top', 'x'), str(st['common']))
check('별도의 맨 윗 제목줄(0행)이 없음: 창 안 첫 줄이 곧 차량번호 줄', st['no_titlebar'] and st['direct_grid_rows'] and st['direct_grid_rows'][0] == 1, str(st['direct_grid_rows']))
check('왼쪽 묶음(차량번호·날짜·조회…)은 왼쪽, 단추 묶음은 오른쪽 끝에 놓이고 둘 다 세로 가운데 정렬', st['sides'] == ('left', 'center', 'right', 'center'), str(st['sides']))
check('단추 묶음에는 [설정] [운행거리 색 설정] [사용 설명] 3개(오른쪽으로 쌓아 눈에는 사용 설명이 가장 왼쪽)이고 위아래 여백이 없음', st['btn_texts'] == (['설정', '운행거리 색 설정', '사용 설명'], ['right', 'right', 'right'], [(0, 0)] * 3), str(st['btn_texts']))
check('왼쪽 묶음 위젯에도 위아래 여백이 없음(높이 어긋남 방지)', st['left_pady'] == {(0, 0)}, str(st['left_pady']))
check('왼쪽 묶음의 순서 그대로: 차량번호 글자 / 차량 콤보 / 날짜 글자 / 날짜 칸 / [조회] / [조회 이력 관리]', st['left_texts'] == ['Label:차량번호', 'Combobox:', 'Label:날짜', 'Entry:', 'Button:조회', 'Button:조회 이력 관리'], str(st['left_texts']))
check('[기간 조회] 줄은 line1 바로 아래에 따로 있음', st['qb_children'] == (['top', 'top'], [False, True]), str(st['qb_children']))
cy = st['cy']
check("세로 가운데 위치가 같음: '차량번호' 글자·날짜 칸·콤보·[조회]·[사용 설명]·[운행거리 색 설정]·[설정] 모두 같은 높이(줄 높이의 가운데)", len({round(v, 2) for v in cy.values()}) == 1 and abs(list(cy.values())[0] - st['line_h'] / 2) < 0.01, str(cy))
check("[사용 설명] 단추와 '차량번호' 글자의 세로 가운데 위치 차이가 0px", abs(cy['사용 설명'] - cy['차량번호']) < 0.01, str((cy['사용 설명'], cy['차량번호'])))
# 계산 모델이 어긋남을 잡아내는지(예전 구성: 단추가 별도 줄이거나, 한쪽이 위쪽 정렬)
import copy
def center_with(anchor_btns):
    return None
check('설정 단추 3개가 그대로 동작: [사용 설명] -> 설명 창, [운행거리 색 설정] -> 색 설정 창이 열리고, [설정] -> 화면 설정 창을 구간 조회 화면 메뉴로 호출', [t[0] for t in st['opened']] == [ui_pin._HELP_TITLE, '현재 운행거리 색 설정'] and st['called'] == [(True, '구간 조회 화면')], str((st['opened'], st['called'])))

# 감시용: 모델이 정말 높이 차이를 잡는지 - 단추 묶음에만 위쪽 여백을 주면 달라져야 함
def s_model(dlg):
    help_btn = find(dlg, 'Button', '사용 설명')[0]; btns = help_btn.master; lab = find(dlg, 'Label', '차량번호')[0]
    root = btns.master
    base = center_y(help_btn, root) - center_y(lab, root)
    btns.pack_kw['pady'] = (8, 0)                    # 예전 제목줄처럼 단추 묶음에만 위쪽 여백이 있으면
    moved = center_y(help_btn, root) - center_y(lab, root)
    btns.pack_kw.pop('pady')
    st['model'] = (round(base, 2), round(moved, 2))
    find(dlg, 'Button', '취소')[0].command()
run(s_model)
check('감시: 단추 묶음에만 위쪽 여백(예전 제목줄처럼)이 있으면 세로 가운데 차이가 생김(이 시험이 높이 어긋남을 잡아냄)', st['model'][0] == 0 and st['model'][1] != 0, str(st['model']))

# ---------- update_old_tests.py ----------
d = tempfile.mkdtemp()
shutil.copy(os.path.join(HERE, 'update_old_tests.py'), d)
sample = {
    'test_period_pins.py': "check('[화면 설정] 단추는 맨 윗줄 오른쪽(pack right)에, 안내문은 왼쪽에 있음', st['sc_pos'] == ('Frame', True, 0, 0, 'ew', 'right', ['left']), str(st['sc_pos']))\nbutton(dlg, '화면 설정').command()\ncheck('x', st['lay_range'] == 1 and st['lay_rows'][:3] == (True, 'top', 'top'), 'y')\n",
    'test_km_dialog.py': "check('x', st['pos'] == (['화면 설정', '운행거리 색 설정'], ['right', 'right'], ['left'], True, 0), str(st['pos']))\n",
    'test_km_colors.py': "button(dlg, '화면 설정').command()\nCALLS[-1] == '구간 조회 창'\n",
    'test_screen_menu.py': "check('x', st['order'] == (['설정', '운행거리 색 설정'], ['right', 'right'], 0, True), str(st['order']))\n",
    'test_help_button.py': "check('x', st['bar'] == (['Button', 'Button', 'Button'], ['설정', '운행거리 색 설정', '사용 설명'], ['right', 'right', 'right'], 0), str(st['bar']))\n",
}
for n, t in sample.items(): open(os.path.join(d, n), 'w', encoding='utf-8').write(t)
r = subprocess.run([sys.executable, os.path.join(d, 'update_old_tests.py')], capture_output=True, text=True, cwd=d)
got = {n: open(os.path.join(d, n), encoding='utf-8').read() for n in sample}
check('update_old_tests.py: 이름·라벨·단추 3개·line1 이동에 맞춰 기대값을 고침',
      r.returncode == 0 and "('Frame', False, None, None, None, 'right', [])" in got['test_period_pins.py'] and "button(dlg, '설정')" in got['test_period_pins.py'] and "== (False, 'left', 'top')" in got['test_period_pins.py']
      and "(['설정', '운행거리 색 설정', '사용 설명'], ['right', 'right', 'right'], [], True, None)" in got['test_km_dialog.py']
      and "CALLS[-1] == '구간 조회 화면'" in got['test_km_colors.py']
      and "(['설정', '운행거리 색 설정', '사용 설명'], ['right', 'right', 'right'], None, True)" in got['test_screen_menu.py']
      and "['right', 'right', 'right'], None)" in got['test_help_button.py'], r.stdout[-300:] + r.stderr[-200:])
first_bak = {n: open(os.path.join(d, n + '.bak'), encoding='utf-8').read() for n in sample}
r2 = subprocess.run([sys.executable, os.path.join(d, 'update_old_tests.py')], capture_output=True, text=True, cwd=d)
check('다시 실행해도 안전(변경 없음)하고 처음 원본(.bak)은 그대로 보존됨', r2.returncode == 0 and r2.stdout.count('변경 없음') == 5 and first_bak == sample and {n: open(os.path.join(d, n), encoding='utf-8').read() for n in sample} == got, r2.stdout[-200:])
shutil.rmtree(d, ignore_errors=True)

print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
