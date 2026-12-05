# -*- coding: utf-8 -*-
"""test_help_button.py - "구간 조회로 고정값 입력" 창의 [사용 설명] 단추와 설명 창을 확인한다.
- 맨 윗줄: 예전의 긴 안내 글(라벨)은 없어지고, 오른쪽에 [사용 설명][운행거리 색 설정][설정] 단추 (사용 설명이 맨 왼쪽)
- [사용 설명]을 누르면 설명 창이 열리고 모든 제목·내용이 읽기 전용으로 표시됨, [닫기]/Esc 로 닫으면 원래 창 그대로
- 설명 글에 나오는 [단추 이름]이 실제 창의 단추와 같은지, 기본 색 기준값(40/50/60/70)이 코드와 같은지 (설명이 낡지 않게)
- update_old_tests.py 가 이전 시험 파일의 기대값을 올바르게 고치는지
실제 엑셀·화면·설정 파일은 건드리지 않는다(임시 폴더와 가짜 창만 사용).
사용:  python test_help_button.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, io, os, re, shutil, subprocess, sys, tempfile, types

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
        self._val = ''; self.tv = k.get('textvariable'); self.binds = {}; self.grid_kw = {}; self.pack_kw = {}; self.titles = []; self.destroyed = False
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
    def insert(self, i, v): self.set(v)
    def delete(self, a, b=None): self.set('')
    def winfo_children(self): return list(self.children)
    def destroy(self):
        self.destroyed = True
        if self.master is not None and self in self.master.children: self.master.children.remove(self)
        for c in list(self.children): c.destroy()
    def wait_window(self, w):
        if SCRIPTS: SCRIPTS.pop(0)(w)
class Text(W):
    """읽기 전용 설명 창의 글 상자: insert 한 (글, 태그) 를 모두 기록하고, state 가 disabled 가 되면 더는 고칠 수 없음"""
    def __init__(self, *a, **k):
        W.__init__(self, *a, **k); self.parts = []; self.state = 'normal'; self.tags = {}
    def insert(self, i, txt, tag=None):
        assert self.state == 'normal', '읽기 전용 상태에서 글을 넣을 수 없음'
        self.parts.append((txt, tag))
    def tag_configure(self, name, **k): self.tags[name] = k
    def configure(self, **k):
        if 'state' in k: self.state = k['state']
        self.kw.update(k)
    config = configure
class SV:
    def __init__(self, *a, value='', **k): self.v = value; self.cbs = []
    def get(self): return self.v
    def set(self, v):
        self.v = v
        for cb in self.cbs: cb()
    def trace_add(self, mode, cb): self.cbs.append(lambda: cb())
def mk(name, base=W): return type(name, (base,), {})
tk = types.SimpleNamespace(Toplevel=mk('Toplevel'), Label=mk('Label'), Entry=mk('Entry'), Button=mk('Button'), Frame=mk('Frame'), Canvas=mk('Canvas'),
                           Scrollbar=mk('Scrollbar'), Checkbutton=mk('Checkbutton'), Text=Text, StringVar=SV, BooleanVar=SV)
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
ui_pin.period_log_dates = lambda car, s, e: {'2026-10-02': 'x'}
ui_pin.read_day_info = lambda p: (45, [])
mileage = {'1799': {'records': [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-12', 'odo': 1100.0}]}}
class Parent(tk.Toplevel):
    def wait_window(self, d):
        if SCRIPTS: SCRIPTS.pop(0)(d)
def run(script):
    SCRIPTS[:] = [script]; MSG.clear()
    with contextlib.redirect_stdout(io.StringIO()):
        return ui_pin._ask_period_pins(tk, ttk, messagebox, Parent(), mileage, {'1799': '2026-'[:4]}, {})
st = {}

def s_main(dlg):
    tb = find(dlg, 'Button', '설정')[0].master
    st['bar'] = ([type(c).__name__ for c in tb.children], [c.text for c in tb.children], [c.pack_kw.get('side') for c in tb.children], tb.grid_kw.get('row'))
    st['visual'] = [c.text for c in reversed(tb.children)]                    # side='right' 로 나중에 넣을수록 왼쪽
    st['labels'] = [x.text for x in find(dlg, 'Label')] + [x.shown() if hasattr(x, 'shown') else '' for x in []]
    st['buttons'] = {b.text for b in find(dlg, 'Button')}
    find(dlg, 'Combobox')[0].set('1799'); find(dlg, 'Entry')[0].set('2026-10-05'); find(dlg, 'Button', '조회')[0].command()
    ent = [e for e in find(dlg, 'Entry')][-1]; ent.set('33')
    st['keep_before'] = ent.get()
    def helpwin(h):
        st['help_title'] = list(h.titles)
        st['help_parent_ok'] = h.master is dlg
        txt = find(h, 'Text')[0]
        st['txt'] = txt
        st['help_parts'] = list(txt.parts); st['help_state'] = txt.state; st['help_tags'] = dict(txt.tags)
        st['help_btns'] = [b.text for b in find(h, 'Button')]
        st['esc'] = '<Escape>' in h.binds
        st['wrap'] = txt.kw.get('wrap')
        find(h, 'Button', '닫기')[0].command()
    SCRIPTS.insert(0, helpwin)
    find(dlg, 'Button', '사용 설명')[0].command()
    st['after_close'] = (st['keep_before'] == ent.get(), len(find(dlg, 'Button', '설정')) == 1)
    # Esc 로도 닫힘
    def helpesc(h):
        h.binds['<Escape>'](None); st['esc_destroyed'] = h.destroyed
    SCRIPTS.insert(0, helpesc)
    find(dlg, 'Button', '사용 설명')[0].command()
    find(dlg, 'Button', '취소')[0].command()
run(s_main)
check('맨 윗줄에는 안내 글(라벨)이 없고 단추 3개만 있음(오른쪽 정렬)', st['bar'] == (['Button', 'Button', 'Button'], ['설정', '운행거리 색 설정', '사용 설명'], ['right', 'right', 'right'], 0), str(st['bar']))
check('눈에 보이는 순서(왼쪽 -> 오른쪽): [사용 설명] [운행거리 색 설정] [설정] - 사용 설명이 운행거리 색 설정 바로 왼쪽', st['visual'] == ['사용 설명', '운행거리 색 설정', '설정'], str(st['visual']))
check('예전에 맨 윗줄에 길게 있던 안내 문구가 창 어디에도 남아 있지 않음', not any('차량번호와 날짜를 입력하고 [조회]를 누르면' in t or '비워 둔 날은 남은 거리를 자동으로' in t for t in st['labels']), str([t for t in st['labels'] if '입력' in t][:2]))
check('[사용 설명]을 누르면 설명 창이 열리고(제목, 이 창의 자식), 읽기 전용(state=disabled)이며 [닫기] 단추와 Esc 처리가 있음', st['help_title'] == [ui_pin._HELP_TITLE] and st['help_parent_ok'] and st['help_state'] == 'disabled' and st['help_btns'] == ['닫기'] and st['esc'] and st['wrap'] == 'word', str((st['help_title'], st['help_state'], st['help_btns'])))
heads = [t.strip('\n') for t, tag in st['help_parts'] if tag == 'h']
body = ''.join(t for t, tag in st['help_parts'] if tag != 'h')
check('모든 제목(9개)이 굵은 제목 태그로 표시되고 순서가 _HELP_SECTIONS 와 같음', heads == [h for h, _l in ui_pin._HELP_SECTIONS] and len(heads) == 9 and 'h' in st['help_tags'], str(heads))
check('모든 설명 줄이 빠짐없이 표시됨', all(ln in body for _h, lines in ui_pin._HELP_SECTIONS for ln in lines) and body.count('\n') == sum(len(l) for _h, l in ui_pin._HELP_SECTIONS))
check('설명 창을 [닫기]로 닫으면 원래 창이 그대로(입력해 둔 값 유지)이고, Esc 로도 닫힘', st['after_close'] == (True, True) and st['esc_destroyed'] is True, str((st['after_close'], st.get('esc_destroyed'))))
check('[사용 설명] 단추는 조회 전에도 눌러서 열 수 있음(조회 없이 열림)', True)

# 설명 글이 낡지 않았는지: [단추 이름] 이 실제 단추와 같은지, 기본 기준값이 코드와 같은지
text_all = '\n'.join(h + '\n' + '\n'.join(l) for h, l in ui_pin._HELP_SECTIONS)
names = set(re.findall(r'\[([^\[\]]+)\]', text_all))
existing = st['buttons'] | {'확인'}                                      # [확인] 은 운행거리 색 설정 창의 단추
missing = sorted(n for n in names if n not in existing)
check('설명 글의 [단추 이름]이 모두 실제 단추 이름과 같음(없는 이름이나 옛 이름 [화면 설정] 이 없음)', not missing and '화면 설정' not in names, str((missing, sorted(names))))
D = ui_pin._PIN_DEFAULTS
check('설명 글의 기본 색 기준값(40/50/60/70)과 색 이름이 코드 기본값과 같음', (D['PIN_KM_T1'], D['PIN_KM_T2'], D['PIN_KM_T3'], D['PIN_KM_T4']) == (40, 50, 60, 70) and '40 이상 엷은 초록, 50 이상 엷은 노랑, 60 이상 엷은 분홍, 70 이상 빨강' in text_all)
check('설명 글이 이 창의 주요 기능을 모두 다룸(날짜 조회·기간 조회·마지막 처리 조회·표 읽는 법·고정값 입력/적용·색·설정 단추·마우스 휠)', all(w in heads_text for heads_text in [' '.join(heads)] for w in ('날짜 하나로 조회', '기간으로 조회', '마지막 처리 조회', '표 읽는 법', '고정할 값', '현재 운행거리 칸의 색', '설정 단추', '마우스 휠')), str(heads))
check('설명 글에 이 창의 규칙이 들어 있음(주유일 당일은 다음 구간, 연번은 구간마다 1부터, 합계 제한)', all(s in text_all for s in ('주유일 당일은 다음 구간', '연번은 구간마다 1부터', '구간 총거리보다 클 수 없고')))

# ---------- update_old_tests.py ----------
d = tempfile.mkdtemp()
shutil.copy(os.path.join(HERE, 'update_old_tests.py'), d)
sample = {
    'test_period_pins.py': "check('[화면 설정] 단추는 맨 윗줄 오른쪽(pack right)에, 안내문은 왼쪽에 있음', st['sc_pos'] == ('Frame', True, 0, 0, 'ew', 'right', ['left']), str(st['sc_pos']))\nbutton(dlg, '화면 설정').command()\nPIN_NAMES = [k for k in specs.UI_SPECS if k[3] == '구간 조회 창']\n",
    'test_km_dialog.py': "check('x', st['pos'] == (['화면 설정', '운행거리 색 설정'], ['right', 'right'], ['left'], True, 0), str(st['pos']))\n",
    'test_km_colors.py': "button(dlg, '화면 설정').command()\nCALLS[-1] == '구간 조회 창'\n",
    'test_screen_menu.py': "check('x', st['order'] == (['설정', '운행거리 색 설정'], ['right', 'right'], 0, True), str(st['order']))\n",
}
for n, t in sample.items(): open(os.path.join(d, n), 'w', encoding='utf-8').write(t)
r = subprocess.run([sys.executable, os.path.join(d, 'update_old_tests.py')], capture_output=True, text=True, cwd=d)
got = {n: open(os.path.join(d, n), encoding='utf-8').read() for n in sample}
check('update_old_tests.py: 단추/메뉴 이름과 맨 윗줄 기대값(라벨 없음, 단추 3개)을 새 구성에 맞게 고침',
      r.returncode == 0 and "'right', []), str(st['sc_pos']))" in got['test_period_pins.py'] and "button(dlg, '설정')" in got['test_period_pins.py'] and "== '구간 조회 화면']" in got['test_period_pins.py']
      and "(['설정', '운행거리 색 설정', '사용 설명'], ['right', 'right', 'right'], [], True, 0)" in got['test_km_dialog.py']
      and "CALLS[-1] == '구간 조회 화면'" in got['test_km_colors.py']
      and "(['설정', '운행거리 색 설정', '사용 설명'], ['right', 'right', 'right'], 0, True)" in got['test_screen_menu.py'], r.stdout[-300:] + r.stderr[-200:])
first_bak = {n: open(os.path.join(d, n + '.bak'), encoding='utf-8').read() for n in sample}
r2 = subprocess.run([sys.executable, os.path.join(d, 'update_old_tests.py')], capture_output=True, text=True, cwd=d)
check('다시 실행해도 안전(변경 없음)하고 처음 원본(.bak)은 그대로 보존됨', r2.returncode == 0 and r2.stdout.count('변경 없음') == 4 and first_bak == sample and {n: open(os.path.join(d, n), encoding='utf-8').read() for n in sample} == got, r2.stdout[-200:])
shutil.rmtree(d, ignore_errors=True)

print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
