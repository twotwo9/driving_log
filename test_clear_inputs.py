# -*- coding: utf-8 -*-
"""test_clear_inputs.py - [입력값 전체 지우기] 단추 시험 (고정값 입력 창, 구간 조회 창 각각).
- 고정값 입력 창: 입력 줄을 모두 지우고 빈 줄 하나만 남김, 뒤로가기로 남겨 둔 입력 초안도 함께 비움, 이력 파일은 건드리지 않음, 확인 질문
- 구간 조회 창: 조회한 모든 구간(보이지 않는 구간 포함)의 '고정할 값'을 지우고 미리 채워 둔 값도 비움, 확인 질문
- update_old_tests.py 규칙(이전 시험 파일 기대값 보정)
실제 엑셀·화면·설정 파일은 건드리지 않는다(임시 폴더와 가짜 창만 사용).
사용:  python test_clear_inputs.py        (프로그램 파일과 같은 폴더에서 실행)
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
MSG, YES = [], []          # MSG: (종류, 제목, 내용) 기록 / YES: askyesno 가 돌려줄 값들(없으면 True)
def _mb(kind):
    def f(title='', msg='', **k):
        MSG.append((kind, title, msg))
        return (YES.pop(0) if YES else True) if kind == 'askyesno' else None
    return f
messagebox = types.SimpleNamespace(showwarning=_mb('showwarning'), showinfo=_mb('showinfo'), showerror=_mb('showerror'), askyesno=_mb('askyesno'))
fake_tk = types.ModuleType('tkinter'); fake_tk.__dict__.update(vars(tk))
fake_ttk = types.ModuleType('tkinter.ttk'); fake_ttk.__dict__.update(vars(ttk))
fake_mb = types.ModuleType('tkinter.messagebox'); fake_mb.__dict__.update(vars(messagebox))
fake_tk.ttk, fake_tk.messagebox = fake_ttk, fake_mb
sys.modules.update({'tkinter': fake_tk, 'tkinter.ttk': fake_ttk, 'tkinter.messagebox': fake_mb})
def walk(w):
    for c in w.children:
        yield c; yield from walk(c)
def find(root, cls, text=None):
    return [x for x in walk(root) if type(x).__name__ == cls and (text is None or x.text == text)]
def asks(): return [m for m in MSG if m[0] == 'askyesno']

sys.modules['engine'] = types.ModuleType('engine')
import ui_pin
ui_pin._center_on_parent = lambda *a, **k: None
ui_pin._hide_until_ready = lambda *a, **k: None
ui_pin._schedule_fade_in = lambda *a, **k: None
class Parent(tk.Toplevel):
    def wait_window(self, d):
        if SCRIPTS: SCRIPTS.pop(0)(d)
HIST = []
ui_pin._delete_history_entries = lambda e: (HIST.append(e), 0)[1]
ui_pin._history_entries = lambda h: (HIST.append('read'), [])[1]

# ================= 1) 고정값 입력 창 =================
mileage = {'1799': {'records': [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-12', 'odo': 1100.0}]},
           '4474': {'records': [{'date': '2026-10-01', 'odo': 500.0}, {'date': '2026-10-12', 'odo': 600.0}]}}
def open_pin(script):
    SCRIPTS[:] = [script]; MSG.clear(); HIST.clear()
    with contextlib.redirect_stdout(io.StringIO()) as out:
        ret = ui_pin.ask_pinned_values(mileage, ask_first=False, parent=Parent())
    return ret, out.getvalue()
def rows_of(win):
    cbs = find(win, 'Combobox'); ens = find(win, 'Entry')
    return [(cbs[i].get(), ens[2 * i].get(), ens[2 * i + 1].get()) for i in range(len(cbs))]
def btn(win, text): return find(win, 'Button', text)[0]
st = {}
ui_pin._PIN_DRAFT[:] = [('1799', '10-05', '30'), ('4474', '10-06', '20')]
def s1(win):
    bar = btn(win, '실행').master
    st['btns'] = [b.text for b in bar.children if type(b).__name__ == 'Button']
    st['before'] = rows_of(win)
    YES[:] = [True]; btn(win, ui_pin._CLEAR_ALL_TEXT).command()
    st['after'] = rows_of(win); st['draft'] = list(ui_pin._PIN_DRAFT); st['ask'] = asks()
    btn(win, '뒤로가기').command()
ret, out = open_pin(s1)
check("고정값 입력 창 단추 순서: [구간 조회로 입력] [행 추가] [입력값 전체 지우기] [이전 입력 불러오기] [이전 이력 지우기] [뒤로가기] [실행] ... [프로그램 종료]",
      st['btns'] == ['구간 조회로 입력', '행 추가', '입력값 전체 지우기', '이전 입력 불러오기', '이전 이력 지우기', '뒤로가기', '실행', '프로그램 종료'], str(st['btns']))
check("기존에 남아 있던 입력 2줄이 복원돼 열림(문제 상황 재현)", st['before'] == [('1799', '10-05', '30'), ('4474', '10-06', '20')], str(st['before']))
check("[입력값 전체 지우기] 확인(예) -> 모두 지우고 빈 줄 하나만 남음, 뒤로가기용 입력 초안도 비워짐", st['after'] == [('', '', '')] and st['draft'] == [], str((st['after'], st['draft'])))
check("확인 질문에 지울 줄 수(2줄)가 보임, 이전 이력 파일은 읽지도 지우지도 않음", len(st['ask']) == 1 and '2줄' in st['ask'][0][2] and HIST == [], str((st['ask'], HIST)))
check("지운 뒤 [뒤로가기]하면 초안이 비어 있고, 창을 다시 열면 빈 줄 하나로 열림", ui_pin._PIN_DRAFT == [] and ret == ui_pin.PIN_BACK, str(ui_pin._PIN_DRAFT))
def s1b(win):
    st['reopen'] = rows_of(win); btn(win, '뒤로가기').command()
open_pin(s1b)
check("다시 열면 빈 줄 하나(예전 값이 되살아나지 않음)", st['reopen'] == [('', '', '')], str(st['reopen']))
ui_pin._PIN_DRAFT[:] = [('1799', '10-05', '30'), ('4474', '10-06', '20')]
def s2(win):
    YES[:] = [False]; btn(win, ui_pin._CLEAR_ALL_TEXT).command()
    st['no'] = (rows_of(win), list(ui_pin._PIN_DRAFT), len(asks()))
    btn(win, '프로그램 종료').command()
open_pin(s2)
check("확인에서 아니오 -> 아무것도 지우지 않음", st['no'] == ([('1799', '10-05', '30'), ('4474', '10-06', '20')], [('1799', '10-05', '30'), ('4474', '10-06', '20')], 1), str(st['no']))
ui_pin._PIN_DRAFT[:] = []
def s3(win):
    btn(win, ui_pin._CLEAR_ALL_TEXT).command()
    st['empty'] = (rows_of(win), len(asks()), [m[0] for m in MSG])
    btn(win, '프로그램 종료').command()
open_pin(s3)
check("지울 값이 없으면 확인 질문 없이 '지울 입력값이 없습니다' 안내만 함", st['empty'] == ([('', '', '')], 0, ['showinfo']), str(st['empty']))
def s4(win):                                                   # 초안은 없고 방금 직접 입력한 줄만 있는 경우
    cbs, ens = find(win, 'Combobox'), find(win, 'Entry')
    cbs[0].set('1799'); ens[0].set('10-07'); ens[1].set('15')
    cbs_n = len(cbs); YES[:] = [True]; btn(win, '행 추가').command(); btn(win, '행 추가').command()
    st['rows3'] = len(find(win, 'Combobox'))
    btn(win, ui_pin._CLEAR_ALL_TEXT).command()
    st['typed'] = (rows_of(win), asks()[-1][2])
    btn(win, '프로그램 종료').command()
open_pin(s4)
check("직접 입력한 줄(빈 줄 포함 여러 줄)도 모두 지워지고 빈 줄 하나만 남음, 질문엔 입력된 1줄만 셈", st['rows3'] == 3 and st['typed'][0] == [('', '', '')] and '1줄' in st['typed'][1], str(st['typed']))
def s5(win):                                                   # 지운 뒤 다시 입력해서 [실행]이 되는지(지우기가 창을 망가뜨리지 않음)
    YES[:] = [True]; btn(win, ui_pin._CLEAR_ALL_TEXT).command()
    cbs, ens = find(win, 'Combobox'), find(win, 'Entry')
    cbs[0].set('4474'); ens[0].set('10-08'); ens[1].set('12')
    YES[:] = [True, True]; btn(win, '실행').command()
ui_pin._PIN_DRAFT[:] = [('1799', '10-05', '30')]
ret, out = open_pin(s5)
check("지운 뒤 새로 입력해 [실행]하면 새 값만 고정값으로 반환됨(지운 값은 섞이지 않음)", ret == {'4474': {'2026-10-08': 12}}, str(ret))

# ================= 2) 구간 조회 창 =================
mileage2 = {'1799': {'records': [{'date': '2026-09-01', 'odo': 1000.0}, {'date': '2026-09-15', 'odo': 1100.0}, {'date': '2026-10-01', 'odo': 1200.0}]}}
ui_pin.period_log_dates = lambda car, s, e: {'2026-09-02': 'x', '2026-09-03': 'y'} if s == '2026-09-01' else {'2026-09-20': 'z', '2026-09-21': 'w'}
ui_pin.read_day_info = lambda p: (45, [])
def open_period(script, existing):
    SCRIPTS[:] = [script]; MSG.clear()
    with contextlib.redirect_stdout(io.StringIO()):
        return ui_pin._ask_period_pins(tk, ttk, messagebox, Parent(), mileage2, {'1799': '2026'}, existing)
def table_vals(dlg): return [e.get() for e in find(dlg, 'Entry') if e.tv is not None]
def lookup(dlg, date):
    find(dlg, 'Combobox')[0].set('1799'); find(dlg, 'Entry')[0].set(date); find(dlg, 'Button', '조회')[0].command()
existing = {('1799', '2026-09-02'): '40', ('1799', '2026-09-20'): '25'}
def p1(dlg):
    bar = find(dlg, 'Button', '입력한 값 적용')[0].master
    st['pbtn'] = ([b.text for b in bar.children], [b.pack_kw.get('side') for b in bar.children])
    lookup(dlg, '2026-09-05'); st['pre1'] = table_vals(dlg)
    find(dlg, 'Entry', None)
    ens = [e for e in find(dlg, 'Entry') if e.tv is not None]; ens[1].set('7')
    lookup(dlg, '2026-09-18')                                   # 두 번째 구간을 조회(첫 구간은 화면에서 사라짐)
    st['pre2'] = table_vals(dlg)
    YES[:] = [False]; find(dlg, ui_pin._CLEAR_ALL_TEXT and 'Button', ui_pin._CLEAR_ALL_TEXT)[0].command()
    st['no'] = (table_vals(dlg), dict(existing))
    YES[:] = [True]; find(dlg, 'Button', ui_pin._CLEAR_ALL_TEXT)[0].command()
    st['cleared2'] = table_vals(dlg); st['existing'] = dict(existing); st['ask'] = asks()[-1][2]
    find(dlg, 'Combobox')[1].set('1799  2026-09-01 ~ 2026-09-15'); find(dlg, 'Combobox')[1].binds.get('<<ComboboxSelected>>', lambda e: None)(None)
    st['sum'] = [l for l in find(dlg, 'Label') if l.tv is not None]
    find(dlg, 'Button', '입력한 값 적용')[0].command()
    st['warn'] = [m for m in MSG if m[0] == 'showwarning'][-1][2]
    find(dlg, 'Button', '취소')[0].command()
ret = open_period(p1, existing)
check("구간 조회 창 아래 단추: [입력한 값 적용] [입력값 전체 지우기] ... [취소(오른쪽 끝)]", st['pbtn'] == (['입력한 값 적용', '입력값 전체 지우기', '취소'], ['left', 'left', 'right']), str(st['pbtn']))
check("미리 채워 둔 값(40)이 표에 그대로 나타남(문제 상황 재현)", st['pre1'] == ['40', ''] and st['pre2'] == ['25', ''], str((st['pre1'], st['pre2'])))
check("확인에서 아니오 -> 값도 미리 채운 값도 그대로", st['no'] == (['25', ''], dict({('1799', '2026-09-02'): '40', ('1799', '2026-09-20'): '25'})), str(st['no']))
check("확인(예) -> 지금 보이는 구간뿐 아니라 이미 조회했던 구간(보이지 않는 구간)의 값까지 모두 지워짐, 질문에 지울 건수(3건: 40·7·25)", st['cleared2'] == ['', ''] and '3건' in st['ask'], str((st['cleared2'], st['ask'])))
check("미리 채워 두었던 값(existing)도 비워짐(새로 조회하는 구간에 다시 채워지지 않음)", st['existing'] == {}, str(st['existing']))
check("지운 뒤 [입력한 값 적용]을 누르면 '값을 적은 날이 없습니다' 안내(적용할 값이 남아 있지 않음)", "'고정할 값' 칸에 값을 적은 날이 없습니다" in st['warn'], st['warn'])
def p2(dlg):
    lookup(dlg, '2026-09-05')
    find(dlg, 'Button', ui_pin._CLEAR_ALL_TEXT)[0].command()      # existing 에 값이 있으므로 질문이 나옴 -> 예
    st['again'] = table_vals(dlg)
    lookup(dlg, '2026-09-18'); st['fresh'] = table_vals(dlg)
    find(dlg, 'Button', '취소')[0].command()
ex2 = {('1799', '2026-09-20'): '25'}
YES[:] = [True]; open_period(p2, ex2)
check("지운 뒤 새로 조회한 구간(예전에 값이 있던 날짜 포함)은 빈 칸으로 나옴", st['again'] == ['', ''] and st['fresh'] == ['', ''], str((st['again'], st['fresh'])))
def p3(dlg):
    find(dlg, 'Button', ui_pin._CLEAR_ALL_TEXT)[0].command()
    st['none'] = [m[0] for m in MSG]; find(dlg, 'Button', '취소')[0].command()
open_period(p3, {})
check("지울 값이 전혀 없으면 확인 질문 없이 안내만 함", st['none'] == ['showinfo'], str(st['none']))
def p4(dlg):
    lookup(dlg, '2026-09-05'); ens = [e for e in find(dlg, 'Entry') if e.tv is not None]; ens[0].set('30'); ens[1].set('20')
    YES[:] = [True]; find(dlg, 'Button', ui_pin._CLEAR_ALL_TEXT)[0].command()
    ens[0].set('60'); ens[1].set('40')                                # 지운 뒤 새로 입력 (구간의 모든 날을 고정하면 합계가 총거리 100km 와 같아야 함)
    find(dlg, 'Button', '입력한 값 적용')[0].command()
ret = open_period(p4, {})
check("지운 뒤 새로 입력해 [입력한 값 적용]하면 새 값만 반환됨(합계 = 총거리 100km)", ret == [('1799', '2026-09-02', 60), ('1799', '2026-09-03', 40)], str(ret))
check("설명 글(사용 설명)에 [입력값 전체 지우기] 안내가 있고 단추 이름과 같음", any('[입력값 전체 지우기]' in ln for _h, ls in ui_pin._HELP_SECTIONS for ln in ls) and ui_pin._CLEAR_ALL_TEXT == '입력값 전체 지우기')

# ================= 3) update_old_tests.py =================
d = tempfile.mkdtemp()
src = os.path.join(HERE, 'update_old_tests.py')
if os.path.exists(src):
    shutil.copy(src, d)
    sample = {'test_help_button.py': "check('x', st['bar'] == 1)\n"}
    for n, t in sample.items(): open(os.path.join(d, n), 'w', encoding='utf-8').write(t)
    r = subprocess.run([sys.executable, os.path.join(d, 'update_old_tests.py')], capture_output=True, text=True, cwd=d)
    check("update_old_tests.py 가 새 규칙 파일과 함께 오류 없이 돌아감(해당 없으면 '변경 없음')", r.returncode == 0, r.stdout[-150:])
shutil.rmtree(d, ignore_errors=True)
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
