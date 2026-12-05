# -*- coding: utf-8 -*-
"""test_range_history_fix.py - [기간 조회 이력 관리]에서 [선택 조회]를 하면 차량번호만 채워지고 조회가 안 되던 문제의 재발 방지 시험.
원인: 날짜 칸(tk.Entry)에 set() 을 호출했는데 tk.Entry 에는 set() 이 없어 오류가 났다 (콤보 상자·StringVar 에만 있음).
이 시험의 가짜 Entry 는 진짜처럼 set() 이 없다 (ui_pin.py 가 부르면 오류). 시험 파일이 직접 채울 때만 편의상 허용.
- 선택 조회 -> 차량번호·시작·마지막 날짜가 모두 채워지고 곧바로 기간 조회가 실행되는지
- ui_pin.py 소스 어디에서도 날짜 칸 Entry 에 set() 을 부르지 않는지 (소스 점검)
- (감시용) 예전 방식(Entry.set)을 흉내 내면 이 시험이 실패하는지
실제 엑셀·화면·설정 파일은 건드리지 않는다.
사용:  python test_range_history_fix.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import ast, contextlib, io, os, shutil, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import settings, storage
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

tmp = tempfile.mkdtemp()
saved_log = settings.FILES['log_file']
settings.FILES['log_file'] = os.path.join(tmp, 'data', 'log.json'); os.makedirs(os.path.dirname(settings.FILES['log_file']))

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
    def shown(self): return self.tv.get() if self.tv is not None else self.text
class RealEntry(W):
    """진짜 tk.Entry 처럼 set() 이 없다. (이 시험 파일이 직접 부르는 경우만 허용 - ui_pin.py 가 부르면 AttributeError)"""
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
SCRIPTS = []
def walk(w):
    for c in w.children:
        yield c
        yield from walk(c)
def find(root, cls, text=None):
    return [x for x in walk(root) if type(x).__name__ == cls and (text is None or x.text == text)]
def button(dlg, text): return find(dlg, 'Button', text)[0]
def inner_of(dlg): return [f for f in find(dlg, 'Frame') if f.master is not None and type(f.master).__name__ == 'Canvas'][0]
def subs(dlg): return [x.text[:26] for x in inner_of(dlg).children if type(x).__name__ == 'Label' and x.grid_kw.get('columnspan') and x.text.startswith('구간')]
def fields(dlg):
    ents = find(dlg, 'Entry')
    return find(dlg, 'Combobox')[0].get(), ents[1].get(), ents[2].get()

sys.modules['engine'] = types.ModuleType('engine')
import ui_pin
ui_pin._center_on_parent = lambda *a, **k: None
ui_pin.read_day_info = lambda p: (None, [])
ui_pin.period_log_dates = lambda car, s, e: {f'2026-10-{d:02d}': 'x' for d in range(int(s[-2:]), int(s[-2:]) + 3)} if s[:7] == '2026-10' else {}
R = [{'date': d, 'odo': 1000.0 + 100 * i} for i, d in enumerate(['2026-10-01', '2026-10-08', '2026-10-15', '2026-10-22'])]
mileage = {'1799': {'records': R}, '4474': {'records': R}}
YEAR = {'1799': '2026', '4474': '2026'}
class Parent(tk.Toplevel):
    def wait_window(self, dlg):
        if SCRIPTS: SCRIPTS.pop(0)(dlg)
def run(script):
    SCRIPTS[:] = [script]; MSG.clear()
    with contextlib.redirect_stdout(io.StringIO()):
        return ui_pin._ask_period_pins(tk, ttk, messagebox, Parent(), mileage, YEAR, {})

storage.remember_range_query('1799', '2026-10-05', '2026-10-16', when='2026-11-09 09:00')
storage.remember_range_query('4474', '2026-10-01', '2026-10-14', when='2026-11-09 11:00')
st = {}
def s_pick(dlg):
    def manage(m):
        boxes = find(m, 'Checkbutton')
        next(b for b in boxes if '1799' in b.text).kw['variable'].set(True)
        find(m, 'Button', '선택 조회')[0].command()
    SCRIPTS.insert(0, manage)
    button(dlg, '기간 조회 이력 관리').command()
    st['fields'] = fields(dlg); st['subs'] = subs(dlg); st['msg'] = list(MSG)
    st['combo'] = find(dlg, 'Combobox')[1].get()
    button(dlg, '취소').command()
run(s_pick)
check('[선택 조회] 후 차량번호뿐 아니라 시작·마지막 날짜도 채워짐', st['fields'] == ('1799', '2026-10-05', '2026-10-16'), str(st['fields']))
check('[선택 조회] 후 오류 없이 바로 기간 조회가 실행되어 표가 나옴(구간 3개)', not st['msg'] and st['subs'] == ['구간 2026-10-01 ~ 2026-10-08', '구간 2026-10-08 ~ 2026-10-15', '구간 2026-10-15 ~ 2026-10-22'] and st['combo'].startswith('기간 1799'), str((st['msg'], st['subs'])))
def s_pick2(dlg):
    def manage(m):
        next(b for b in find(m, 'Checkbutton') if '4474' in b.text).kw['variable'].set(True)
        find(m, 'Button', '선택 조회')[0].command()
    SCRIPTS.insert(0, manage)
    button(dlg, '기간 조회 이력 관리').command()
    st['f2'] = fields(dlg); st['s2'] = subs(dlg); button(dlg, '취소').command()
run(s_pick2)
check('다른 이력(4474)을 골라도 같은 방식으로 채워지고 조회됨', st['f2'] == ('4474', '2026-10-01', '2026-10-14') and st['s2'] == ['구간 2026-10-01 ~ 2026-10-08', '구간 2026-10-08 ~ 2026-10-15'], str((st['f2'], st['s2'])))
def s_prev(dlg):
    ents = find(dlg, 'Entry'); ents[1].set('99-99'); ents[2].set('88-88')              # 이전에 적어 둔 값이 있어도 이력 값으로 바뀜
    def manage(m):
        next(b for b in find(m, 'Checkbutton') if '1799' in b.text).kw['variable'].set(True)
        find(m, 'Button', '선택 조회')[0].command()
    SCRIPTS.insert(0, manage)
    button(dlg, '기간 조회 이력 관리').command()
    st['f3'] = fields(dlg); button(dlg, '취소').command()
run(s_prev)
check('날짜 칸에 이전 값이 있어도 이력의 값으로 덮어씀', st['f3'] == ('1799', '2026-10-05', '2026-10-16'), str(st['f3']))
def s_none(dlg):
    def manage(m): find(m, 'Button', '선택 조회')[0].command(); find(m, 'Button', '닫기')[0].command()
    SCRIPTS.insert(0, manage); button(dlg, '기간 조회 이력 관리').command()
    st['f4'] = fields(dlg); button(dlg, '취소').command()
run(s_none)
check('아무것도 고르지 않으면 입력칸은 그대로(비어 있음)', st['f4'] == ('', '', ''), str(st['f4']))

# put_text: tk.Entry 처럼 delete/insert 만 쓴다
class OnlyDI:
    def __init__(self): self.v = 'old'; self.calls = []
    def delete(self, a, b=None): self.calls.append(('delete', a, b)); self.v = ''
    def insert(self, i, t): self.calls.append(('insert', i, t)); self.v = t
e = OnlyDI(); ui_pin.put_text(e, '2026-10-05')
check('put_text 는 delete(0,end) -> insert(0,글자) 만 사용(set 없이 동작)', e.v == '2026-10-05' and e.calls == [('delete', 0, 'end'), ('insert', 0, '2026-10-05')], str(e.calls))

# 소스 점검: ui_pin.py 에서 Entry 변수에 .set( 을 부르는 곳이 없어야 함
src = open(os.path.join(HERE, 'ui_pin.py'), encoding='utf-8').read()
tree = ast.parse(src)
entry_vars = set()
for n in ast.walk(tree):
    if isinstance(n, ast.Assign) and isinstance(n.value, ast.Call) and isinstance(n.value.func, ast.Attribute) and n.value.func.attr == 'Entry':
        entry_vars |= {t.id for t in n.targets if isinstance(t, ast.Name)}
bad = [(n.func.value.id, n.lineno) for n in ast.walk(tree) if isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute) and n.func.attr == 'set'
       and isinstance(n.func.value, ast.Name) and n.func.value.id in entry_vars]
check('ui_pin.py 에서 tk.Entry 로 만든 변수에 set() 을 부르는 곳이 없음', {'e_date', 'e_from', 'e_to'} <= entry_vars and not bad, str((sorted(entry_vars), bad)))

# 감시용: 예전 방식(Entry.set)을 흉내 내면 실패해야 한다
orig = ui_pin.put_text
exec("def put_text(entry, text):\n    entry.set(text)\n", ui_pin.__dict__)            # ui_pin 안에서 Entry.set 을 부르는 예전 방식을 흉내
broke = {}
def s_old(dlg):
    def manage(m):
        next(b for b in find(m, 'Checkbutton') if '1799' in b.text).kw['variable'].set(True)
        find(m, 'Button', '선택 조회')[0].command()
    SCRIPTS.insert(0, manage)
    try:
        button(dlg, '기간 조회 이력 관리').command(); broke['err'] = None
    except AttributeError as ex:
        broke['err'] = str(ex)
    broke['fields'] = fields(dlg); button(dlg, '취소').command()
run(s_old)
ui_pin.put_text = orig
check('감시: 예전 방식(Entry.set)이면 오류가 나고 차량번호만 채워짐을 이 시험이 잡아냄', broke.get('err') and 'no attribute' in broke['err'] and broke['fields'][0] == '1799' and broke['fields'][1] == '', str(broke))

settings.FILES['log_file'] = saved_log
shutil.rmtree(tmp, ignore_errors=True)
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
