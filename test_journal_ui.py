# -*- coding: utf-8 -*-
"""test_journal_ui.py - [일지작성] 창 시험 (가짜 창, 가짜 일지 파일 만들기 함수 사용. 실제 엑셀·파일은 건드리지 않음)
사용:  python test_journal_ui.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, io, os, sys, types
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

SCRIPTS = []
MOVES = []                                                         # 줄 목록(캔버스)을 맨 위로 올린 기록 (yview_moveto 호출)
class W:
    def __init__(self, *a, **k):
        self.kw = dict(k); self.children = []; self.text = k.get('text', ''); self.command = k.get('command')
        self._val = ''; self.tv = k.get('textvariable'); self.binds = {}; self.destroyed = False; self.tags = {}
        self.master = a[0] if a and isinstance(a[0], W) else None
        if self.master is not None: self.master.children.append(self)
    def __getattr__(self, n):
        if n.startswith('__'): raise AttributeError(n)
        return lambda *a, **k: None
    def grid(self, **k): pass
    def pack(self, **k): pass
    def bind(self, ev, cb, add=None): self.binds[ev] = cb
    def config(self, **k):
        self.kw.update(k)
        if 'command' in k: self.command = k['command']
        if 'text' in k: self.text = k['text']
    configure = config
    def tag_configure(self, name, **k): self.tags[name] = k
    def get(self, *a): return self.tv.get() if self.tv is not None else self._val
    def set(self, v):
        if self.tv is not None: self.tv.set(v)
        else: self._val = v
    def insert(self, i, v, tag=None): self.set(v)
    def delete(self, a, b=None): self.set('')
    def destroy(self):
        if self.master is not None and self in self.master.children: self.master.children.remove(self)
        for c in list(self.children): c.destroy()
        self.destroyed = True
    def wait_window(self, w):
        if SCRIPTS: SCRIPTS.pop(0)(w)
class SV:
    def __init__(self, *a, value='', **k): self.v = value
    def get(self): return self.v
    def set(self, v): self.v = v
def mk(name): return type(name, (W,), {})
class FCanvas(W):
    def yview_moveto(self, f): MOVES.append(f)
tk = types.SimpleNamespace(Toplevel=mk('Toplevel'), Label=mk('Label'), Entry=mk('Entry'), Text=mk('Text'), Button=mk('Button'), Frame=mk('Frame'), Canvas=FCanvas, Scrollbar=mk('Scrollbar'), StringVar=SV, TclError=RuntimeError)
ttk = types.SimpleNamespace(Combobox=mk('Combobox'))
MSG, YES = [], []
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
    return [x for x in walk(root) if type(x).__name__ == cls and (text is None or x.text == text) and not x.destroyed]
class Parent(tk.Toplevel):
    def wait_window(self, d):
        if SCRIPTS: SCRIPTS.pop(0)(d)

import settings, fillup_io, journal_io, ui_journal
for fn in ('_center_on_parent', '_hide_until_ready', '_schedule_fade_in'):
    setattr(ui_journal, fn, lambda *a, **k: None)
cap = io.StringIO()
D = date
Y = date.today().year                                               # 'MM-DD' 로 쓴 날짜에 붙는 올해

SRC = {'filename': '10월30일.xlsx', 'date': '2026-10-30', 'path': 'C:/일지/2026년-4474/10월30일.xlsx'}
def srcs(source=SRC, same=()): return lambda car, d: {'folder': 'C:/일지/2026년-4474', 'source': source, 'same': list(same), 'count': 3}
CALLS = {'find': [], 'header': [], 'create': [], 'prepare': 0, 'holders': [], 'seen': None, 'same_read': 0}
STATE = {'sources': srcs(), 'rider': '손창오\n外2명', 'carcell': '86너\n4474', 'create_err': None, 'same_rows': [], 'same_times': []}
def fake_find(car, d):
    CALLS['find'].append((car, d)); return STATE['sources'](car, d)
def fake_header(path): CALLS['header'].append(path); return {'car': STATE['carcell'], 'rider': STATE['rider']}
def fake_same(items): CALLS['same_read'] += 1; return list(STATE['same_rows'])
def fake_same_times(items): return list(STATE['same_times'])
def fake_create(plan, holder=None):
    CALLS['create'].append((plan, holder is not None)); CALLS['seen'] = snap()
    if STATE['create_err']: raise fillup_io.FillupError(STATE['create_err'])
    if holder is not None: holder.alive = True
    return [f['target_path'] for f in plan['files']], []
journal_io.find_sources, journal_io.read_header, journal_io.read_same_rows, journal_io.read_same_row_times, journal_io.create_journal = fake_find, fake_header, fake_same, fake_same_times, fake_create
ui_journal.parse_mileage_data = lambda p: {'4474': {}, '1799': {}}
def fake_prepare(parent): CALLS['prepare'] += 1; return True
ui_journal._prepare_excel = fake_prepare
class FakeHolder:
    def __init__(self): self.alive = False; self.closed = 0; CALLS['holders'].append(self)
    def close(self): self.closed += 1; self.alive = False
fillup_io.ExcelHolder = FakeHolder
DLG = {}
def snap():
    dlg = DLG['dlg']
    return labels(dlg)[3], [b.kw.get('state') for b in find(dlg, 'Button')]
def open_dlg(script):
    def wrapped(dlg):
        DLG['dlg'] = dlg; script(dlg)
    SCRIPTS[:] = [wrapped]; MSG.clear(); YES.clear(); MOVES.clear()
    for k in ('find', 'header', 'create', 'holders'): CALLS[k].clear()
    CALLS['prepare'] = 0; CALLS['same_read'] = 0
    with contextlib.redirect_stdout(cap):
        ui_journal.ask_journal(Parent())
def texts(dlg): return find(dlg, 'Text')            # [차량번호, 승차자, (용무, 목적지) x 12]
def entries(dlg): return find(dlg, 'Entry')         # [날짜, (출발, 도착) x 12]
def dep_cells(dlg): return entries(dlg)[1::2]
def arr_cells(dlg): return entries(dlg)[2::2]
def shown(cells): return {i: e.get() for i, e in enumerate(cells) if e.get()}
def combo(dlg): return find(dlg, 'Combobox')[0]
def labels(dlg): return [l.tv.get() for l in find(dlg, 'Label') if l.tv is not None]      # [기준 일지 안내, 장 번호, 저장 미리보기, 진행 문구]
def btn(dlg, text): return find(dlg, 'Button', text)[0]
def pick_car(dlg, car='4474'):
    cb = combo(dlg); cb.set(car); cb.binds['<<ComboboxSelected>>'](None)
def set_date(dlg, v):
    e = entries(dlg)[0]; e.delete(0, 'end'); e.insert(0, v); e.binds['<Return>'](None)
def type_in(t, s):
    t.delete('1.0', 'end'); t.insert('1.0', s); t.binds['<KeyRelease>'](None)
def set_row(dlg, i, p, t):
    type_in(texts(dlg)[2 + 2 * i], p); type_in(texts(dlg)[3 + 2 * i], t)
def set_time(dlg, which, row, v):
    e = (dep_cells(dlg) if which == 'dep' else arr_cells(dlg))[row]; e.delete(0, 'end'); e.insert(0, v); e.binds['<KeyRelease>'](None)
def row_vals(dlg): return [(texts(dlg)[2 + 2 * i].get(), texts(dlg)[3 + 2 * i].get()) for i in range(12)]
st = {}

def d1(dlg):
    ts = texts(dlg)
    st['n_text'] = len(ts); st['n_entry'] = len(entries(dlg)); st['heights'] = [t.kw.get('height') for t in ts[:4]]
    st['just'] = [t.tags['all']['justify'] for t in ts[:4]]
    st['dep'] = shown(dep_cells(dlg)); st['arr'] = shown(arr_cells(dlg))
    st['locked'] = [e for e in entries(dlg) if e.kw.get('state') == 'disabled']
    st['btns'] = [b.text for b in find(dlg, 'Button')]; st['cars'] = list(combo(dlg).kw.get('values'))
    st['init_find'] = len(CALLS['find']); st['rows_empty'] = all(t.get() == '' for t in ts[2:]); st['page'] = labels(dlg)[1]
    st['hdr'] = [l.text for l in find(dlg, 'Label') if '한글' in l.text]; st['colhdr'] = [l.text for l in find(dlg, 'Label') if l.text in ('출발', '도착')]
    st['date0'] = entries(dlg)[0].get()
    btn(dlg, '닫기').command()
open_dlg(d1)
check("일지작성 창: 여러 줄 입력칸 26개(차량번호·승차자 + 12줄 x 용무·목적지), 한 줄 입력칸 25개(날짜 + 12줄 x 출발·도착), 높이(줄 수) 차량번호 4·승차자 3·용무 3·목적지 3, 용무·목적지는 빈 칸",
      st['n_text'] == 26 and st['n_entry'] == 25 and st['heights'] == [4, 3, 3, 3] and st['rows_empty'], str(st))
check("모든 줄의 출발·도착 칸을 수정할 수 있음(막힌 칸 없음): 처음에는 출발 06:00 이 1번 줄에, 도착 18:00 이 (목적지가 아직 없으니) 1번 줄에 보임", st['locked'] == [] and st['dep'] == {0: '06:00'} and st['arr'] == {0: '18:00'} and st['colhdr'] == ['출발', '도착'], str((st['dep'], st['arr'], len(st['locked']))))
check("입력 칸의 글자 위치가 엑셀 칸 맞춤과 같음, 표 머리에 칸 제한 표시, 장 표시, 단추([시간 기본값] 포함), 날짜 칸 기본값은 오늘('YYYY-MM-DD')", st['just'] == ['center', 'center', 'center', 'left'] and any('한글 5자 x 3줄' in h for h in st['hdr']) and any('한글 17자 x 3줄' in h for h in st['hdr'])
      and st['cars'] == ['1799', '4474'] and st['page'] == '1 / 1 장' and st['btns'] == ['달력', '불러오기', '◀ 이전 장', '다음 장 ▶', '시간 기본값', '저장', '용무·목적지 지우기', '닫기'] and st['init_find'] == 0 and st['date0'] == date.today().strftime('%Y-%m-%d'))
check("창을 닫으면 엑셀 재사용 장치(ExcelHolder)를 정리(close)함", len(CALLS['holders']) == 1 and CALLS['holders'][0].closed == 1)

# ----- 날짜는 '2026-01-03' 으로 -----
def d_date(dlg):
    pick_car(dlg)
    set_date(dlg, '1-3'); st['dt1'] = entries(dlg)[0].get()
    set_date(dlg, '01-03'); st['dt2'] = entries(dlg)[0].get()
    set_date(dlg, f'{Y}-1-3'); st['dt3'] = entries(dlg)[0].get()
    set_date(dlg, '10-5'); st['dt4'] = entries(dlg)[0].get()
    e = entries(dlg)[0]; e.delete(0, 'end'); e.insert(0, '1-3'); e.binds['<FocusOut>'](None); st['dt5'] = e.get()                  # 다른 칸으로 옮길 때도
    e.delete(0, 'end'); e.insert(0, 'abc'); e.binds['<FocusOut>'](None); st['dt6'] = e.get()                                       # 형식이 틀리면 그대로
    set_date(dlg, '1-3'); st['lab'] = labels(dlg)[2]
    set_row(dlg, 0, 'a', 'b'); e = entries(dlg)[0]; e.delete(0, 'end'); e.insert(0, '1-3')                                          # 쓰고 Enter 도 안 누른 채 바로 저장
    YES[:] = [True]; btn(dlg, '저장').command(); st['save_date'] = (entries(dlg)[0].get(), CALLS['create'][0][0]['date'], CALLS['create'][0][0]['date_text'], CALLS['create'][0][0]['filename'])
    btn(dlg, '닫기').command()
open_dlg(d_date)
check("날짜를 '1-3' 이라고 쓰면 Enter 를 누를 때 '2026-01-03' 형식(연도 4자리·월 일 두 자리)으로 고쳐 씀: '1-3', '01-03', '2026-1-3' 모두 → '%s-01-03', '10-5' → '%s-10-05'" % (Y, Y), st['dt1'] == f'{Y}-01-03' and st['dt2'] == f'{Y}-01-03' and st['dt3'] == f'{Y}-01-03' and st['dt4'] == f'{Y}-10-05', str((st['dt1'], st['dt2'], st['dt3'], st['dt4'])))
check("다른 칸으로 옮길 때도 고쳐 씀('1-3' → '%s-01-03'), 형식이 틀리면 그대로 둠('abc')" % Y, st['dt5'] == f'{Y}-01-03' and st['dt6'] == 'abc', str((st['dt5'], st['dt6'])))
check("저장할 때도 '1-3' 으로 둔 채 눌러도 날짜 칸이 '%s-01-03' 으로 바뀌고 그 날짜로 저장: A7 '%d년 1월 3일', 파일 이름 '1월3일.xlsx'" % (Y, Y), st['save_date'][0] == f'{Y}-01-03' and st['save_date'][1] == D(Y, 1, 3) and st['save_date'][2] == f'{Y}년 1월 3일' and st['save_date'][3] == '1월3일.xlsx', str(st['save_date']))
check("저장 미리보기에도 날짜가 '1월3일.xlsx' / A7 '%d년 1월 3일'" % Y, '1월3일.xlsx' in st['lab'] and f'{Y}년 1월 3일' in st['lab'], st['lab'])

# ----- 장을 옮길 때는 맨 윗줄부터 보이게 -----
def d_scroll(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg)
    for i in range(12): set_row(dlg, i, f'용무{i + 1}', f'목적지{i + 1}')
    n0 = len(MOVES); set_row(dlg, 11, '용무12', '목적지12 수정'); st['typing'] = len(MOVES) - n0
    n0 = len(MOVES); btn(dlg, '다음 장 ▶').command(); st['next'] = (len(MOVES) - n0, MOVES[-1])
    set_row(dlg, 0, '용무13', '목적지13'); n0 = len(MOVES); btn(dlg, '◀ 이전 장').command(); st['prev'] = (len(MOVES) - n0, MOVES[-1])
    n0 = len(MOVES); btn(dlg, '다음 장 ▶').command(); st['next2'] = (len(MOVES) - n0, MOVES[-1])
    n0 = len(MOVES); btn(dlg, '용무·목적지 지우기').command(); st['clear'] = (len(MOVES) - n0, MOVES[-1])
    n0 = len(MOVES); btn(dlg, '◀ 이전 장').command(); st['prev_first'] = len(MOVES) - n0
    btn(dlg, '닫기').command()
open_dlg(d_scroll)
check("[다음 장 ▶]·[◀ 이전 장]·[용무·목적지 지우기]로 장을 옮기면 줄 목록이 맨 위(처음 위치 0)로 올라가 1번 줄(가장 윗줄)부터 보임 / 글자를 칠 때는 스크롤을 건드리지 않음, 첫 장에서 [◀ 이전 장]은 아무 일도 없음", st['next'] == (1, 0) and st['prev'] == (1, 0) and st['next2'] == (1, 0) and st['clear'] == (1, 0) and st['typing'] == 0 and st['prev_first'] == 0, str(st))

# ----- 불러오기: 엑셀 칸의 줄바꿈 자리 그대로 -----
STATE['carcell'] = '86너\n\n4474'; STATE['rider'] = '\n손창오 \n外2명'
def d_hdr(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg); st['hc'] = (texts(dlg)[0].get(), texts(dlg)[1].get(), labels(dlg)[0]); btn(dlg, '닫기').command()
open_dlg(d_hdr)
STATE['carcell'] = '86너\n4474'; STATE['rider'] = '손창오\n外2명'
check("차량번호·승차자 불러오기: 엑셀 칸의 줄바꿈 자리를 그대로(중간 빈 줄, 맨 앞 빈 줄과 줄 끝 공백) 표시, 폭 안에 들어서 나눈다는 안내 없음", st['hc'][0] == '86너\n\n4474' and st['hc'][1] == '\n손창오 \n外2명' and '자동으로 줄이 바뀌어' not in st['hc'][2], str(st['hc'][:2]))
STATE['rider'] = '손창오 外2명'
def d2b(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg); st['over'] = (texts(dlg)[1].get(), labels(dlg)[0]); btn(dlg, '닫기').command()
open_dlg(d2b)
STATE['rider'] = '손창오\n外2명'
check("엑셀에서 자동 줄 바꿈으로 여러 줄처럼 보이던 승차자('손창오 外2명')는 칸 폭에 맞춰 '손창오' / '外2명' 로 나눠 보이고 안내", st['over'][0] == '손창오\n外2명' and '자동으로 줄이 바뀌어 보이던 모양대로' in st['over'][1], str(st['over']))

# ----- 같은 날짜 일지 불러오기: 줄바꿈 자리 그대로 + 긴 줄만 칸 폭에 맞춰 나눔 -----
SAME = [{'filename': '11월2일.xlsx', 'path': 'C:/일지/2026년-4474/11월2일.xlsx'}]
EXACT = [('\n가나', '  제기동\n\n122-521 '), ('도로\n동공 ', '휘경동'), ('맨홀추락방지이탈복구', '가' * 34), ('가나\n맨홀추락방지이탈', '제기동 122-521 악취차단기 설치 현장 확인 후 조치')] + [('', '')] * 8
STATE['same_rows'] = list(EXACT); STATE['same_times'] = [('05:30', '')] + [('', '')] * 3 + [('', '19:10')] + [('', '')] * 7; STATE['sources'] = srcs(same=SAME)
def d_exact(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg)
    st['rows'] = row_vals(dlg)[:4]; st['note'] = labels(dlg)[0]
    YES[:] = [True]; btn(dlg, '저장').command(); st['plan'] = CALLS['create'][0][0]; btn(dlg, '닫기').command()
open_dlg(d_exact)
check("같은 날짜 일지의 줄바꿈 자리를 그대로 표시: 맨 앞 빈 줄·줄 끝 공백·중간 빈 줄이 한 글자도 바뀌지 않음", st['rows'][0] == ('\n가나', '  제기동\n\n122-521 ') and st['rows'][1] == ('도로\n동공 ', '휘경동'), str(st['rows'][:2]))
check("엑셀에서 자동 줄 바꿈으로 보이던 긴 줄만 칸 폭에 맞춰 나눔(용무 '맨홀추락방지이탈복구' -> '맨홀추락방' / '지이탈복구', 목적지 한글 34자 -> 17자 / 17자, 낱말은 공백 자리에서)", st['rows'][2] == ('맨홀추락방\n지이탈복구', '가' * 17 + '\n' + '가' * 17) and st['rows'][3][0] == '가나\n맨홀추락방\n지이탈'
      and st['rows'][3][1].replace('\n', ' ') == '제기동 122-521 악취차단기 설치 현장 확인 후 조치' and all(journal_io.text_width(x) <= 17 for x in st['rows'][3][1].split('\n')) and '자동으로 줄이 바뀌어 보이던 모양대로' in st['note'], str(st['rows'][2:]))
check("불러온 글자를 그대로 저장 계획에 담음(보이는 대로 저장)", st['plan']['rows'][0] == ('\n가나', '  제기동\n\n122-521 ') and st['plan']['rows'][1] == ('도로\n동공 ', '휘경동'))
STATE['same_rows'] = []; STATE['same_times'] = []; STATE['sources'] = srcs()

def d_auto(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg)
    set_row(dlg, 0, '악취\n차단기', '제기동 122-521'); st['a1'] = (shown(dep_cells(dlg)), shown(arr_cells(dlg)))
    for i in range(1, 5): set_row(dlg, i, f'용무{i}', f'목적지{i}')
    st['a5'] = (shown(dep_cells(dlg)), shown(arr_cells(dlg))); st['pv5'] = labels(dlg)[2]
    set_time(dlg, 'arr', 4, '17:45'); st['a5b'] = shown(arr_cells(dlg))
    set_row(dlg, 5, '용무6', '목적지6'); st['a6'] = shown(arr_cells(dlg))
    set_row(dlg, 5, '', ''); st['back5'] = shown(arr_cells(dlg))
    set_time(dlg, 'dep', 0, '7:30'); st['dep_edit'] = shown(dep_cells(dlg))
    YES[:] = [True]; btn(dlg, '저장').command(); st['plan'] = CALLS['create'][0][0]; btn(dlg, '닫기').command()
open_dlg(d_auto)
check("처음 배치(기본): 도착이 '마지막 목적지 줄'에 보임 - 1줄 쓰면 1번 줄 / 5줄 쓰면 5번 줄로 내려가고 1번 줄 칸은 빈 칸, 출발은 계속 1번 줄", st['a1'] == ({0: '06:00'}, {0: '18:00'}) and st['a5'] == ({0: '06:00'}, {4: '18:00'}), str((st['a1'], st['a5'])))
check("기본 자리의 도착(5번 줄)을 17:45 로 고치면 값만 바뀌고 계속 마지막 줄을 따라감(6줄로 늘리면 6번 줄, 6번 줄을 지우면 다시 5번 줄)", st['a5b'] == {4: '17:45'} and st['a6'] == {5: '17:45'} and st['back5'] == {4: '17:45'}, str((st['a5b'], st['a6'], st['back5'])))
check("저장 계획에 고친 시간이 그대로(칸에는 친 대로 '7:30', 저장할 때 07:30): 출발 07:30(H17), 도착 17:45(I21)", st['dep_edit'] == {0: '7:30'} and [(a, h) for a, h, _k in st['plan']['files'][0]['time_cells']] == [('H17', '07:30'), ('I21', '17:45')] and '도착 18:00 (I21)' in st['pv5'], st['pv5'])

def d_man(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg)
    for i in range(5): set_row(dlg, i, f'용무{i + 1}', f'목적지{i + 1}')
    set_time(dlg, 'arr', 2, '09:15'); st['m1'] = shown(arr_cells(dlg)); set_row(dlg, 5, '용무6', '목적지6'); st['m2'] = shown(arr_cells(dlg))
    set_time(dlg, 'arr', 4, ''); st['m3'] = shown(arr_cells(dlg))
    set_time(dlg, 'dep', 2, '08:30'); st['m4'] = shown(dep_cells(dlg)); set_time(dlg, 'dep', 7, '13:00'); set_time(dlg, 'arr', 7, '17:00')
    st['pv'] = labels(dlg)[2]; YES[:] = [True]; btn(dlg, '저장').command(); st['plan'] = CALLS['create'][0][0]
    btn(dlg, '시간 기본값').command(); st['reset'] = (shown(dep_cells(dlg)), shown(arr_cells(dlg)))
    btn(dlg, '닫기').command()
open_dlg(d_man)
check("다른 줄(3번 줄)에 도착 09:15 를 쓰면 쓴 대로 들어감: 기본 자리(5번 줄)의 18:00 도 남고, 목적지를 더 써도 도착이 따라 내려가지 않음 / 칸을 비우면 사라지고 출발도 다른 줄에 쓸 수 있음", st['m1'] == {2: '09:15', 4: '18:00'} and st['m2'] == {2: '09:15', 4: '18:00'} and st['m3'] == {2: '09:15'} and st['m4'] == {0: '06:00', 2: '08:30'}, str((st['m1'], st['m2'], st['m3'], st['m4'])))
check("저장 계획: 줄마다 쓴 시간이 그 줄의 칸으로(출발 H17·H19·H24, 도착 I19·I24) 들어가고 미리보기에도 보임 / [시간 기본값]은 처음 배치로 되돌림", [(a, h) for a, h, _k in st['plan']['files'][0]['time_cells']] == [('H17', '06:00'), ('H19', '08:30'), ('I19', '09:15'), ('H24', '13:00'), ('I24', '17:00')] and '도착 09:15 (I19)' in st['pv'] and st['reset'] == ({0: '06:00'}, {5: '18:00'}), str(st['plan']['files'][0]['time_cells']))
def d_tm2(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg); set_row(dlg, 0, 'a', 'b'); set_time(dlg, 'dep', 0, ''); set_time(dlg, 'arr', 0, ''); YES[:] = [True]; btn(dlg, '저장').command()
    st['blank'] = CALLS['create'][0][0]; st['still'] = (shown(dep_cells(dlg)), shown(arr_cells(dlg))); btn(dlg, '닫기').command()
open_dlg(d_tm2)
check("시간 칸을 비우면 그 시간은 쓰지 않음(시간 칸 없음), 칸은 계속 고칠 수 있음", st['blank']['files'][0]['time_cells'] == [] and st['blank']['dep'] == '' and st['blank']['arr'] == '' and st['still'] == ({}, {}))
def d_tm3(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg); set_row(dlg, 0, 'a', 'b'); set_time(dlg, 'dep', 3, '25:00'); btn(dlg, '저장').command()
    st['bad_t'] = (list(MSG), list(CALLS['create'])); btn(dlg, '닫기').command()
open_dlg(d_tm3)
check("시간 형식이 틀리면(4번 줄 출발 25:00) 어느 줄인지 알려 주는 오류만 하고 저장하지 않음", st['bad_t'][0][0][0] == 'showerror' and '4번 줄 출발 시간' in st['bad_t'][0][0][2] and '25:00' in st['bad_t'][0][0][2] and not st['bad_t'][1])

def d_lim(dlg):
    ts = texts(dlg); car, rider, pur, dest = ts[0], ts[1], ts[2], ts[3]
    type_in(pur, '가나다\n라마'); st['manual'] = pur.get()
    type_in(pur, '가나다라마'); st['five'] = pur.get(); type_in(pur, '가나다라마바'); st['six'] = (pur.get(), labels(dlg)[3])
    type_in(pur, '가\n나\n다'); st['three'] = pur.get(); type_in(pur, '가\n나\n다\n라'); st['four'] = (pur.get(), labels(dlg)[3])
    type_in(rider, '손창오\n外2명'); st['rider_ok'] = rider.get(); type_in(rider, '손창오 外2명'); st['rider_bad'] = rider.get()
    type_in(car, '86너 4474'); st['car_ok'] = car.get(); type_in(car, '가' * 9); st['car_bad'] = car.get(); type_in(car, '1\n2\n3\n4\n5'); st['car5'] = car.get()
    type_in(dest, '가' * 17 + '\n' + '나' * 17 + '\n' + '다' * 17); st['dest3'] = len(dest.get().split('\n')); type_in(dest, '1' * 34); st['dest34'] = dest.get(); type_in(dest, '1' * 35); st['dest35'] = dest.get()
    type_in(pur, '가\n나\n다'); st['ret3'] = pur.binds['<Return>'](None); type_in(pur, '가나다'); st['ret1'] = pur.binds['<Return>'](None)
    type_in(pur, '가나다라마바'); st['msg'] = labels(dlg)[3]; type_in(pur, '가나다'); st['msg_cleared'] = labels(dlg)[3]
    btn(dlg, '닫기').command()
open_dlg(d_lim)
check("원하는 곳에서 줄바꿈 / 용무 한 줄 한글 5자·3줄 제한(넘으면 취소+안내) / 승차자·차량번호·목적지 제한 / Enter 키 / 제한 안내는 제한 안의 글자를 입력하면 사라짐",
      st['manual'] == '가나다\n라마' and st['five'] == '가나다라마' and st['six'][0] == '가나다라마' and '5자' in st['six'][1] and st['three'] == '가\n나\n다' and st['four'][0] == '가\n나\n다' and '3줄' in st['four'][1]
      and st['rider_ok'] == '손창오\n外2명' and st['rider_bad'] == '손창오\n外2명' and st['car_ok'] == '86너 4474' and st['car_bad'] == '86너 4474' and st['car5'] == '86너 4474' and st['dest3'] == 3 and st['dest34'] == '1' * 34 and st['dest35'] == '1' * 34
      and st['ret3'] == 'break' and st['ret1'] is None and '입력되지 않았습니다' in st['msg'] and st['msg_cleared'] == '')

# ----- 같은 날짜 일지(여러 장) 이어 쓰기 -----
SAME2 = [{'filename': '11월2일.xlsx', 'path': 'C:/일지/2026년-4474/11월2일.xlsx'}, {'filename': '11월2일-1.xlsx', 'path': 'C:/일지/2026년-4474/11월2일-1.xlsx'}]
STATE['same_rows'] = [(f'용무{i + 1}\n둘째', f'목적지{i + 1}\n둘째') for i in range(12)] + [('마지막', '마지막 목적지')] + [('', '')] * 11
STATE['same_times'] = [('05:30', '')] + [('', '')] * 11 + [('', '19:10')] + [('', '')] * 11; STATE['sources'] = srcs(same=SAME2)
def d_same(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg)
    st['s0'] = MOVES[-1] if MOVES else None
    st['s1'] = (row_vals(dlg)[0], row_vals(dlg)[11], labels(dlg)[1], labels(dlg)[0], shown(dep_cells(dlg)), shown(arr_cells(dlg)))
    btn(dlg, '다음 장 ▶').command(); st['s2'] = (row_vals(dlg)[0], labels(dlg)[1], shown(dep_cells(dlg)), shown(arr_cells(dlg))); st['pv'] = labels(dlg)[2]
    set_row(dlg, 1, '용무14', '목적지14'); st['s3'] = shown(arr_cells(dlg))
    YES[:] = [True]; btn(dlg, '저장').command(); st['plan'] = CALLS['create'][0][0]; btn(dlg, '닫기').command()
open_dlg(d_same)
check("같은 날짜 일지('11월2일' 1장 + '11월2일-1' 2장)가 있으면 용무·목적지를 모두 불러옴(줄바꿈 그대로, 장 표시 1 / 2 장) + 시간도 같은 줄에: 1장에는 출발 05:30 만, 2장에는 도착 19:10(첫 줄)만, 불러온 뒤 맨 윗줄로 스크롤", st['s1'][0] == ('용무1\n둘째', '목적지1\n둘째') and st['s1'][1] == ('용무12\n둘째', '목적지12\n둘째') and st['s1'][2] == '1 / 2 장' and '불러왔습니다' in st['s1'][3] and st['s1'][4] == {0: '05:30'} and st['s1'][5] == {}
      and st['s2'] == (('마지막', '마지막 목적지'), '2 / 2 장', {}, {0: '19:10'}) and st['s0'] == 0, str((st['s1'], st['s2'])))
check("불러온 시간이 기본 배치와 같아서, 2장에 목적지를 더 쓰면 도착 19:10 이 2장 2번 줄로 따라 내려가고, 저장하면 불러온 이름 그대로 '11월2일.xlsx'(1장)·'11월2일-1.xlsx'(2장)", st['s3'] == {1: '19:10'} and [f['filename'] for f in st['plan']['files']] == ['11월2일.xlsx', '11월2일-1.xlsx'] and [(a, h) for a, h, _k in st['plan']['files'][0]['time_cells']] == [('H17', '05:30')] and [(a, h) for a, h, _k in st['plan']['files'][1]['time_cells']] == [('I18', '19:10')])

# ----- 기존 파일을 불러와 고친 경우: 파일 이름을 바꾸지 않고 같은 이름으로 덮어쓰기 -----
OLD = [{'filename': '1월3일-1.xlsx', 'path': 'C:/일지/2026년-4474/1월3일-1.xlsx'}, {'filename': '1월3일-2.xlsx', 'path': 'C:/일지/2026년-4474/1월3일-2.xlsx'}]     # 예전 규칙으로 만들어진 일지 (1장 = -1, 2장 = -2)
STATE['same_rows'] = [(f'용무{i + 1}', f'목적지{i + 1}') for i in range(12)] + [('옛용무13', '옛목적지13')] + [('', '')] * 11; STATE['same_times'] = []; STATE['sources'] = srcs(same=OLD)
def d_over(dlg):
    set_date(dlg, f'{Y}-01-03'); pick_car(dlg)
    st['o_lab'] = (labels(dlg)[0], labels(dlg)[2])
    btn(dlg, '다음 장 ▶').command(); set_row(dlg, 0, '고친용무13', '고친목적지13')
    YES[:] = [True]; btn(dlg, '저장').command(); st['o_plan'] = CALLS['create'][0][0]; st['o_ask'] = [m for m in MSG if m[0] == 'askyesno'][0][2]
    set_row(dlg, 1, '용무14', '목적지14'); YES[:] = [True]; btn(dlg, '저장').command(); st['o_plan2'] = CALLS['create'][1][0]                           # 방금 저장한 파일도 이름 그대로 이어서 덮어씀
    btn(dlg, '닫기').command()
open_dlg(d_over)
check("예전 규칙('1월3일-1', '1월3일-2')의 일지를 불러오면 안내에 '파일 이름을 바꾸지 않고 같은 이름으로 덮어씁니다'와 저장 파일 이름 그대로(1월3일-1.xlsx, 1월3일-2.xlsx)가 보임", '같은 이름으로 덮어씁니다' in st['o_lab'][0] and '1월3일-1.xlsx, 1월3일-2.xlsx' in st['o_lab'][0] and '저장 파일: 1월3일-1.xlsx, 1월3일-2.xlsx' in st['o_lab'][1], str(st['o_lab']))
check("고쳐서 저장하면 파일 이름을 바꾸지 않고 불러온 이름 그대로 덮어씀: 저장 계획의 파일 이름 ['1월3일-1.xlsx', '1월3일-2.xlsx'], 확인 창에도 같은 이름, 2장에 고친 내용", [f['filename'] for f in st['o_plan']['files']] == ['1월3일-1.xlsx', '1월3일-2.xlsx'] and '1월3일-1.xlsx, 1월3일-2.xlsx' in st['o_ask'] and st['o_plan']['files'][1]['rows'][0] == ('고친용무13', '고친목적지13'), str([f['filename'] for f in st['o_plan']['files']]))
check("저장한 뒤 이어서 고쳐 다시 저장해도 같은 이름(불러온 이름) 그대로", [f['filename'] for f in st['o_plan2']['files']] == ['1월3일-1.xlsx', '1월3일-2.xlsx'], str([f['filename'] for f in st['o_plan2']['files']]))
def d_more(dlg):
    set_date(dlg, f'{Y}-01-03'); pick_car(dlg)
    btn(dlg, '다음 장 ▶').command(); set_row(dlg, 0, '용무13', '목적지13'); set_row(dlg, 11, '용무24', '목적지24')
    for i in range(1, 11): set_row(dlg, i, f'용무{13 + i}', f'목적지{13 + i}')
    btn(dlg, '다음 장 ▶').command(); set_row(dlg, 0, '용무25', '목적지25')
    YES[:] = [True]; btn(dlg, '저장').command(); st['more'] = CALLS['create'][0][0]; btn(dlg, '닫기').command()
open_dlg(d_more)
check("장이 늘어 3장이 되면 불러온 이름은 그대로 두고 새 장만 다음 번호 '1월3일-3.xlsx' 로 이어서 만듦", [f['filename'] for f in st['more']['files']] == ['1월3일-1.xlsx', '1월3일-2.xlsx', '1월3일-3.xlsx'], str([f['filename'] for f in st['more']['files']]))
def d_reset(dlg):
    set_date(dlg, f'{Y}-01-03'); pick_car(dlg)
    set_date(dlg, f'{Y}-01-04'); set_row(dlg, 0, '새용무', '새목적지'); YES[:] = [True]; btn(dlg, '저장').command(); st['d_other'] = CALLS['create'][0][0]
    set_date(dlg, f'{Y}-01-03'); st['back_names'] = labels(dlg)[2]
    btn(dlg, '용무·목적지 지우기').command(); set_row(dlg, 0, '처음부터', '다시 씀'); YES[:] = [True]; btn(dlg, '저장').command(); st['d_clear'] = CALLS['create'][1][0]
    btn(dlg, '닫기').command()
open_dlg(d_reset)
check("날짜를 바꾸면 이전 날짜의 불러온 이름(1월3일-1, -2)은 잊고 기본 규칙(1월4일.xlsx, 1월4일-1.xlsx), [용무·목적지 지우기] 후 처음부터 다시 쓰면 새로 만드는 것이므로 기본 규칙(1월3일.xlsx)", [f['filename'] for f in st['d_other']['files']] == ['1월4일.xlsx', '1월4일-1.xlsx'] and [f['filename'] for f in st['d_clear']['files']] == ['1월3일.xlsx'], str(([f['filename'] for f in st['d_other']['files']], [f['filename'] for f in st['d_clear']['files']])))
STATE['sources'] = srcs(same=SAME2[:1]); STATE['same_rows'] = [(f'용무{i + 1}', f'목적지{i + 1}') for i in range(6)] + [('', '')] * 6
STATE['same_times'] = [('06:00', '09:00')] + [('', '')] * 3 + [('', '17:30')] + [('', '')] * 7
def d_same_man(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg)
    st['sm1'] = (shown(dep_cells(dlg)), shown(arr_cells(dlg))); set_row(dlg, 6, '용무7', '목적지7'); st['sm2'] = shown(arr_cells(dlg)); btn(dlg, '닫기').command()
open_dlg(d_same_man)
check("불러온 일지의 시간이 기본 배치와 다르면 쓰여 있던 줄 그대로 두고, 목적지를 더 써도 따라 내려가지 않음", st['sm1'] == ({0: '06:00'}, {0: '09:00', 4: '17:30'}) and st['sm2'] == {0: '09:00', 4: '17:30'}, str((st['sm1'], st['sm2'])))
STATE['same_rows'] = [('원래', '원래목적지')] + [('', '')] * 11
def d_same2(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg, '4474'); n0 = CALLS['same_read']; set_date(dlg, '2026-11-03'); st['again'] = (CALLS['same_read'] == n0, row_vals(dlg)[0][0]); btn(dlg, '닫기').command()
open_dlg(d_same2)
check("이미 입력한 내용이 있으면 같은 날짜 일지가 있어도 자동으로 덮어 불러오지 않음", st['again'] == (True, '원래'))
def d_same3(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg); type_in(texts(dlg)[2], '내가쓴'); set_date(dlg, '2026-11-03'); st['note'] = labels(dlg)[0]
    STATE['same_rows'] = [('불러온', '불러온목적지')] + [('', '')] * 11
    YES[:] = [False]; n0 = len(MOVES); btn(dlg, '불러오기').command(); st['no'] = (texts(dlg)[2].get(), [m[0] for m in MSG], len(MOVES) - n0)
    MSG.clear(); YES[:] = [True]; n0 = len(MOVES); btn(dlg, '불러오기').command(); st['yes'] = (texts(dlg)[2].get(), texts(dlg)[3].get(), len(MOVES) - n0); btn(dlg, '닫기').command()
open_dlg(d_same3)
check("입력한 내용이 있을 때 [불러오기]: 확인 창에서 [아니오]면 그대로(스크롤도 그대로), [예]면 같은 날짜 일지 내용으로 바꾸고 맨 윗줄로 스크롤 / 안내 문구에 [불러오기] 설명", st['no'][0] != '불러온' and 'askyesno' in st['no'][1] and st['no'][2] == 0 and st['yes'][:2] == ('불러온', '불러온목적지') and st['yes'][2] >= 1 and '[불러오기]' in st['note'])
STATE['sources'] = srcs(); STATE['same_rows'] = []; STATE['same_times'] = []

def d8(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg)
    set_row(dlg, 0, '악취\n차단기', '제기동\n122-521'); set_row(dlg, 1, '도로동공', '휘경동 119-35')
    YES[:] = [True]; btn(dlg, '저장').command(); st['msgs'] = list(MSG); st['after'] = snap(); btn(dlg, '닫기').command()
open_dlg(d8)
plan, with_holder = CALLS['create'][0]
ask = [m for m in st['msgs'] if m[0] == 'askyesno'][0]
check("저장 흐름: 확인 창(시간 포함) -> 엑셀 점검 -> 일지 만들기 호출. 줄바꿈이 그대로 계획에 담김, 시간 06:00 / 18:00 (H17 / I18 = 마지막 목적지 줄)",
      CALLS['prepare'] == 1 and len(CALLS['create']) == 1 and with_holder and plan['n_files'] == 1 and plan['car_cell'] == '86너\n4474' and plan['rider'] == '손창오\n外2명' and plan['rows'][0] == ('악취\n차단기', '제기동\n122-521') and len(plan['rows']) == 12
      and [(a, h) for a, h, _k in plan['files'][0]['time_cells']] == [('H17', '06:00'), ('I18', '18:00')] and '출발 06:00 (H17)' in ask[2] and '도착 18:00 (I18)' in ask[2] and '악취 / 차단기' in ask[2], ask[2])
check("진행 표시: 저장하는 동안 '일지 1개를 저장하는 중...(처음에는 … 몇 초)'과 단추 잠김, 끝나면 문구 없음·단추 풀림, 완료 안내", '저장하는 중' in CALLS['seen'][0] and '처음에는' in CALLS['seen'][0] and set(CALLS['seen'][1]) == {'disabled'} and st['after'][0] == '' and set(st['after'][1]) == {'normal'} and st['msgs'][-1][0] == 'showinfo' and '11월2일.xlsx' in st['msgs'][-1][2])
def d_pg(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg)
    for i in range(12): set_row(dlg, i, f'용무{i + 1}', f'목적지{i + 1}')
    st['p1'] = (shown(dep_cells(dlg)), shown(arr_cells(dlg)))
    btn(dlg, '다음 장 ▶').command(); st['p2'] = (labels(dlg)[1], row_vals(dlg) == [('', '')] * 12, shown(dep_cells(dlg)), shown(arr_cells(dlg)))
    set_row(dlg, 0, '용무13', '목적지13'); st['p2b'] = shown(arr_cells(dlg)); set_row(dlg, 1, '용무14', '목적지14'); st['p2c'] = shown(arr_cells(dlg))
    set_time(dlg, 'dep', 0, '07:00'); st['p2d'] = shown(dep_cells(dlg))
    btn(dlg, '◀ 이전 장').command(); st['back'] = (labels(dlg)[1], row_vals(dlg)[0], row_vals(dlg)[11], shown(dep_cells(dlg)), shown(arr_cells(dlg)))
    btn(dlg, '다음 장 ▶').command(); YES[:] = [True]; btn(dlg, '저장').command(); st['msgs'] = list(MSG)
    st['names1'] = [f['filename'] for f in CALLS['create'][0][0]['files']]
    set_row(dlg, 2, '용무15', '목적지15'); YES[:] = [True]; btn(dlg, '저장').command(); st['names2'] = [f['filename'] for f in CALLS['create'][1][0]['files']]; btn(dlg, '닫기').command()
open_dlg(d_pg)
pl, _h = CALLS['create'][0]
check("12줄을 다 쓰면 1장의 도착 칸은 12번 줄에 있고, 빈 2장을 열면 2장의 칸은 모두 비어 있음(수정은 가능) / 2장에 쓰면 도착이 2장 마지막 목적지 줄로 따라 내려가고, 2장 첫 줄에 출발 07:00 을 쓰면 줄마다 지정한 시간으로 바뀜", st['p1'] == ({0: '06:00'}, {11: '18:00'}) and st['p2'] == ('2 / 2 장', True, {}, {}) and st['p2b'] == {0: '18:00'} and st['p2c'] == {1: '18:00'} and st['p2d'] == {0: '07:00'} and st['back'][4] == {} and st['back'][3] == {0: '06:00'}, str((st['p1'], st['p2'], st['p2b'], st['p2c'])))
check("저장: 목적지 14줄이면 파일 2개 '11월2일.xlsx'(1장)·'11월2일-1.xlsx'(2장), 시간: 1장 출발 H17 06:00, 2장 출발 H17 07:00·도착 I18 18:00 / 저장한 뒤 이어서 고쳐 다시 저장해도 같은 이름", pl['n_files'] == 2 and st['names1'] == ['11월2일.xlsx', '11월2일-1.xlsx'] and st['names2'] == st['names1']
      and [(a, h) for a, h, _k in pl['files'][0]['time_cells']] == [('H17', '06:00')] and [(a, h) for a, h, _k in pl['files'][1]['time_cells']] == [('H17', '07:00'), ('I18', '18:00')], str([f['time_cells'] for f in pl['files']]))
def d_pg2(dlg):
    pick_car(dlg); btn(dlg, '다음 장 ▶').command(); st['blank'] = (labels(dlg)[1], list(MSG)); btn(dlg, '닫기').command()
open_dlg(d_pg2)
check("비어 있는 장에서는 [다음 장 ▶]이 새 장을 만들지 않고 안내만 함", st['blank'][0] == '1 / 1 장' and st['blank'][1][0][0] == 'showinfo' and '비어 있어' in st['blank'][1][0][2])
def d_pg4(dlg):
    pick_car(dlg); set_row(dlg, 0, 'a', 'b'); btn(dlg, '다음 장 ▶').command(); set_row(dlg, 0, 'c', 'd'); btn(dlg, '◀ 이전 장').command(); set_time(dlg, 'dep', 0, '07:00'); btn(dlg, '용무·목적지 지우기').command()
    st['cleared'] = (labels(dlg)[1], row_vals(dlg) == [('', '')] * 12, shown(dep_cells(dlg)), shown(arr_cells(dlg))); btn(dlg, '닫기').command()
open_dlg(d_pg4)
check("[용무·목적지 지우기]는 모든 장을 지우고 1장으로 돌아감 (시간은 그대로)", st['cleared'] == ('1 / 1 장', True, {0: '07:00'}, {0: '18:00'}), str(st['cleared']))
def d_err(dlg):
    pick_car(dlg); set_row(dlg, 0, 'a', 'b'); set_row(dlg, 2, 'c', 'd'); btn(dlg, '저장').command(); st['gap'] = (list(MSG), list(CALLS['create']))
    MSG.clear(); texts(dlg)[0].set('가' * 9); texts(dlg)[2].set('가나다라마바'); btn(dlg, '저장').command(); st['over'] = (list(MSG), list(CALLS['create'])); btn(dlg, '닫기').command()
open_dlg(d_err)
check("목적지 중간에 빈 줄이면 오류 안내만(확인 창 없음) / 칸 제한을 넘는 글자가 들어가 있으면 저장 단계에서도 막음", st['gap'][0][0][0] == 'showerror' and '2번 줄' in st['gap'][0][0][2] and not st['gap'][1] and st['over'][0][0][0] == 'showerror' and '차량번호' in st['over'][0][0][2] and '1번 줄 용무' in st['over'][0][0][2] and not st['over'][1])
def d11(dlg):
    pick_car(dlg); set_row(dlg, 0, 'a', 'b'); YES[:] = [False]; btn(dlg, '저장').command(); st['no'] = (list(CALLS['create']), CALLS['prepare'], texts(dlg)[2].get(), snap()); btn(dlg, '닫기').command()
open_dlg(d11)
check("확인에서 [아니오] -> 저장하지 않고(엑셀 점검·실행도 안 함) 입력값 그대로, 단추는 풀려 있음", st['no'][0] == [] and st['no'][1] == 0 and st['no'][2] == 'a' and 'disabled' not in st['no'][3][1] and not CALLS['holders'][0].alive)
STATE['create_err'] = '이 운행거리 파일이 엑셀에서 열려 있습니다.'
def d12(dlg):
    pick_car(dlg); set_row(dlg, 0, 'a', 'b'); YES[:] = [True]; btn(dlg, '저장').command(); st['fail'] = (list(MSG), texts(dlg)[2].get(), snap()); btn(dlg, '닫기').command()
open_dlg(d12)
STATE['create_err'] = None
check("저장 중 오류(FillupError) -> '저장 실패' 안내(원인 문구 그대로), 입력값 유지, 단추 풀림", st['fail'][0][-1][0] == 'showerror' and '저장 실패' in st['fail'][0][-1][1] and '엑셀에서 열려' in st['fail'][0][-1][2] and st['fail'][1] == 'a' and set(st['fail'][2][1]) == {'normal'})
def d9(dlg):
    set_date(dlg, '2026-11-02'); pick_car(dlg); set_row(dlg, 0, 'a', 'b'); YES[:] = [True]; btn(dlg, '저장').command()
    set_date(dlg, '2026-11-03'); set_row(dlg, 0, 'c', 'd'); YES[:] = [True]; btn(dlg, '저장').command(); st['seen9'] = CALLS['seen']; btn(dlg, '닫기').command()
open_dlg(d9)
check("연속 저장: 엑셀이 이미 떠 있으면 점검을 다시 하지 않고 '처음에는…' 안내도 없음, 같은 재사용 장치 사용", CALLS['prepare'] == 1 and len(CALLS['create']) == 2 and all(c[1] for c in CALLS['create']) and '처음에는' not in st['seen9'][0] and len(CALLS['holders']) == 1 and CALLS['holders'][0].closed == 1)
def d13(dlg):
    set_date(dlg, '2026-13-45'); combo(dlg).set('4474'); btn(dlg, '저장').command(); st['m1'] = list(MSG)
    combo(dlg).set(''); set_date(dlg, '2026-11-02'); btn(dlg, '저장').command(); st['m2'] = list(MSG); btn(dlg, '닫기').command()
open_dlg(d13)
check("입력 검사: 날짜 형식 오류 / 차량번호 없음 -> 각각 경고, 일지를 만들지 않음", [m[0] for m in st['m2']] == ['showwarning', 'showwarning'] and '날짜' in st['m1'][0][2] and '차량번호' in st['m2'][1][2] and not CALLS['create'])
def d15(dlg):
    ui_journal.pick_date = lambda tk_, p, init: D(2026, 12, 25)
    pick_car(dlg); btn(dlg, '달력').command(); st['cal'] = (entries(dlg)[0].get(), labels(dlg)[2]); btn(dlg, '닫기').command()
open_dlg(d15)
check("[달력]에서 날짜를 고르면 날짜 칸에 yyyy-mm-dd 로 들어가고 저장 미리보기(12월25일.xlsx)도 바뀜", st['cal'][0] == '2026-12-25' and '12월25일.xlsx' in st['cal'][1] and '2026년 12월 25일' in st['cal'][1])
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
