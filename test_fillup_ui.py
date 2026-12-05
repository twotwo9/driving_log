# -*- coding: utf-8 -*-
"""test_fillup_ui.py - [주유기록] 창과 달력 시험 (가짜 창, 가짜 엑셀 기록 함수 사용. 실제 엑셀·파일은 건드리지 않음)
사용:  python test_fillup_ui.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, io, os, sys, types
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

SCRIPTS = []
class W:
    def __init__(self, *a, **k):
        self.kw = dict(k); self.children = []; self.text = k.get('text', ''); self.command = k.get('command')
        self._val = ''; self.tv = k.get('textvariable'); self.binds = {}; self.grid_kw = {}; self.pack_kw = {}; self.destroyed = False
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
tk = types.SimpleNamespace(Toplevel=mk('Toplevel'), Label=mk('Label'), Entry=mk('Entry'), Button=mk('Button'), Frame=mk('Frame'), StringVar=SV)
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

import settings, fillup_io, ui_fillup
ui_fillup._center_on_parent = lambda *a, **k: None
ui_fillup._hide_until_ready = lambda *a, **k: None
ui_fillup._schedule_fade_in = lambda *a, **k: None
cap = io.StringIO()
D = date

# ===== 1) 달력·입력 해석 =====
m = ui_fillup.month_matrix(2026, 11)
check("달력 칸(2026년 11월): 일요일 시작, 첫 주는 1일(일요일) 시작, 30일까지", m[0][0] == 1 and m[0][6] == 7 and max(max(w) for w in m) == 30 and len(m) == 5, str(m))
check("달 이동: 2026-12 +1 -> 2027-01 / 2026-01 -1 -> 2025-12 / 연 이동 ±12", ui_fillup.shift_month(2026, 12, 1) == (2027, 1) and ui_fillup.shift_month(2026, 1, -1) == (2025, 12) and ui_fillup.shift_month(2026, 5, 12) == (2027, 5) and ui_fillup.shift_month(2026, 5, -12) == (2025, 5))
check("ODO 입력 해석: 쉼표·km·공백 허용, 0 이하·글자는 None", [ui_fillup.parse_odo(x) for x in ('123,456', '123456.5', ' 98 km ', '0', '-5', 'abc', '')] == [123456, 123456.5, 98, None, None, None, None])

# ===== 2) 입력 중 참고 문구 (평균 운행거리와 이번 운행거리) =====
recs = [{'date': '2026-09-01', 'odo': 10000.0}, {'date': '2026-09-15', 'odo': 10400.0}, {'date': '2026-10-01', 'odo': 10900.0}, {'date': '2026-10-14', 'odo': 11300.0}]
t, lv = ui_fillup.context_hint(recs, D(2026, 10, 20), 11700)
check("정상 입력(+400): '입력한 ODO', 이전 기록, '이번 운행거리: 400 km', '최근 3구간 평균: 433 km (-8%)', 최근 구간별(400·500·400) 이 보이고 등급은 info",
      lv == 'info' and all(s in t for s in ('입력한 ODO: 11,700 km', '이전 기록: 2026-10-14', '이번 운행거리: 400 km', '최근 3구간 평균: 433 km', '-8%', '400 · 500 · 400')), t)
t, lv = ui_fillup.context_hint(recs, D(2026, 10, 20), 12400)
check("운행거리가 평균의 2.5배(오타 의심): ※ 경고 문구와 등급 warn", lv == 'warn' and '※' in t and '2.5배' in t and '+154%' in t, t)
t, lv = ui_fillup.context_hint(recs, D(2026, 10, 20), 11350)
check("운행거리가 평균의 0.1배(너무 작음): 경고 warn", lv == 'warn' and '작습니다' in t, t)
t, lv = ui_fillup.context_hint(recs, D(2026, 10, 20), 11000)
check("이전 기록 이하 ODO: 오류 문구와 등급 error (운행거리·평균은 보이지 않음)", lv == 'error' and '이전 기록' in t and '이번 운행거리' not in t, t)
t, lv = ui_fillup.context_hint(recs, D(2026, 10, 5), 11400)
check("다음 기록 이상 ODO(중간 날짜): 오류 error", lv == 'error' and '다음 기록' in t)
t, lv = ui_fillup.context_hint(recs, D(2026, 10, 5), 11250)
check("중간 날짜는 그 날짜 이전 기록으로만 평균(400·500) 계산: '최근 2구간 평균 450', 이번 운행거리 350", lv == 'info' and '최근 2구간 평균: 450 km' in t and '이번 운행거리: 350 km' in t, t)
t, lv = ui_fillup.context_hint(recs, D(2026, 10, 20), None)
check("ODO 를 아직 안 적었으면 이전 기록만 보이고 운행거리 줄은 없음", '이전 기록' in t and '이번 운행거리' not in t and '입력한 ODO' not in t and lv == 'info')
t, lv = ui_fillup.context_hint(recs[:1], D(2026, 10, 20), 10500)
check("기록이 1건뿐이면 평균 없이 이번 운행거리(500 km)만", '이번 운행거리: 500 km' in t and '평균' not in t and lv == 'info', t)
t, lv = ui_fillup.context_hint([], D(2026, 10, 20), 10500)
check("기록이 없으면 입력한 ODO 만 보임 / 날짜가 없으면 빈 문구", t == '입력한 ODO: 10,500 km' and lv == 'info' and ui_fillup.context_hint(recs, None, 5) == ("", 'info'), t)
t, lv = ui_fillup.context_hint(recs, D(2026, 10, 20), 15000)
check("이전 기록보다 3000km 이상 늘면 경고(warn)", lv == 'warn' and '3000' in t, t)

# ===== 3) 달력 창 =====
def run_cal(script, initial=None):
    SCRIPTS[:] = [script]
    return ui_fillup.pick_date(tk, Parent(), initial)
st = {}
def c1(dlg):
    st['title'] = [l.text for l in find(dlg, 'Label') if '년' in l.text]
    st['days'] = sorted(int(b.text) for b in find(dlg, 'Button') if b.text.isdigit())
    st['wd'] = [l.text for l in find(dlg, 'Label') if l.text in ui_fillup._WEEKDAYS]
    [b for b in find(dlg, 'Button') if b.text == '15'][0].command()
r = run_cal(c1, D(2026, 11, 3))
check("달력 창: 제목 '2026년 11월', 1~30일 단추, 요일 글자 7개, 15일을 누르면 2026-11-15", st['title'] == ['2026년 11월'] and st['days'] == list(range(1, 31)) and st['wd'] == list(ui_fillup._WEEKDAYS) and r == D(2026, 11, 15), str((st, r)))
def c2(dlg):
    next_b = find(dlg, 'Button', '›')[0]; next_b.command(); next_b.command()
    st['t2'] = [l.text for l in find(dlg, 'Label') if '년' in l.text]
    find(dlg, 'Button', '»')[0].command()
    st['t3'] = [l.text for l in find(dlg, 'Label') if '년' in l.text]
    find(dlg, 'Button', '‹')[0].command(); find(dlg, 'Button', '«')[0].command()
    st['t4'] = [l.text for l in find(dlg, 'Label') if '년' in l.text]
    [b for b in find(dlg, 'Button') if b.text == '1'][0].command()
r = run_cal(c2, D(2026, 11, 3))
check("달력 이동: › 두 번 -> 2027년 1월, » -> 2028년 1월, ‹ « -> 2026년 12월, 1일 클릭 -> 2026-12-01", st['t2'] == ['2027년 1월'] and st['t3'] == ['2028년 1월'] and st['t4'] == ['2026년 12월'] and r == D(2026, 12, 1), str((st['t2'], st['t3'], st['t4'], r)))
check("[오늘] -> 오늘 날짜 / [닫기] -> None", run_cal(lambda dlg: find(dlg, 'Button', '오늘')[0].command(), D(2020, 1, 1)) == date.today() and run_cal(lambda dlg: find(dlg, 'Button', '닫기')[0].command(), D(2026, 11, 3)) is None)

# ===== 4) 주유기록 창 =====
HIST = {'1799': {'info': {'name': '덤프', 'car_number': '1799'}, 'records': [dict(r) for r in recs]},
        '4474': {'info': {'name': float('nan'), 'car_number': '4474'}, 'records': []}}
CALLS = {'prepare': 0, 'preview': [], 'record': [], 'parse': 0, 'holders': [], 'seen': {}}
def fake_parse(p): CALLS['parse'] += 1; return HIST
ui_fillup.parse_mileage_data = fake_parse
def fake_prepare(parent): CALLS['prepare'] += 1; return CALLS.get('prepare_ok', True)
ui_fillup._prepare_excel = fake_prepare
class FakeHolder:                                     # 엑셀을 재사용하는 ExcelHolder 대신 (기록하면 '엑셀이 떠 있음' 상태가 됨)
    def __init__(self): self.alive = False; self.closed = 0; CALLS['holders'].append(self)
    def close(self): self.closed += 1; self.alive = False
fillup_io.ExcelHolder = FakeHolder
def mkplan(car, d, odo, action='insert', warnings=(), errors=(), dist_action='write'):
    return {'car': car, 'date': d, 'odo': odo, 'odo_col': 2, 'row': 9, 'action': action, 'old': None, 'prev': (D(2026, 10, 14), 11300.0, 8), 'next': None, 'delta': odo - 11300.0,
            'avg': 433.3, 'avg_n': 3, 'fmt_ref': 'above', 'dist_col': 3, 'dist': odo - 11300.0, 'dist_action': dist_action, 'next_fix': None, 'notes': [], 'warnings': list(warnings), 'errors': list(errors)}
CALLS['plan_fn'] = lambda car, d, odo: mkplan(car, d, odo)
DLG = {}
def snap():
    dlg = DLG['dlg']
    status = [l.tv.get() for l in find(dlg, 'Label') if l.tv is not None][2]
    return status, [b.kw.get('state') for b in find(dlg, 'Button') if b.text in ('기록', '달력', '닫기')]
def fake_preview(path, car, d, odo, holder=None):
    CALLS['preview'].append((path, car, d, odo, holder is not None)); CALLS['seen']['preview'] = snap(); return CALLS['plan_fn'](car, d, odo)
fillup_io.preview = fake_preview
def fake_record(path, car, d, odo, expected=None, holder=None):
    CALLS['record'].append((car, d, odo, expected is not None, holder is not None)); CALLS['seen']['record'] = snap()
    if CALLS.get('record_err'): raise fillup_io.FillupError(CALLS['record_err'])
    if holder is not None: holder.alive = True
    HIST['1799']['records'].append({'date': d.strftime('%Y-%m-%d'), 'odo': float(odo)})
    return mkplan(car, d, odo), 'C:/백업/운행거리_20261116_100000.xlsx'
fillup_io.record = fake_record
def open_dlg(script):
    def wrapped(dlg):
        DLG['dlg'] = dlg; script(dlg)
    SCRIPTS[:] = [wrapped]; MSG.clear(); YES.clear()
    for k in ('preview', 'record', 'holders'): CALLS[k].clear()
    CALLS['prepare'] = 0; CALLS['parse'] = 0
    with contextlib.redirect_stdout(cap):
        ui_fillup.ask_fillup(Parent())
def ctl(dlg): return find(dlg, 'Combobox')[0], find(dlg, 'Entry')[0], find(dlg, 'Entry')[1]
def btn(dlg, text): return find(dlg, 'Button', text)[0]
def labels(dlg): return [l.tv.get() for l in find(dlg, 'Label') if l.tv is not None]
def hint_label(dlg): return [l for l in find(dlg, 'Label') if l.tv is not None][1]
def fill(dlg, car='1799', d='2026-10-20', odo='11,700'):
    cb, ed, eo = ctl(dlg)
    cb.set(car); ed.delete(0, 'end'); ed.insert(0, d); eo.delete(0, 'end'); eo.insert(0, odo)
def d1(dlg):
    cb, ed, eo = ctl(dlg)
    st['init'] = (cb.get(), ed.get(), eo.get(), [b.text for b in find(dlg, 'Button')], cb.kw.get('values'))
    cb.set('1799'); cb.binds['<<ComboboxSelected>>'](None)
    st['info'] = labels(dlg)[0]
    btn(dlg, '닫기').command()
open_dlg(d1)
check("주유기록 창: 차량 목록(1799, 4474), 날짜 기본값 = 오늘, ODO 비어 있음, 단추 [달력][기록][닫기]", st['init'][0] == '' and st['init'][1] == date.today().strftime('%Y-%m-%d') and st['init'][2] == '' and st['init'][3] == ['달력', '기록', '닫기'] and list(st['init'][4]) == ['1799', '4474'], str(st['init']))
check("차량을 고르면 이름과 최근 기록 3건이 최신순으로 보임", '1799 (덤프)' in st['info'] and st['info'].index('2026-10-14') < st['info'].index('2026-10-01') < st['info'].index('2026-09-15'), st['info'])
check("창을 닫으면 엑셀 재사용 장치(ExcelHolder)를 반드시 정리(close)함", len(CALLS['holders']) == 1 and CALLS['holders'][0].closed == 1)
def d2(dlg):
    cb, ed, eo = ctl(dlg); cb.set('4474'); cb.binds['<<ComboboxSelected>>'](None); st['info2'] = labels(dlg)[0]; btn(dlg, '닫기').command()
open_dlg(d2)
check("이름이 비어 있는(NaN) 차량은 이름 없이 차량번호만, 기록이 없으면 '기록 없음'", st['info2'].startswith('4474\n') and '기록 없음' in st['info2'], st['info2'])
def dh(dlg):
    cb, ed, eo = ctl(dlg); fill(dlg, odo='11700'); eo.binds['<KeyRelease>'](None)
    st['h1'] = (hint_label(dlg).tv.get(), hint_label(dlg).kw.get('fg'))
    fill(dlg, odo='12400'); eo.binds['<KeyRelease>'](None); st['h2'] = (hint_label(dlg).tv.get(), hint_label(dlg).kw.get('fg'))
    fill(dlg, odo='11000'); eo.binds['<KeyRelease>'](None); st['h3'] = hint_label(dlg).kw.get('fg')
    btn(dlg, '닫기').command()
open_dlg(dh)
check("ODO 를 입력하면 창에 이번 운행거리와 평균이 곧바로 보이고(파랑), 평균과 많이 다르면 주황, 기록 불가면 빨강으로 바뀜",
      '이번 운행거리: 400 km' in st['h1'][0] and '평균: 433 km' in st['h1'][0] and st['h1'][1] == '#1F2F5C' and '2.5배' in st['h2'][0] and st['h2'][1] == '#B26A00' and st['h3'] == '#C00000', str(st))
def d3(dlg):
    cb, ed, eo = ctl(dlg); cb.set(''); btn(dlg, '기록').command(); st['m1'] = list(MSG)
    fill(dlg, d='2026-13-45'); btn(dlg, '기록').command(); st['m2'] = list(MSG)
    fill(dlg, odo='abc'); btn(dlg, '기록').command(); st['m3'] = list(MSG)
    btn(dlg, '닫기').command()
open_dlg(d3)
check("입력 검사: 차량 미선택 / 날짜 형식 오류 / ODO 숫자 아님 -> 각각 경고, 엑셀은 열지 않음", [m[0] for m in st['m3']] == ['showwarning'] * 3 and '차량번호' in st['m1'][0][2] and '날짜' in st['m2'][1][2] and 'ODO' in st['m3'][2][2] and not CALLS['preview'])
def d4(dlg):
    fill(dlg); YES[:] = [True]; btn(dlg, '기록').command()
    st['msgs'] = list(MSG); st['odo_after'] = ctl(dlg)[2].get(); st['info4'] = labels(dlg)[0]; st['after_state'] = snap()
    btn(dlg, '닫기').command()
open_dlg(d4)
ask = [m for m in st['msgs'] if m[0] == 'askyesno'][0]
check("기록 흐름: 엑셀 안전 점검 -> 계획 확인 -> 확인 창(차량·날짜·ODO·위치·이번 운행거리·평균·백업 안내) -> 기록 호출(확인한 계획·재사용 엑셀 전달)",
      CALLS['prepare'] == 1 and len(CALLS['preview']) == 1 and CALLS['preview'][0][1:4] == ('1799', D(2026, 10, 20), 11700) and CALLS['preview'][0][4] and all(s in ask[2] for s in ('1799', '2026-10-20', '11,700', '9행', 'B열', '이번 운행거리: 400 km', '평균 433', '운행거리 기록: C9', '백업')) and CALLS['record'] == [('1799', D(2026, 10, 20), 11700, True, True)], ask[2])
check("진행 표시: 확인하는 동안 '기록 내용을 확인하는 중...'과 단추 잠김, 기록하는 동안 '엑셀에 기록하는 중...(처음에는 … 몇 초)'과 단추 잠김, 끝나면 문구 없음·단추 풀림",
      '확인하는 중' in CALLS['seen']['preview'][0] and set(CALLS['seen']['preview'][1]) == {'disabled'} and '기록하는 중' in CALLS['seen']['record'][0] and '처음에는' in CALLS['seen']['record'][0] and set(CALLS['seen']['record'][1]) == {'disabled'}
      and st['after_state'][0] == '' and set(st['after_state'][1]) == {'normal'}, str((CALLS['seen'], st['after_state'])))
check("기록 성공 후: 완료 안내(위치·백업), ODO 칸이 비워지고 최근 기록에 방금 값이 보임(창은 열린 채), 파일을 다시 읽지 않음(읽기 1회=창을 열 때만)", st['msgs'][-1][0] == 'showinfo' and '기록했습니다' in st['msgs'][-1][2] and '운행거리_20261116' in st['msgs'][-1][2] and st['odo_after'] == '' and '2026-10-20' in st['info4'] and CALLS['parse'] == 1, st['info4'])
HIST['1799']['records'][:] = [dict(r) for r in recs]
def d4b(dlg):
    fill(dlg, d='2026-10-20', odo='11,700'); YES[:] = [True]; btn(dlg, '기록').command()
    fill(dlg, d='2026-10-27', odo='12,100'); YES[:] = [True]; btn(dlg, '기록').command()
    st['seen2'] = dict(CALLS['seen']); btn(dlg, '닫기').command()
open_dlg(d4b)
check("연속 기록: 엑셀이 이미 떠 있으면(첫 기록 후) 엑셀 안전 점검을 다시 하지 않고 '처음에는…' 안내도 없음, 두 번 모두 같은 엑셀 재사용 장치 사용", CALLS['prepare'] == 1 and len(CALLS['record']) == 2 and all(r[4] for r in CALLS['record']) and '처음에는' not in st['seen2']['record'][0] and len(CALLS['holders']) == 1 and CALLS['holders'][0].closed == 1, str(CALLS['prepare']))
HIST['1799']['records'][:] = [dict(r) for r in recs]
def d5(dlg):
    fill(dlg); YES[:] = [False]; btn(dlg, '기록').command(); st['no'] = (list(CALLS['record']), [m[0] for m in MSG], ctl(dlg)[2].get(), snap()); btn(dlg, '닫기').command()
open_dlg(d5)
check("확인에서 [아니오] -> 기록하지 않고(엑셀도 안 띄움) 입력값은 그대로, 단추는 풀려 있음", st['no'][0] == [] and st['no'][1] == ['askyesno'] and st['no'][2] == '11,700' and set(st['no'][3][1]) == {'normal'} and not CALLS['holders'][0].alive)
CALLS['plan_fn'] = lambda car, d, odo: mkplan(car, d, odo, warnings=['이번 운행거리 1,100km 는 최근 3구간 평균 433km 의 2.5배입니다. ODO 에 오타(자릿수·숫자)가 없는지 확인하세요.'])
def d6(dlg):
    fill(dlg, odo='12,400'); YES[:] = [True]; btn(dlg, '기록').command(); st['warn'] = [m for m in MSG if m[0] == 'askyesno'][0][2]; btn(dlg, '닫기').command()
open_dlg(d6); HIST['1799']['records'][:] = [dict(r) for r in recs]
check("평균과 많이 다른 운행거리의 경고가 확인 창 [주의] 목록에 함께 보임", '[주의]' in st['warn'] and '2.5배' in st['warn'] and '오타' in st['warn'])
CALLS['plan_fn'] = lambda car, d, odo: mkplan(car, d, odo, errors=['ODO 는 이전 기록보다 커야 합니다.'])
def d7(dlg):
    fill(dlg); btn(dlg, '기록').command(); st['err'] = (list(MSG), list(CALLS['record']), snap()); btn(dlg, '닫기').command()
open_dlg(d7)
check("계획에 오류가 있으면 오류 안내만 하고 기록하지 않음(확인 창도 안 띄움), 단추는 풀림", st['err'][0][0][0] == 'showerror' and '이전 기록' in st['err'][0][0][2] and len(st['err'][0]) == 1 and not st['err'][1] and set(st['err'][2][1]) == {'normal'})
CALLS['plan_fn'] = lambda car, d, odo: mkplan(car, d, odo, action='same')
def d8(dlg):
    fill(dlg); btn(dlg, '기록').command(); st['same'] = (list(MSG), list(CALLS['record'])); btn(dlg, '닫기').command()
open_dlg(d8)
check("같은 값이 이미 있으면 안내만 하고 기록하지 않음", st['same'][0][0][0] == 'showinfo' and '이미 같은 값' in st['same'][0][0][2] and not st['same'][1])
CALLS['plan_fn'] = lambda car, d, odo: mkplan(car, d, odo)
CALLS['prepare_ok'] = False
def d9(dlg):
    fill(dlg); btn(dlg, '기록').command(); st['np'] = (list(CALLS['preview']), list(MSG), snap()); btn(dlg, '닫기').command()
open_dlg(d9)
CALLS['prepare_ok'] = True
check("엑셀이 열려 있어 점검이 거부하면(False) 파일을 읽지도 기록하지도 않음", not st['np'][0] and not st['np'][1] and 'disabled' not in st['np'][2][1])
CALLS['record_err'] = '엑셀에서 열려 있습니다.'
def d10(dlg):
    fill(dlg); YES[:] = [True]; btn(dlg, '기록').command(); st['rf'] = (list(MSG), ctl(dlg)[2].get(), snap()); btn(dlg, '닫기').command()
open_dlg(d10)
CALLS.pop('record_err')
check("기록 중 FillupError -> '기록 실패' 안내(원인 문구 그대로), 입력값 유지, 단추 풀림", st['rf'][0][-1][0] == 'showerror' and '기록 실패' in st['rf'][0][-1][1] and '엑셀에서 열려' in st['rf'][0][-1][2] and st['rf'][1] == '11,700' and set(st['rf'][2][1]) == {'normal'})
def d11(dlg):
    cb, ed, eo = ctl(dlg); cb.set('1799')
    ui_fillup.pick_date = lambda tk_, p, init: D(2026, 12, 25)
    btn(dlg, '달력').command(); st['cal'] = ctl(dlg)[1].get(); btn(dlg, '닫기').command()
open_dlg(d11)
check("[달력]에서 날짜를 고르면 날짜 칸에 yyyy-mm-dd 로 들어감", st['cal'] == '2026-12-25', st['cal'])
ui_fillup.parse_mileage_data = lambda p: (_ for _ in ()).throw(FileNotFoundError('운행거리 파일 없음'))
SCRIPTS[:] = []; MSG.clear()
with contextlib.redirect_stdout(cap): ui_fillup.ask_fillup(Parent())
check("운행거리 파일을 못 읽으면 오류 안내 후 창을 열지 않음", MSG and MSG[0][0] == 'showerror' and '운행거리 파일 없음' in MSG[0][2])
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
