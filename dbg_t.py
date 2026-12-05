# -*- coding: utf-8 -*-
"""test_period_pins.py - "구간 조회로 입력"(한 구간에 여러 고정값을 한꺼번에 입력)을 확인한다.
(1) pin_period.py 의 계산: 구간 찾기(주유일 당일은 다음 구간), 일지 날짜 모으기, 일지에서 현재 운행거리 읽기, 합계 검사
(2) ui_pin.py 의 조회 창: 시험용 가짜 tkinter 로 '조회 -> 일부 날짜만 입력 -> 적용'과 오류 안내를 끝까지 흉내 내어 확인
(3) 엔진: 한 구간에 여러 고정값을 주면 그 날들은 입력값 그대로, 나머지 날은 남은 거리를 나눠 가지는지 확인
실제 엑셀·화면·설정 파일은 건드리지 않는다(임시 폴더와 가짜 창만 사용).
사용:  python test_period_pins.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import contextlib, io, os, shutil, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import settings, pin_period

results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

RECS = [{'date': '2026-10-01', 'odo': 1000.0}, {'date': '2026-10-08', 'odo': 1100.0}, {'date': '2026-10-15', 'odo': 1250.0}]

# ---------- (1) 계산 ----------
a = pin_period.find_period(RECS, '2026-10-10')
check('날짜가 속한 구간을 찾음', a and (a[0]['date'], a[1]['date']) == ('2026-10-08', '2026-10-15'))
b = pin_period.find_period(RECS, '2026-10-08')
check('주유일 당일은 다음 구간', b and b[0]['date'] == '2026-10-08')
check('마지막 주유일/첫 기록 이전은 구간 없음', pin_period.find_period(RECS, '2026-10-15') is None and pin_period.find_period(RECS, '2026-09-30') is None)
check('구간 총거리', pin_period.period_distance(*a) == 150)

tmp = tempfile.mkdtemp()
try:
    import openpyxl
    paths = {}
    for d, km in (('2026-10-08', 20), ('2026-10-09', 21.5), ('2026-10-10', None), ('2026-10-15', 5)):
        wb = openpyxl.Workbook(); ws = wb.active
        if km is not None: ws[settings.CELL_MAPPING['금일누계']] = km
        fp = os.path.join(tmp, f'{d}.xlsx'); wb.save(fp); paths[d] = fp
    check('일지에서 현재 운행거리 읽기(정수/소수/빈 칸/없는 파일)',
          pin_period.read_day_km(paths['2026-10-08']) == 20 and pin_period.read_day_km(paths['2026-10-09']) == 21.5
          and pin_period.read_day_km(paths['2026-10-10']) is None and pin_period.read_day_km(os.path.join(tmp, 'none.xlsx')) is None)

    def fake_collect(folder, car, year):
        return [{'filename': os.path.basename(p), 'date': d, 'path': p} for d, p in paths.items()]
    got = pin_period.period_log_dates('1799', '2026-10-08', '2026-10-15', collect=fake_collect, find_folder=lambda c: tmp)
    check('구간의 일지 날짜만 모음(시작일 포함, 다음 주유일 제외)', list(got) == ['2026-10-08', '2026-10-09', '2026-10-10'])
    try:
        pin_period.period_log_dates('1799', '2026-10-08', '2026-10-15', collect=fake_collect, find_folder=lambda c: None); ok = False
    except LookupError:
        ok = True
    check('차량 일지 폴더가 없으면 LookupError', ok)
finally:
    pass

days = ['2026-10-08', '2026-10-09', '2026-10-10', '2026-10-11']
r = pin_period.check_pins(150, days, {'2026-10-08': 30, '2026-10-10': 40})
check('여러 날 고정: 합계/남는 거리/자동 분배 일수', (r['sum'], r['remain'], r['free'], r['errors']) == (70, 80, 2, []))
check('합계가 총거리 초과면 오류', bool(pin_period.check_pins(150, days, {'2026-10-08': 100, '2026-10-09': 60})['errors']))
check('전부 고정했는데 합계가 다르면 오류', bool(pin_period.check_pins(100, days[:2], {days[0]: 30, days[1]: 40})['errors']))
check('전부 고정하고 합계가 같으면 통과', not pin_period.check_pins(100, days[:2], {days[0]: 30, days[1]: 70})['errors'])
check('일지 없는 날짜의 값은 합계에서 제외', pin_period.check_pins(150, days, {'2026-12-31': 999})['sum'] == 0)

# ---------- (2) 조회 창 (가짜 tkinter) ----------
class W:
    def __init__(self, *a, **k):
        self.kw = dict(k); self.children = []; self.text = k.get('text', ''); self.command = k.get('command')
        self._val = ''; self.tv = k.get('textvariable')
        P = a[0] if a and isinstance(a[0], W) else None
        if P is not None: P.children.append(self)
        FAKE['all'].append(self)
    def __getattr__(self, n):
        if n.startswith('__'): raise AttributeError(n)
        return lambda *a, **k: None
    def config(self, **k):
        self.kw.update(k)
        if 'command' in k: self.command = k['command']
    configure = config
    def get(self):
        return self.tv.get() if self.tv is not None else self._val
    def set(self, v):
        if self.tv is not None: self.tv.set(v)
        else: self._val = v
    def insert(self, i, v): self.set(v)
    def delete(self, a, b=None): self.set('')
    def winfo_children(self): return list(self.children)
    def destroy(self):
        self.destroyed = True
        for c in list(self.children): c.destroy()
class SV:
    def __init__(self, *a, value='', **k): self.v = value; self.cbs = []
    def get(self): return self.v
    def set(self, v):
        self.v = v
        for cb in self.cbs: cb()
    def trace_add(self, mode, cb): self.cbs.append(lambda: cb())
FAKE = {'all': []}
tk = types.SimpleNamespace(Toplevel=W, Label=W, Entry=W, Button=W, Frame=W, Canvas=W, Scrollbar=W, StringVar=SV)
ttk = types.SimpleNamespace(Combobox=W)
MSG = []
messagebox = types.SimpleNamespace(showwarning=lambda t, m, **k: MSG.append(m), showinfo=lambda *a, **k: None, askyesno=lambda *a, **k: True)

sys.modules.setdefault('engine', types.ModuleType('engine'))
import ui_pin
ui_pin._center_on_parent = lambda *a, **k: None
# 구간 조회에서 쓰는 두 함수를 시험용 파일 목록으로 대신한다
ui_pin.period_log_dates = lambda car, s, e: pin_period.period_log_dates(car, s, e, collect=fake_collect, find_folder=lambda c: tmp)

mileage = {'1799': {'info': {'name': 'a'}, 'records': RECS}}
def run_dialog(script, existing=None):
    FAKE['all'].clear(); MSG.clear()
    class Parent(W):
        def wait_window(self, dlg): script(dlg)
    return ui_pin._ask_period_pins(tk, ttk, messagebox, Parent(), mileage, {'1799': '2026'}, existing or {})

def parts():
    ws = FAKE['all']
    car = next(w for w in ws if isinstance(w, W) and w.kw.get('values') is not None)
    ent = [w for w in ws if w.__class__ is W and 'justify' in w.kw and w.kw.get('width') in (14,)]
    btn = {w.text: w for w in ws if w.command is not None or w.text in ('조회', '입력한 값 적용')}
    return car, ent, btn


def s(dlg):
    car, ent, btn = parts(); print(len(ent), list(btn))
    car.set('1799'); ent[0].set('10-10'); print(repr(car.get()),repr(ent[0].get()))
    btn['조회'].command(); print('MSG',MSG)
    print([ (w.__class__.__name__, w.kw.get('textvariable') is not None, getattr(w,'destroyed',False)) for w in FAKE['all'] if w.tv is not None])
run_dialog(s)
