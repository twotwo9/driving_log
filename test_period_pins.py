# -*- coding: utf-8 -*-
"""test_period_pins.py - "구간 조회로 입력", [기간 조회]와 [기간 조회 이력 관리], [마지막 처리 조회], 조회 이력 관리, 화면 설정(크기·색상)을 확인한다.
(1) pin_period.py : 구간 찾기, 일지 날짜 모으기, 운행거리·목적지 읽기, 합계 검사, 처리 로그 키 해석/차량별 마지막 구간
(2) storage.py    : 구간 조회 이력 / 기간 조회 이력 / 마지막 처리 기록 JSON (남기기/읽기/덮어쓰기/깨진 파일, 처리 로그와 같은 폴더, 경로 변경 시 이동)
(3) ui_pin.py     : 시험용 가짜 tkinter 로 확인 -
      버튼 배치([조회][조회 이력 관리] / [기간 조회][기간 조회 이력 관리] / '조회한 구간' 오른쪽 옆 [마지막 처리 조회]),
      표 열 순서, 연번이 구간마다 1부터, 컬럼명 고정, 마우스 휠(맨 위/아래에서 더 움직이지 않음), 스크롤 범위,
      [기간 조회](차량 + 시작~마지막 날짜)와 그 이력 관리(날짜 조회 이력과 따로), [마지막 처리 조회], 차량 구분 색,
      [화면 설정] 단추(색·크기 즉시 적용), 조회 이력 관리(하나 선택하면 나머지 비활성화)
(4) 화면 설정 항목: specs.py 의 '구간 조회 창' 메뉴 항목, settings.py 기본값, 저장/불러오기, ui_screen.py 의 start_tab
(5) 엔진          : 한 구간에 여러 고정값을 주면 고정한 날은 입력값 그대로, 나머지 날이 남은 거리를 나눠 갖는지 확인
실제 엑셀·화면·설정 파일은 건드리지 않는다(임시 폴더와 가짜 창만 사용).
사용:  python test_period_pins.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import ast, contextlib, datetime as dt, io, json, os, shutil, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import settings, pin_period, storage, specs
try:
    import engine as REAL_ENGINE            # 가짜 껍데기를 끼우기 전에 진짜 engine 을 먼저 불러 둔다(없으면 엔진 시험은 건너뜀)
except Exception:
    REAL_ENGINE = None

results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

def recs(*dates, start=1000.0, step=100.0):
    return [{'date': d, 'odo': start + i * step} for i, d in enumerate(dates)]
R1799 = recs('2026-10-01', '2026-10-08', '2026-10-15', '2026-10-22')       # 구간 3개 (100km 씩)
R4474 = recs('2026-10-01', '2026-10-08', '2026-10-15', start=2000.0, step=75.0)
R7777 = recs(*[f'2026-0{m}-01' for m in range(1, 10)])                     # 구간 8개 (일지 폴더 없음: 확인 창 시험용)
tmp = tempfile.mkdtemp()
logs_dir = os.path.join(tmp, 'logs'); os.makedirs(logs_dir)
saved_log = settings.FILES['log_file']
settings.FILES['log_file'] = os.path.join(tmp, 'data', 'log.json')           # 이력 JSON 은 이 임시 폴더에만 쓴다
os.makedirs(os.path.dirname(settings.FILES['log_file']))
PIN_NAMES = [k for k in specs.UI_SPECS if k[3] == '구간 조회 창']
PIN_KEYS = [k[0] for k in PIN_NAMES]
PIN_SAVED = {k: getattr(settings, k) for k in PIN_KEYS}            # 사용자가 settings.py 에 적어 둔 값(크기·색)이 기본값과 달라도 시험이 통과하도록 원래 값을 기억해 둔다
def restore_pin():
    for k, v in PIN_SAVED.items(): setattr(settings, k, v)
    settings.PIN_WINDOW_WIDTH = settings.PIN_WINDOW_HEIGHT = 0                  # 시험 중에는 창 크기를 '자동'으로 두고 시작
restore_pin()

# ---------- 시험용 일지 (10-01 ~ 10-22) ----------
import openpyxl
paths = {}
DEST = {'2026-10-08': ['북구 A동 12', '서구 B동 3-4'], '2026-10-09': ['중구 C동'], '2026-10-10': [], '2026-10-11': ['A', 'B', 'C']}
KM = {'2026-10-08': 20, '2026-10-09': 21.5}
d0 = dt.date(2026, 10, 1)
km_cell = settings.CELL_MAPPING['금일누계']; dest_cell = settings.CELL_MAPPING['목적지_열']
col, row0 = dest_cell[0], int(dest_cell[1:])
for i in range(22):
    d = (d0 + dt.timedelta(days=i)).isoformat()
    wb = openpyxl.Workbook(); ws = wb.active
    if d in KM: ws[km_cell] = KM[d]
    for j, t in enumerate(DEST.get(d, [f'목적지{d[-2:]}'])): ws[f'{col}{row0 + j}'] = t
    if d == '2026-10-11': ws[f'{col}{row0 + 4}'] = '빈 칸 뒤의 값(읽으면 안 됨)'
    fp = os.path.join(logs_dir, f'{d}.xlsx'); wb.save(fp); paths[d] = fp
def fake_collect(folder, car, year):
    return [{'filename': os.path.basename(p), 'date': d, 'path': p} for d, p in paths.items()]
find_folder = lambda c: logs_dir if c in ('1799', '4474') else None

# ---------- (1) 계산 ----------
a = pin_period.find_period(R1799, '2026-10-10')
check('날짜가 속한 구간을 찾음', a and (a[0]['date'], a[1]['date']) == ('2026-10-08', '2026-10-15'))
b = pin_period.find_period(R1799, '2026-10-08')
check('주유일 당일은 다음 구간', b and b[0]['date'] == '2026-10-08')
check('마지막 주유일/첫 기록 이전은 구간 없음', pin_period.find_period(R1799, '2026-10-22') is None and pin_period.find_period(R1799, '2026-09-30') is None)
check('구간 총거리', pin_period.period_distance(*a) == 100)
got = pin_period.period_log_dates('1799', '2026-10-08', '2026-10-15', collect=fake_collect, find_folder=find_folder)
check('구간의 일지 날짜만 모음(시작일 포함, 다음 주유일 제외)', list(got) == [f'2026-10-{d:02d}' for d in range(8, 15)])
try:
    pin_period.period_log_dates('9999', '2026-10-08', '2026-10-15', collect=fake_collect, find_folder=find_folder); ok = False
except LookupError:
    ok = True
check('차량 일지 폴더가 없으면 LookupError', ok)
km, dests = pin_period.read_day_info(paths['2026-10-08'])
check('일지에서 운행거리와 목적지 목록 읽기', km == 20 and dests == DEST['2026-10-08'], str((km, dests)))
check('소수 운행거리는 소수 첫째 자리까지', pin_period.read_day_info(paths['2026-10-09'])[0] == 21.5 and pin_period.read_day_km(paths['2026-10-09']) == 21.5)
km, dests = pin_period.read_day_info(paths['2026-10-11'])
check('목적지는 빈 칸 전까지만 읽음(3개)', km is None and dests == ['A', 'B', 'C'], str(dests))
check('없는 파일은 (None, [])', pin_period.read_day_info(os.path.join(tmp, 'none.xlsx')) == (None, []))
days = ['2026-10-08', '2026-10-09', '2026-10-10', '2026-10-11']
r = pin_period.check_pins(150, days, {'2026-10-08': 30, '2026-10-10': 40})
check('여러 날 고정: 합계/남는 거리/자동 분배 일수', (r['sum'], r['remain'], r['free'], r['errors']) == (70, 80, 2, []))
check('합계가 총거리 초과면 오류', bool(pin_period.check_pins(150, days, {'2026-10-08': 100, '2026-10-09': 60})['errors']))
check('전부 고정했는데 합계가 다르면 오류', bool(pin_period.check_pins(100, days[:2], {days[0]: 30, days[1]: 40})['errors']))
check('전부 고정하고 합계가 같으면 통과', not pin_period.check_pins(100, days[:2], {days[0]: 30, days[1]: 70})['errors'])
check('일지 없는 날짜의 값은 합계에서 제외', pin_period.check_pins(150, days, {'2026-12-31': 999})['sum'] == 0)
check('처리 로그 구간 키 해석', pin_period.split_period_key('2026-10-08_to_2026-10-15') == ('2026-10-08', '2026-10-15') and pin_period.split_period_key('abc') is None)
LOGDATA = {'1799': ['2026-10-01_to_2026-10-08', '2026-10-08_to_2026-10-15'], '4474': ['2026-10-01_to_2026-10-08', '2026-10-08_to_2026-10-15', '엉뚱한키']}
json.dump(LOGDATA, open(settings.FILES['log_file'], 'w', encoding='utf-8'))
check('처리 로그에서 차량별 마지막 처리 구간 1개씩', pin_period.last_periods_from_log(settings.FILES['log_file']) == [('1799', '2026-10-08', '2026-10-15'), ('4474', '2026-10-08', '2026-10-15')])
check('처리 로그가 없거나 깨졌으면 빈 목록', pin_period.last_periods_from_log(os.path.join(tmp, 'x.json')) == [])

# ---------- (2) 이력 저장 ----------
hist_file = storage._period_query_file()
check('조회 이력 파일은 처리 로그와 같은 폴더', os.path.dirname(hist_file) == os.path.dirname(settings.FILES['log_file']) and os.path.basename(hist_file) == storage.PERIOD_QUERY_HISTORY_NAME)
check('이력이 없으면 빈 dict', storage.load_period_query_history() == {})
storage.remember_period_query('1799', '2026-10-10', '2026-10-08', '2026-10-15', when='2026-11-09 09:00')
storage.remember_period_query('1799', '2026-10-03', '2026-10-01', '2026-10-08', when='2026-11-09 10:00')
storage.remember_period_query('4474', '2026-10-10', '2026-10-08', '2026-10-15', when='2026-11-09 08:00')
storage.remember_period_query('1799', '2026-10-10', '2026-10-08', '2026-10-15', when='2026-11-09 11:00')
ent = storage._period_query_entries(storage.load_period_query_history())
check('같은 차량·날짜 재조회는 시각만 갱신(3건), 최근 조회가 위로', len(ent) == 3 and ent[0][:2] == ('1799', '2026-10-10') and ent[0][4] == '2026-11-09 11:00' and ent[-1][0] == '4474', str(ent))
check('이력 삭제는 지운 개수를 돌려주고 파일에 반영', storage._delete_period_query_entries([ent[2]]) == 1 and len(storage._period_query_entries(storage.load_period_query_history())) == 2)
open(hist_file, 'w', encoding='utf-8').write('{깨짐')
check('이력 파일이 깨져 있으면 빈 이력으로 취급', storage.load_period_query_history() == {})
os.remove(hist_file)
# 기간 조회 이력 (구간 조회 이력과 별도 파일)
rng_file = storage._range_query_file()
check('기간 조회 이력 파일은 처리 로그와 같은 폴더, 구간 조회 이력과 다른 파일', os.path.dirname(rng_file) == os.path.dirname(settings.FILES['log_file']) and os.path.basename(rng_file) == storage.RANGE_QUERY_HISTORY_NAME != storage.PERIOD_QUERY_HISTORY_NAME)
check('기간 조회 이력이 없으면 빈 dict', storage.load_range_query_history() == {})
storage.remember_range_query('1799', '2026-10-01', '2026-10-16', when='2026-11-09 09:00')
storage.remember_range_query('1799', '2026-10-05', '2026-10-20', when='2026-11-09 10:00')
storage.remember_range_query('4474', '2026-10-01', '2026-10-16', when='2026-11-09 08:00')
storage.remember_range_query('1799', '2026-10-01', '2026-10-16', when='2026-11-09 11:00')
rent = storage._range_query_entries(storage.load_range_query_history())
check('같은 차량·기간 재조회는 시각만 갱신(3건), 최근 조회가 위로', len(rent) == 3 and rent[0] == ('1799', '2026-10-01', '2026-10-16', '2026-11-09 11:00') and rent[-1][0] == '4474', str(rent))
check('기간 조회 이력 삭제는 지운 개수를 돌려주고 파일에 반영(구간 조회 이력은 그대로)', storage._delete_range_query_entries([rent[2]]) == 1 and len(storage._range_query_entries(storage.load_range_query_history())) == 2 and storage.load_period_query_history() == {})
open(rng_file, 'w', encoding='utf-8').write('{깨짐')
check('기간 조회 이력 파일이 깨져 있으면 빈 이력으로 취급', storage.load_range_query_history() == {})
os.remove(rng_file)
lr_file = storage._last_run_file()
check('마지막 처리 파일은 처리 로그와 같은 폴더', os.path.dirname(lr_file) == os.path.dirname(settings.FILES['log_file']) and os.path.basename(lr_file) == storage.LAST_RUN_NAME)
check('마지막 처리 기록이 없으면 None', storage.load_last_run() is None)
storage.save_last_run([('4474', '2026-10-08', '2026-10-15'), ('1799', '2026-10-08', '2026-10-15'), ('1799', '2026-10-01', '2026-10-08'), ('1799', '2026-10-01', '2026-10-08')], when='2026-11-10 10:20')
lr = storage.load_last_run()
check('마지막 처리 기록: 중복 없이 차량 -> 시작일 순으로 읽힘', lr == {'when': '2026-11-10 10:20', 'items': [('1799', '2026-10-01', '2026-10-08'), ('1799', '2026-10-08', '2026-10-15'), ('4474', '2026-10-08', '2026-10-15')]}, str(lr))
storage.save_last_run([('5555', '2026-10-01', '2026-10-08')], when='2026-11-11 08:00')
check('새 실행의 기록이 이전 기록을 덮어씀(마지막 실행분만 남음)', storage.load_last_run() == {'when': '2026-11-11 08:00', 'items': [('5555', '2026-10-01', '2026-10-08')]})
open(lr_file, 'w', encoding='utf-8').write('{깨짐')
check('마지막 처리 파일이 깨져 있으면 None', storage.load_last_run() is None)
storage.save_last_run([('1799', '2026-10-01', '2026-10-08')], when='2026-11-11 09:00')
storage.remember_period_query('1799', '2026-10-10', '2026-10-08', '2026-10-15', when='2026-11-09 12:00')
storage.remember_range_query('1799', '2026-10-01', '2026-10-16', when='2026-11-09 12:00')
new_log = os.path.join(tmp, 'moved', 'log.json'); old_log = settings.FILES['log_file']
with contextlib.redirect_stdout(io.StringIO()):
    storage._migrate_sidecars(old_log, new_log)
nd = os.path.dirname(new_log)
check('처리 로그 폴더를 바꾸면 조회 이력·기간 조회 이력·마지막 처리 기록도 같은 폴더로 이동', all(os.path.exists(os.path.join(nd, n)) for n in (storage.PERIOD_QUERY_HISTORY_NAME, storage.RANGE_QUERY_HISTORY_NAME, storage.LAST_RUN_NAME)) and not os.path.exists(hist_file) and not os.path.exists(rng_file) and not os.path.exists(lr_file))
with contextlib.redirect_stdout(io.StringIO()):
    storage._migrate_sidecars(new_log, old_log)
check('되돌리면 다시 원래 폴더에서 읽힘', storage.load_last_run()['when'] == '2026-11-11 09:00' and storage.load_period_query_history().get('1799') and storage.load_range_query_history().get('1799'))
os.remove(hist_file); os.remove(rng_file); storage.save_last_run([('4474', '2026-10-08', '2026-10-15'), ('1799', '2026-10-15', '2026-10-22'), ('1799', '2026-10-01', '2026-10-08'), ('1799', '2026-10-08', '2026-10-15')], when='2026-11-10 10:20')

# ---------- (3) 가짜 tkinter ----------
SCRIPTS = []
REQ = {'on': False}                         # True 이면 가짜 위젯이 요청 폭/높이(winfo_reqwidth/height)를 돌려준다 (열 폭 맞춤·창 크기 시험용)
class W:
    def __init__(self, *a, **k):
        self.kw = dict(k); self.children = []; self.text = k.get('text', ''); self.command = k.get('command')
        self._val = ''; self.tv = k.get('textvariable'); self.destroyed = False; self.binds = {}; self.grid_kw = {}
        self.cols = {}; self.rows_cfg = {}; self.item_kw = {}; self.scrolls = []; self.geoms = []; self.pack_kw = {}; self.titles = []
        self.yv = None; self.bb = None; self.vp = None                      # 시험용: 캔버스의 보이는 비율(yview), 내용 영역(bbox), 창 크기
        self.master = a[0] if a and isinstance(a[0], W) else None
        if self.master is not None: self.master.children.append(self)
    def __getattr__(self, n):
        if n.startswith('__'): raise AttributeError(n)
        return lambda *a, **k: None
    def grid(self, **k): self.grid_kw = k
    def pack(self, **k): self.pack_kw = k
    def title(self, t=None): self.titles.append(t)
    def geometry(self, v=None): self.geoms.append(v)
    def columnconfigure(self, c, **k): self.cols.setdefault(c, {}).update(k)
    def rowconfigure(self, r, **k): self.rows_cfg[r] = k
    def itemconfigure(self, i, **k): self.item_kw.update(k)
    def create_window(self, *a, **k): return 1
    def yview_scroll(self, n, unit): self.scrolls.append((n, unit))
    def yview(self, *a): return self.yv
    def bbox(self, *a): return self.bb
    def winfo_width(self): return self.vp[0] if self.vp else None
    def winfo_height(self): return self.vp[1] if self.vp else None
    def winfo_reqwidth(self):
        if not REQ['on']: return None
        return 120 if type(self).__name__ == 'Entry' else 9 * len(self.text) + 14
    def winfo_reqheight(self): return 500 if REQ['on'] else None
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
        self.destroyed = True
        if self.master is not None and self in self.master.children: self.master.children.remove(self)
        for c in list(self.children): c.destroy()
    def wait_window(self, w):
        if SCRIPTS: SCRIPTS.pop(0)(w)
    def shown(self): return self.tv.get() if self.tv is not None else self.text
class SV:
    def __init__(self, *a, value='', **k): self.v = value; self.cbs = []
    def get(self): return self.v
    def set(self, v):
        self.v = v
        for cb in self.cbs: cb()
    def trace_add(self, mode, cb): self.cbs.append(lambda: cb())
def mk(name): return type(name, (W,), {})
tk = types.SimpleNamespace(Toplevel=mk('Toplevel'), Label=mk('Label'), Entry=mk('Entry'), Button=mk('Button'), Frame=mk('Frame'),
                           Canvas=mk('Canvas'), Scrollbar=mk('Scrollbar'), Checkbutton=mk('Checkbutton'), StringVar=SV, BooleanVar=SV)
ttk = types.SimpleNamespace(Combobox=mk('Combobox'))
MSG, YN = [], []
ASK = {'answer': True}
messagebox = types.SimpleNamespace(showwarning=lambda t, m, **k: MSG.append(m), showinfo=lambda *a, **k: None, showerror=lambda t, m, **k: MSG.append(m),
                                   askyesno=lambda t, m, **k: (YN.append(m), ASK['answer'])[1])
class Ev:
    def __init__(self, width=0, delta=0): self.width = width; self.delta = delta
def walk(w):
    for c in w.children:
        yield c
        yield from walk(c)
def find(root, cls, text=None):
    return [x for x in walk(root) if type(x).__name__ == cls and (text is None or x.text == text)]
def button(dlg, text): return find(dlg, 'Button', text)[0]
def inner_of(dlg):
    return [f for f in find(dlg, 'Frame') if f.master is not None and type(f.master).__name__ == 'Canvas'][0]
def canvas_of(dlg): return inner_of(dlg).master
def head_of(dlg):
    return [f for f in find(dlg, 'Frame') if any(l.text == '연번' for l in f.children)][0]
def table_labels(dlg): return [lb for lb in inner_of(dlg).children if type(lb).__name__ == 'Label']
def layout(dlg):
    """표(스크롤되는 부분)를 그리드 행 순서대로 [(종류, 내용)] 로: band(차량 띠) / sub(구간 줄) / gapNN(빈 줄 높이) / data({열: 글자})"""
    inner = inner_of(dlg); rows = {}
    for w in inner.children:
        rows.setdefault(w.grid_kw['row'], []).append(w)
    out = []
    for r in sorted(rows):
        ws = rows[r]
        if len(ws) == 1 and type(ws[0]).__name__ == 'Frame':
            out.append(('gap%d' % ws[0].kw.get('height', 0), None)); continue
        if len(ws) == 1 and ws[0].grid_kw.get('columnspan'):
            t = ws[0].text
            out.append(('band' if t.startswith('차량 ') else 'sub', t)); continue
        out.append(('data', {w.grid_kw['column']: w.shown() for w in ws if type(w).__name__ == 'Label'}))
    return out
def bands(dlg): return [(x.text, x.kw.get('bg'), x.kw.get('fg')) for x in table_labels(dlg) if x.grid_kw.get('columnspan') and x.text.startswith('차량 ')]
def carno_cells(dlg): return [(x.text, x.kw.get('bg')) for x in table_labels(dlg) if x.grid_kw.get('column') == 1 and not x.grid_kw.get('columnspan')]
def data_rows(dlg): return [x[1] for x in layout(dlg) if x[0] == 'data']
def subs_of(dlg): return [x[1][:26] for x in layout(dlg) if x[0] == 'sub']
def new_entries(dlg): return [e for e in inner_of(dlg).children if type(e).__name__ == 'Entry']
def dest_labels(dlg): return [lb for lb in table_labels(dlg) if lb.grid_kw['column'] == 6 and not lb.grid_kw.get('columnspan')]
def top_widgets(dlg):
    cbs = find(dlg, 'Combobox')
    return cbs[0], find(dlg, 'Entry')[0], cbs[1]           # 차량, 날짜, 조회한 구간
def range_widgets(dlg):
    ents = find(dlg, 'Entry')
    return ents[1], ents[2]                                 # 시작 날짜, 마지막 날짜
def info_texts(dlg): return [x.shown() for x in find(dlg, 'Label') if x.tv is not None]

sys.modules['engine'] = types.ModuleType('engine')
import ui_pin
ui_pin._center_on_parent = lambda *a, **k: None
LOOKUPS = []
def _fake_period_log_dates(car, s, e):
    LOOKUPS.append((car, s, e)); return pin_period.period_log_dates(car, s, e, collect=fake_collect, find_folder=find_folder)
ui_pin.period_log_dates = _fake_period_log_dates
mileage = {'1799': {'info': {'name': 'a'}, 'records': R1799}, '4474': {'info': {'name': 'b'}, 'records': R4474}, '7777': {'info': {'name': 'c'}, 'records': R7777}}
YEAR = {'1799': '2026', '4474': '2026', '7777': '2026'}
def query(dlg, car, date):
    c, e, _p = top_widgets(dlg); c.set(car); e.set(date); button(dlg, '조회').command()
def range_query(dlg, car, s, e):
    top_widgets(dlg)[0].set(car); a_, b_ = range_widgets(dlg); a_.set(s); b_.set(e); button(dlg, '기간 조회').command()
class Parent(tk.Toplevel):
    def wait_window(self, dlg):
        if SCRIPTS: SCRIPTS.pop(0)(dlg)
def run(script, existing=None, scripts_after=()):
    SCRIPTS[:] = [script, *scripts_after]; MSG.clear(); YN.clear()
    return ui_pin._ask_period_pins(tk, ttk, messagebox, Parent(), mileage, YEAR, existing or {})
st = {}

check('목적지 줄바꿈 폭 계산: 표 폭 - 나머지 열 폭 - 여백, 최소 200', ui_pin._dest_wraplength(1000, 300) == 676 and ui_pin._dest_wraplength(400, 380) == 200 and ui_pin._dest_wraplength(1600, 480) == 1096)

# ---- 버튼 배치 ----
def s_layout(dlg):
    cb_car, e_date, cb_per = top_widgets(dlg)
    top, rowf, selr = cb_car.master, button(dlg, '기간 조회').master, cb_per.master
    st['lay_top'] = [b.text for b in find(top, 'Button')]
    st['lay_range'] = [b.text for b in find(rowf, 'Button')]
    st['lay_range_order'] = [type(c).__name__ + ':' + (c.text if type(c).__name__ in ('Button', 'Label') else '') for c in rowf.children]
    st['lay_sel'] = [(type(c).__name__, c.text if type(c).__name__ in ('Button', 'Label') else '') for c in selr.children]
    st['lay_sel_pack'] = [c.pack_kw.get('side') for c in selr.children]
    st['lay_rows'] = (top.master is rowf.master, top.pack_kw.get('side'), rowf.pack_kw.get('side'), selr.grid_kw.get('row'), selr.master is dlg)
    st['lay_last_in_top'] = any(b.text == '마지막 처리 조회' for b in find(top, 'Button'))
    button(dlg, '취소').command()
run(s_layout)
check('첫 줄 단추는 [조회][조회 이력 관리] 두 개뿐([마지막 처리 조회]는 이 줄에 없음)', st['lay_top'] == ['조회', '조회 이력 관리'] and not st['lay_last_in_top'], str(st['lay_top']))
check('[기간 조회] 오른쪽 바로 옆에 [기간 조회 이력 관리]가 놓임(둘째 줄)', st['lay_range'] == ['기간 조회', '기간 조회 이력 관리'] and st['lay_range_order'][-2:] == ['Button:기간 조회', 'Button:기간 조회 이력 관리'] and st['lay_rows'][:3] == (True, 'top', 'top'), str((st['lay_range_order'], st['lay_rows'])))
check("[마지막 처리 조회]는 '조회한 구간' 목록 오른쪽 옆에 놓임(조회한 구간 줄: 글자 -> 목록 -> 단추)", st['lay_sel'] == [('Label', '조회한 구간'), ('Combobox', ''), ('Button', '마지막 처리 조회')] and st['lay_sel_pack'] == ['left'] * 3 and st['lay_rows'][3:] == (2, True), str((st['lay_sel'], st['lay_rows'])))

# ---- 일반 [조회] ----
def s_one(dlg):
    hf = head_of(dlg)
    st['head_before'] = [(l.grid_kw['column'], l.text) for l in hf.children]; st['head_ids'] = [id(l) for l in hf.children]
    st['head_info'] = (hf.master is dlg, hf.grid_kw.get('row'), canvas_of(dlg).grid_kw.get('row'), hf.master is not inner_of(dlg))
    query(dlg, '1799', '10-10')
    st['layout'] = layout(dlg)
    inner = inner_of(dlg); cv = canvas_of(dlg)
    st['head_after_ids'] = [id(l) for l in head_of(dlg).children]
    st['ent_cols'] = {e.grid_kw['column'] for e in new_entries(dlg)}
    labs = table_labels(dlg)
    st['head'] = [(lb.kw.get('bg'), lb.kw.get('relief')) for lb in head_of(dlg).children]
    st['body'] = [(lb.grid_kw['column'], lb.kw.get('bg'), lb.kw.get('relief')) for lb in labs if not lb.grid_kw.get('columnspan')]
    st['info'] = info_texts(dlg)
    st['dest_col_weight'] = inner.cols.get(6); st['head_dest_weight'] = head_of(dlg).cols.get(6); st['canvas_sticky'] = cv.grid_kw.get('sticky'); st['dlg_cfg'] = (dlg.cols.get(0), dlg.rows_cfg.get(5))
    st['wrap0'] = {lb.kw.get('wraplength') for lb in dest_labels(dlg)}
    cv.binds['<Configure>'](Ev(1200)); st['item_w'] = cv.item_kw.get('width'); st['wrap1'] = {lb.kw.get('wraplength') for lb in dest_labels(dlg)}
    cv.binds['<Configure>'](Ev(500)); st['wrap_min'] = {lb.kw.get('wraplength') for lb in dest_labels(dlg)}
    cv.binds['<Configure>'](Ev(1200))
    ents = new_entries(dlg); ents[0].set('30'); ents[2].set('40')
    button(dlg, '입력한 값 적용').command()
out = run(s_one)
lay = st['layout']
head = dict(st['head_before'])
check('열 순서: 연번 / 차량번호 / 날짜 / 현재 운행거리 / 고정할 값 / 목적지 수 / 목적지 (차량번호가 연번과 날짜 사이)', [head.get(c) for c in range(7)] == ['연번', '차량번호', '날짜', '현재 운행거리(km)', '고정할 값', '목적지 수', '목적지'], str(head))
check('구간 표시: 차량 띠 -> 구간 줄 -> 날짜 줄들 순서', [k for k, _ in lay[:3]] == ['band', 'sub', 'data'] and lay[0][1] == '차량 1799' and lay[1][1].startswith('구간 2026-10-08 ~ 2026-10-15') and '총거리 100km' in lay[1][1] and '일지 7일' in lay[1][1], str(lay[:2]))
rows = [x[1] for x in lay if x[0] == 'data']
check('날짜 앞에 연번, 연번과 날짜 사이에 차량번호가 각 줄마다 표시됨', [r[0] for r in rows] == [str(i) for i in range(1, 8)] and {r[1] for r in rows} == {'1799'} and rows[0][2] == '2026-10-08' and rows[6][2] == '2026-10-14', str(rows[:2]))
check('날짜마다 목적지 개수와 목적지 내용이 함께 표시됨', rows[0][5] == '2' and rows[0][6] == '북구 A동 12 / 서구 B동 3-4' and rows[1][5] == '1' and rows[1][6] == '중구 C동' and rows[3][5] == '3' and rows[3][6] == 'A / B / C' and rows[2][5] == '0' and rows[2][6] == '-')
check('현재 운행거리도 함께 표시(값 없으면 -)', rows[0][3] == '20' and rows[1][3] == '21.5' and rows[2][3] == '-')
check('고정할 값 칸(입력창)이 현재 운행거리와 목적지 수 사이(4열)에 있음', st['ent_cols'] == {4}, str(st['ent_cols']))
check('단순한 모양: 머리글은 설정한 색, 읽기 전용 칸(운행거리·목적지 수·목적지)은 연회색, 차량번호 칸만 차량 구분색, 나머지는 기본 배경',
      all(h == (settings.PIN_HEAD_BG, 'ridge') for h in st['head']) and {b[1] for b in st['body'] if b[0] in (3, 5, 6)} == {settings.PIN_RO_BG}
      and {b[1] for b in st['body'] if b[0] in (0, 2)} == {None} and {b[1] for b in st['body'] if b[0] == 1} == {settings.PIN_CARNO_BG} and all(b[2] == 'groove' for b in st['body']))
check('창 크기: 목적지 열 가중치 1(머리글 줄·목록 모두), 표 영역·창이 늘어나도록 설정', st['dest_col_weight'] == {'weight': 1} and st['head_dest_weight'] == {'weight': 1} and st['canvas_sticky'] == 'nsew' and st['dlg_cfg'] == ({'weight': 1}, {'weight': 1}), str(st['dest_col_weight']))
check('창 크기: 폭 820 -> 236, 1200 -> 616, 500 -> 최소 200 (표 폭도 창 폭에 맞춤)', st['wrap0'] == {236} and st['wrap1'] == {616} and st['item_w'] == 1200 and st['wrap_min'] == {200}, str((st['wrap0'], st['wrap1'], st['wrap_min'])))
check('구간 안내에 총거리·일지 수·목적지 합계가 표시됨', any('구간 2026-10-08 ~ 2026-10-15' in x and '100km' in x and '7일' in x and '목적지 합계 ' in x for x in st['info']))
check('값을 적은 2개 날짜만 한꺼번에 고정값으로 돌려줌', out == [('1799', '2026-10-08', 30), ('1799', '2026-10-10', 40)], str(out))
check('조회하면 조회 이력에 자동으로 남음', storage.load_period_query_history().get('1799', {}).get('2026-10-10', {}).get('start') == '2026-10-08')
storage_hist_before = storage.load_period_query_history()

# ---- 컬럼명 고정 ----
check('컬럼명(머리글)은 스크롤되는 목록 밖 별도 줄(목록 위)에 있고, 조회하기 전에도 보임', st['head_info'] == (True, 4, 5, True) and len(st['head_before']) == 7, str(st['head_info']))
check('조회로 목록을 다시 그려도 머리글은 그대로(다시 만들지 않음) - 목록을 스크롤해도 그 자리', st['head_ids'] == st['head_after_ids'])
REQ['on'] = True
def s_align(dlg):
    query(dlg, '1799', '10-10')
    hf, inner = head_of(dlg), inner_of(dlg)
    st['al'] = [(hf.cols.get(c, {}).get('minsize'), inner.cols.get(c, {}).get('minsize')) for c in range(6)]
    st['al_need'] = [max([9 * len(h) + 14 for h in [ui_pin._PERIOD_HEADERS[c]]] + [(120 + 8) if c == 4 else 0] + [9 * len(x.shown()) + 14 for x in table_labels(dlg) if not x.grid_kw.get('columnspan') and x.grid_kw['column'] == c]) for c in range(6)]
    st['al_wrap'] = {lb.kw.get('wraplength') for lb in dest_labels(dlg)}
    button(dlg, '취소').command()
run(s_align); REQ['on'] = False
check('머리글 줄과 목록의 열 폭이 같음(열마다 가장 넓은 칸 기준, 입력칸 여백 포함)', all(a == b and a is not None for a, b in st['al']) and [a for a, _ in st['al']] == st['al_need'], str((st['al'], st['al_need'])))
check('목적지 줄바꿈 폭은 맞춘 열 폭 합계를 기준으로 계산', st['al_wrap'] == {max(200, 820 - sum(a for a, _ in st['al']) - 24)}, str(st['al_wrap']))

# ---- 마우스 휠 ----
def s_wheel(dlg):
    cv = canvas_of(dlg); h = dlg.binds.get('<MouseWheel>')
    st['has_dlg_bind'] = h is not None
    st['up'] = (h(Ev(delta=120)), list(cv.scrolls)); cv.scrolls.clear()
    h(Ev(delta=-240)); st['down2'] = list(cv.scrolls); cv.scrolls.clear()
    h(Ev(delta=30)); st['small'] = list(cv.scrolls); cv.scrolls.clear()
    st['zero'] = (h(Ev(delta=0)), list(cv.scrolls))
    c_car, e_date, c_per = top_widgets(dlg)
    st['combo'] = []
    for cb in (c_car, c_per):
        cv.scrolls.clear(); st['combo'].append((cb.binds['<MouseWheel>'](Ev(delta=-120)), list(cv.scrolls)))
    query(dlg, '1799', '10-10')
    st['no_dup'] = [('<MouseWheel>' in e.binds) for e in new_entries(dlg)] + [('<MouseWheel>' in cv.binds), ('<MouseWheel>' in inner_of(dlg).binds)]
    button(dlg, '취소').command()
run(s_wheel)
check('휠: 창(Toplevel)에 묶여 있어 이 창이 선택된 상태에서는 포인터가 어디에 있든 동작', st['has_dlg_bind'])
check('휠을 위로 올리면 위로, 아래로 내리면 아래로 스크롤(칸 수는 회전량에 비례, 최소 1칸), 처리 후 break', st['up'] == ('break', [(-1, 'units')]) and st['down2'] == [(2, 'units')] and st['small'] == [(-1, 'units')] and st['zero'] == ('break', []), str((st['up'], st['down2'], st['small'])))
check('콤보 상자(차량번호·조회한 구간) 위에서도 값이 바뀌지 않고 목록이 스크롤됨', st['combo'] == [('break', [(1, 'units')]), ('break', [(1, 'units')])], str(st['combo']))
check('입력칸·목록 위젯에는 따로 휠을 묶지 않음(이중 스크롤 방지)', not any(st['no_dup']), str(st['no_dup']))

def s_edge(dlg):
    cv = canvas_of(dlg); h = dlg.binds['<MouseWheel>']
    def go(yv, delta):
        cv.yv = yv; cv.scrolls.clear(); r = h(Ev(delta=delta)); return (r, list(cv.scrolls))
    st['edge'] = {'top_up': go((0.0, 0.5), 120), 'top_down': go((0.0, 0.5), -120), 'mid_up': go((0.2, 0.7), 120), 'mid_down': go((0.2, 0.7), -120),
                  'bot_down': go((0.5, 1.0), -120), 'bot_up': go((0.5, 1.0), 120), 'short_up': go((0.0, 1.0), 120), 'short_down': go((0.0, 1.0), -120)}
    inner = inner_of(dlg); cv.vp = (860, 340)
    cv.bb = (0, 0, 800, 200); inner.binds['<Configure>'](Ev()); st['reg_short'] = cv.kw.get('scrollregion')
    cv.bb = (0, 0, 900, 800); inner.binds['<Configure>'](Ev()); st['reg_long'] = cv.kw.get('scrollregion')
    cv.bb = (0, 0, 800, 200); cv.binds['<Configure>'](Ev(860)); st['reg_resize'] = cv.kw.get('scrollregion')
    cv.bb = None; cv.kw.pop('scrollregion', None); inner.binds['<Configure>'](Ev()); st['reg_none'] = cv.kw.get('scrollregion')
    cv.bb = (0, 0, 800, 200)
    query(dlg, '1799', '10-10'); st['reg_show'] = cv.kw.get('scrollregion')
    button(dlg, '취소').command()
run(s_edge)
E = st['edge']
check('맨 위에서 휠을 더 올려도 움직이지 않음(위쪽에 빈 공간이 생기지 않음), 아래로는 정상 스크롤', E['top_up'] == ('break', []) and E['top_down'] == ('break', [(1, 'units')]), str((E['top_up'], E['top_down'])))
check('중간에서는 위·아래 모두 정상 스크롤', E['mid_up'] == ('break', [(-1, 'units')]) and E['mid_down'] == ('break', [(1, 'units')]))
check('맨 아래에서 휠을 더 내려도 움직이지 않고, 위로는 정상 스크롤', E['bot_down'] == ('break', []) and E['bot_up'] == ('break', [(-1, 'units')]), str((E['bot_down'], E['bot_up'])))
check('내용이 창보다 짧으면(전부 보임) 휠을 어느 쪽으로 돌려도 움직이지 않음', E['short_up'] == ('break', []) and E['short_down'] == ('break', []))
check('스크롤 범위: 내용이 짧아도 창 크기(860x340) 이상, 길면 내용 크기 그대로, 창 크기가 바뀌면 다시 계산', st['reg_short'] == (0, 0, 860, 340) and st['reg_long'] == (0, 0, 900, 800) and st['reg_resize'] == (0, 0, 860, 340), str((st['reg_short'], st['reg_long'], st['reg_resize'])))
check('조회로 표를 다시 그릴 때도 스크롤 범위를 다시 잡음 / 내용 영역을 알 수 없으면(None) 건드리지 않음', st['reg_show'] == (0, 0, 860, 340) and st['reg_none'] is None, str((st['reg_show'], st['reg_none'])))

# ---- [기간 조회] ----
def s_range(dlg):
    ents = find(dlg, 'Entry')
    st['rg_enter'] = ('<Return>' in range_widgets(dlg)[0].binds, '<Return>' in range_widgets(dlg)[1].binds)
    LOOKUPS.clear()
    range_query(dlg, '1799', '10-05', '10-16')                       # 구간 3개에 걸침
    st['rg1'] = layout(dlg); st['rg1_info'] = info_texts(dlg); st['rg1_combo'] = (top_widgets(dlg)[2].get(), list(top_widgets(dlg)[2].kw.get('values', [])))
    st['rg1_subs'] = subs_of(dlg); st['rg1_lookups'] = list(LOOKUPS)
    st['rg1_hist'] = storage.load_period_query_history(); st['rg1_rhist'] = storage._range_query_entries(storage.load_range_query_history())
    ents_ = new_entries(dlg); ents_[0].set('10'); ents_[7].set('20')
    range_query(dlg, '1799', '10-08', '10-08')                       # 하루: 그 날이 속한 구간 1개
    st['rg2_subs'] = subs_of(dlg); st['rg2_n'] = len(data_rows(dlg))
    range_query(dlg, '1799', '10-01', '10-07')                       # 첫 구간만
    st['rg3_subs'] = subs_of(dlg)
    range_query(dlg, '1799', '09-01', '10-03')                       # 기록 시작 전부터 -> 첫 구간
    st['rg4_subs'] = subs_of(dlg)
    range_query(dlg, '1799', '10-21', '10-30')                       # 마지막 구간 끝 쪽
    st['rg5_subs'] = subs_of(dlg)
    range_query(dlg, '4474', '10-01', '10-14')                       # 다른 차량도 가능
    st['rg6'] = (subs_of(dlg), [b[0] for b in bands(dlg)])
    range_query(dlg, '1799', '10-05', '10-16')                       # 같은 기간 재조회 -> 이력은 늘지 않고 시각만 갱신
    st['rg_rhist2'] = storage._range_query_entries(storage.load_range_query_history())
    top_widgets(dlg)[2].set('1799  2026-10-08 ~ 2026-10-15'); top_widgets(dlg)[2].binds['<<ComboboxSelected>>'](Ev())
    st['rg_single'] = len(data_rows(dlg))
    top_widgets(dlg)[2].set('기간 1799  2026-10-05 ~ 2026-10-16'); top_widgets(dlg)[2].binds['<<ComboboxSelected>>'](Ev())
    st['rg_back'] = (subs_of(dlg), any('조회 기간 1799 2026-10-05 ~ 2026-10-16' in x for x in info_texts(dlg)), top_widgets(dlg)[2].get())
    allv = [e.get() for e in new_entries(dlg)]; st['rg_kept'] = [allv[0], allv[7]]
    button(dlg, '입력한 값 적용').command()
out = run(s_range)
check('시작/마지막 날짜 칸에서 Enter 를 눌러도 조회됨', st['rg_enter'] == (True, True))
kinds1 = [k for k, _ in st['rg1']]
check('기간 10-05 ~ 10-16 은 걸친 구간 3개를 모두 표시(구간 전체, 같은 차량 하나의 띠 아래 날짜순)', st['rg1_subs'] == ['구간 2026-10-01 ~ 2026-10-08', '구간 2026-10-08 ~ 2026-10-15', '구간 2026-10-15 ~ 2026-10-22'] and kinds1.count('band') == 1 and kinds1.count('data') == 21, str(st['rg1_subs']))
check('기간 조회에서도 연번은 구간마다 1부터 다시 시작하고 구간 사이는 좁은 빈 줄로 구분', [r[0] for r in [x[1] for x in st['rg1'] if x[0] == 'data']] == [str(i) for i in range(1, 8)] * 3 and kinds1.count('gap8') == 2, str(kinds1[:4]))
check('안내 줄에 조회 기간과 구간 수/일지 수가 표시되고, 조회한 구간 목록에 기간 항목이 들어가 선택됨', any('조회 기간 1799 2026-10-05 ~ 2026-10-16' in x and '구간 3개 / 일지 21일' in x for x in st['rg1_info']) and st['rg1_combo'][0] == '기간 1799  2026-10-05 ~ 2026-10-16' and st['rg1_combo'][0] in st['rg1_combo'][1], str(st['rg1_combo']))
check('기간 조회는 필요한 구간의 일지만 읽음(3개 구간)', [(c, s) for c, s, e in st['rg1_lookups']] == [('1799', '2026-10-01'), ('1799', '2026-10-08'), ('1799', '2026-10-15')], str(st['rg1_lookups']))
check('기간 조회는 구간 조회(날짜) 이력에는 남기지 않고, 기간 조회 이력에 따로 남김', st['rg1_hist'] == storage_hist_before and [e[:3] for e in st['rg1_rhist']] == [('1799', '2026-10-05', '2026-10-16')], str((st['rg1_hist'] == storage_hist_before, st['rg1_rhist'])))
check('기간 조회 이력: 서로 다른 기간·차량은 각각 남고, 같은 차량·기간 재조회는 늘지 않음', sorted(e[:3] for e in st['rg_rhist2']) == sorted([('1799', '2026-10-05', '2026-10-16'), ('1799', '2026-10-08', '2026-10-08'), ('1799', '2026-10-01', '2026-10-07'), ('1799', '2026-09-01', '2026-10-03'), ('1799', '2026-10-21', '2026-10-30'), ('4474', '2026-10-01', '2026-10-14')]), str(st['rg_rhist2']))
check('하루만 지정하면(시작=마지막) 그 날이 속한 구간 1개, 주유일 당일은 새 구간', st['rg2_subs'] == ['구간 2026-10-08 ~ 2026-10-15'] and st['rg2_n'] == 7, str(st['rg2_subs']))
check('시작 10-01 ~ 마지막 10-07 은 첫 구간만(다음 주유일 10-08 은 제외)', st['rg3_subs'] == ['구간 2026-10-01 ~ 2026-10-08'], str(st['rg3_subs']))
check('기록 시작 전(09-01)부터 지정해도 걸친 구간만 표시', st['rg4_subs'] == ['구간 2026-10-01 ~ 2026-10-08'], str(st['rg4_subs']))
check('마지막 구간 끝 쪽(10-21 ~ 10-30)은 마지막 구간만', st['rg5_subs'] == ['구간 2026-10-15 ~ 2026-10-22'], str(st['rg5_subs']))
check('다른 차량(4474)도 같은 방식으로 조회', st['rg6'] == (['구간 2026-10-01 ~ 2026-10-08', '구간 2026-10-08 ~ 2026-10-15'], ['차량 4474']), str(st['rg6']))
check('기간 항목을 다시 고르면 같은 표·안내로 돌아오고, 구간 하나만 보기 후에도 입력값 유지', st['rg_single'] == 7 and len(st['rg_back'][0]) == 3 and st['rg_back'][1] and st['rg_back'][2].startswith('기간 1799') and st['rg_kept'] == ['10', '20'], str((st['rg_single'], st['rg_back'], st['rg_kept'])))
check('기간 조회로 본 여러 구간에 입력한 값이 한꺼번에 돌려짐', out == [('1799', '2026-10-01', 10), ('1799', '2026-10-08', 20)], str(out))

def s_range_err(dlg):
    def msg_after(f):
        MSG.clear(); f(); return list(MSG)
    st['e_nocar'] = msg_after(lambda: range_query(dlg, '', '10-01', '10-05'))
    st['e_unk'] = msg_after(lambda: range_query(dlg, '9999', '10-01', '10-05'))
    st['e_fmt'] = msg_after(lambda: range_query(dlg, '1799', 'abc', '10-05'))
    st['e_empty'] = msg_after(lambda: range_query(dlg, '1799', '10-01', ''))
    st['e_rev'] = msg_after(lambda: range_query(dlg, '1799', '10-10', '10-01'))
    st['e_none'] = msg_after(lambda: range_query(dlg, '1799', '10-22', '10-30'))
    st['e_before'] = msg_after(lambda: range_query(dlg, '1799', '2026-01-01', '2026-09-30'))
    st['e_rows'] = len(table_labels(dlg))
    st['e_hist'] = storage.load_range_query_history()
    button(dlg, '취소').command()
os.remove(storage._range_query_file())
run(s_range_err)
check('기간 조회 오류 안내: 차량 미선택 / 없는 차량 / 날짜 형식 / 날짜 비움 / 시작이 마지막보다 늦음', len(st['e_nocar']) == 1 and '차량번호를 먼저' in st['e_nocar'][0] and '9999' in st['e_unk'][0] and len(st['e_fmt']) == 1 and len(st['e_empty']) == 1 and '늦습니다' in st['e_rev'][0], str((st['e_nocar'], st['e_unk'], st['e_rev'])))
check('해당 기간에 구간이 없으면(마지막 주유일 이후/기록 이전) 기록 범위를 알려 주고 표는 비어 있음', all('해당하는 구간이 없습니다' in m[0] and '2026-10-01 ~ 2026-10-22' in m[0] for m in (st['e_none'], st['e_before'])) and st['e_rows'] == 0, str(st['e_none']))
check('조회에 실패한 기간 조회는 기간 조회 이력에 남기지 않음', st['e_hist'] == {}, str(st['e_hist']))

def s_range_many(dlg):
    LOOKUPS.clear(); ASK['answer'] = False
    range_query(dlg, '7777', '2026-01-01', '2026-12-31')
    st['many_no'] = (list(YN), list(LOOKUPS), len(table_labels(dlg)), list(MSG), storage.load_range_query_history())
    ASK['answer'] = True; YN.clear(); MSG.clear()
    range_query(dlg, '7777', '2026-01-01', '2026-12-31')
    st['many_yes'] = (len(YN), len(LOOKUPS), list(MSG), storage.load_range_query_history())
    button(dlg, '취소').command()
run(s_range_many)
check('구간이 7개를 넘으면 먼저 시간이 걸린다고 묻고, [아니오]면 일지를 읽지 않고 이력에도 남기지 않음', len(st['many_no'][0]) == 1 and '구간이 8개' in st['many_no'][0][0] and st['many_no'][1] == [] and st['many_no'][2] == 0 and st['many_no'][4] == {}, str(st['many_no'][0]))
check('[예]면 구간을 읽고(일지 없는 구간은 안내만, 하나도 못 읽었으면 이력에 남기지 않음)', st['many_yes'][0] == 1 and st['many_yes'][1] == 8 and len(st['many_yes'][2]) == 1 and '불러오지 못했습니다' in st['many_yes'][2][0] and st['many_yes'][3] == {}, str(st['many_yes']))

# ---- [기간 조회 이력 관리] ----
os.path.exists(storage._range_query_file()) and os.remove(storage._range_query_file())
storage.remember_range_query('1799', '2026-10-05', '2026-10-16', when='2026-11-09 09:00')
storage.remember_range_query('1799', '2026-10-01', '2026-10-07', when='2026-11-09 10:00')
storage.remember_range_query('4474', '2026-10-01', '2026-10-14', when='2026-11-09 11:00')
def s_rhist(dlg):
    def manage(m):
        boxes = find(m, 'Checkbutton')
        st['rh_title'] = list(m.titles); st['rh_rows'] = [b.text for b in boxes]; st['rh_state0'] = [b.kw.get('state') for b in boxes]
        mc = [c for c in walk(m) if type(c).__name__ == 'Canvas'][0]
        st['rh_wheel'] = (m.binds.get('<MouseWheel>')(Ev(delta=-120)), list(mc.scrolls))
        boxes[1].kw['variable'].set(True); st['rh_state1'] = [b.kw.get('state') for b in boxes]
        boxes[1].kw['variable'].set(False); st['rh_state2'] = [b.kw.get('state') for b in boxes]
        flt = find(m, 'Combobox')[0]; boxes[0].kw['variable'].set(True)
        flt.set('1799'); flt.binds['<<ComboboxSelected>>'](Ev())
        boxes2 = find(m, 'Checkbutton'); st['rh_filter'] = ([b.kw['variable'].get() for b in boxes2], [b.kw.get('state') for b in boxes2], [b.text for b in boxes2])
        flt.set('전체'); flt.binds['<<ComboboxSelected>>'](Ev())
        boxes3 = find(m, 'Checkbutton'); next(b for b in boxes3 if '4474' in b.text).kw['variable'].set(True)
        button(m, '선택 조회').command()
    SCRIPTS.insert(0, manage)
    button(dlg, '기간 조회 이력 관리').command()
    st['rh_fields'] = (top_widgets(dlg)[0].get(), range_widgets(dlg)[0].get(), range_widgets(dlg)[1].get())
    st['rh_shown'] = (subs_of(dlg), [b[0] for b in bands(dlg)], top_widgets(dlg)[2].get())
    st['rh_newhist'] = storage._range_query_entries(storage.load_range_query_history())
    button(dlg, '취소').command()
run(s_rhist)
check('기간 조회 이력 관리 창: 이름·안내가 따로 있고, 기간 조회 이력만(최근 순, 연번) 보임 - 구간 조회(날짜) 이력은 섞이지 않음',
      st['rh_title'] == ['기간 조회 이력 관리'] and len(st['rh_rows']) == 3 and st['rh_rows'][0].startswith(' 1.') and '4474' in st['rh_rows'][0] and '기간 2026-10-01 ~ 2026-10-14' in st['rh_rows'][0] and all('조회일' not in r for r in st['rh_rows']), str(st['rh_rows']))
check('기간 조회 이력 관리 창: 마우스 휠 동작', st['rh_wheel'] == ('break', [(1, 'units')]), str(st['rh_wheel']))
check('기간 조회 이력 관리 창: 하나를 선택하면 나머지 비활성화, 풀면 모두 활성화', st['rh_state0'] == ['normal'] * 3 and st['rh_state1'] == ['disabled', 'normal', 'disabled'] and st['rh_state2'] == ['normal'] * 3, str((st['rh_state1'], st['rh_state2'])))
check('기간 조회 이력 관리 창: 차량 필터를 바꾸면 선택이 풀리고 그 차량 것만 보임', st['rh_filter'][0] == [False, False] and st['rh_filter'][1] == ['normal', 'normal'] and all('1799' in t for t in st['rh_filter'][2]), str(st['rh_filter']))
check('[선택 조회]하면 고른 이력의 차량·시작·마지막 날짜가 입력칸에 채워지고 그 기간이 다시 조회됨', st['rh_fields'] == ('4474', '2026-10-01', '2026-10-14') and st['rh_shown'] == (['구간 2026-10-01 ~ 2026-10-08', '구간 2026-10-08 ~ 2026-10-15'], ['차량 4474'], '기간 4474  2026-10-01 ~ 2026-10-14'), str((st['rh_fields'], st['rh_shown'])))
check('이력에서 다시 조회해도 이력은 늘지 않음(3건 유지)', len(st['rh_newhist']) == 3 and st['rh_newhist'][0][:3] == ('4474', '2026-10-01', '2026-10-14'), str(st['rh_newhist']))
def s_rdelete(dlg):
    def manage(m):
        boxes = find(m, 'Checkbutton')
        next(b for b in boxes if '2026-10-01 ~ 2026-10-07' in b.text).kw['variable'].set(True)
        button(m, '선택 삭제').command()
        st['rd_after'] = [b.text for b in find(m, 'Checkbutton')]; st['rd_state'] = [b.kw.get('state') for b in find(m, 'Checkbutton')]
        button(m, '닫기').command()
    SCRIPTS.insert(0, manage)
    button(dlg, '기간 조회 이력 관리').command(); button(dlg, '취소').command()
before_date_hist = storage.load_period_query_history()
run(s_rdelete)
check('기간 조회 이력 관리 창: 선택한 1건만 확인 후 삭제하고 목록 갱신(남은 항목은 다시 활성), 구간 조회(날짜) 이력은 그대로', len(YN) == 1 and len(st['rd_after']) == 2 and st['rd_state'] == ['normal'] * 2 and {e[:3] for e in storage._range_query_entries(storage.load_range_query_history())} == {('1799', '2026-10-05', '2026-10-16'), ('4474', '2026-10-01', '2026-10-14')} and storage.load_period_query_history() == before_date_hist, str(st['rd_after']))
def s_rempty(dlg):
    def manage(m):
        button(m, '선택 조회').command(); button(m, '닫기').command()
    SCRIPTS.insert(0, manage); button(dlg, '기간 조회 이력 관리').command()
    st['re_fields'] = (top_widgets(dlg)[0].get(), range_widgets(dlg)[0].get()); button(dlg, '취소').command()
run(s_rempty)
check('기간 조회 이력 관리 창: 아무것도 고르지 않고 [선택 조회]하면 안내만 하고 입력칸은 그대로', len(MSG) == 1 and '선택한 항목이 없습니다' in MSG[0] and st['re_fields'] == ('', ''), str((MSG, st['re_fields'])))

# ---- [마지막 처리 조회] ----
def s_last(dlg):
    button(dlg, '마지막 처리 조회').command()
    st['layout'] = layout(dlg); st['info'] = info_texts(dlg)
    st['bands'] = bands(dlg); st['carno'] = carno_cells(dlg)
    st['combo'] = (top_widgets(dlg)[2].get(), list(top_widgets(dlg)[2].kw.get('values', [])))
    st['n_entries'] = len(new_entries(dlg))
    ents = new_entries(dlg)
    ents[0].set('10'); ents[7].set('20')                      # 1799 의 첫 구간(10-01~) 첫날, 두 번째 구간(10-08~) 첫날
    st['summary'] = [x for x in info_texts(dlg) if x.startswith(('고정', '※'))]
    top_widgets(dlg)[2].set('4474  2026-10-08 ~ 2026-10-15'); top_widgets(dlg)[2].binds['<<ComboboxSelected>>'](Ev())
    st['single_rows'] = data_rows(dlg); st['single_band'] = bands(dlg)
    top_widgets(dlg)[2].set('마지막 처리 (전체)'); top_widgets(dlg)[2].binds['<<ComboboxSelected>>'](Ev())
    st['again'] = [r[2] for r in data_rows(dlg)]
    allv = [e.get() for e in new_entries(dlg)]; st['kept'] = [allv[0], allv[7]]
    st['again_info'] = any('마지막 처리 2026-11-10 10:20' in x for x in info_texts(dlg))
    st['last_hist'] = (storage.load_period_query_history(), storage._range_query_entries(storage.load_range_query_history()))
    button(dlg, '입력한 값 적용').command()
before_range_hist = storage._range_query_entries(storage.load_range_query_history())
out = run(s_last)
lay = st['layout']
kinds = [k for k, _ in lay]
band_idx = [i for i, k in enumerate(kinds) if k == 'band']
check('[마지막 처리 조회] 차량별 정렬: 1799 가 먼저, 4474 가 다음(차량 띠 2개)', [lay[i][1] for i in band_idx] == ['차량 1799', '차량 4474'], str([lay[i][1] for i in band_idx]))
subs = [x[1][:26] for x in lay if x[0] == 'sub']
check('같은 차량 안에서는 구간이 날짜순(10-01 -> 10-08 -> 10-15), 4474 는 10-08 구간', subs == ['구간 2026-10-01 ~ 2026-10-08', '구간 2026-10-08 ~ 2026-10-15', '구간 2026-10-15 ~ 2026-10-22', '구간 2026-10-08 ~ 2026-10-15'], str(subs))
rows = [x[1] for x in lay if x[0] == 'data']
seq = [(r[1], r[2]) for r in rows]
check('모든 날짜 줄이 차량 -> 날짜 순으로 정렬됨(28일)', seq == sorted(seq) and len(rows) == 28, str(len(rows)))
check('연번은 구간마다 1부터 다시 시작(1~7 이 4번 반복)', [r[0] for r in rows] == [str(i) for i in range(1, 8)] * 4, str([r[0] for r in rows]))
cnt_ok, last_no, sub_n = True, None, None
for k, v in lay:
    if k == 'sub':
        if last_no is not None: cnt_ok &= (last_no == sub_n)
        sub_n, last_no = v.split('일지 ')[1].split('일')[0], None
    elif k == 'data':
        last_no = v[0]
cnt_ok &= (last_no == sub_n)
check('구간의 마지막 연번 = 그 구간 줄에 적힌 일지 개수(일지 개수를 연번으로 바로 알 수 있음)', cnt_ok)
pat = ''.join({'band': 'B', 'sub': 'S', 'gap16': 'C', 'gap8': 'p', 'data': 'd'}[k] for k in kinds)
check('구분 방식: 차량 사이 넓은 빈 줄(16px)+차량 띠, 같은 차량의 구간 사이 좁은 빈 줄(8px)+구간 줄', pat == 'BS' + 'd' * 7 + 'pS' + 'd' * 7 + 'pS' + 'd' * 7 + 'CBS' + 'd' * 7, pat)
check('차량 구분 색: 첫 차량 띠는 색 1, 다음 차량 띠는 색 2 (번갈아), 글자색은 설정값',
      st['bands'] == [('차량 1799', settings.PIN_CAR_BG, settings.PIN_CAR_FG), ('차량 4474', settings.PIN_CAR_BG2, settings.PIN_CAR_FG)], str(st['bands']))
check('각 줄의 차량번호 칸도 차량마다 색이 달라짐(1799 는 색 1 21줄, 4474 는 색 2 7줄)',
      [c for c in st['carno'] if c[0] == '1799'] == [('1799', settings.PIN_CARNO_BG)] * 21 and [c for c in st['carno'] if c[0] == '4474'] == [('4474', settings.PIN_CARNO_BG2)] * 7, str(st['carno'][:2]))
check('한 차량을 하나만 보면 그 차량도 색 1 부터 시작', st['single_band'] == [('차량 4474', settings.PIN_CAR_BG, settings.PIN_CAR_FG)], str(st['single_band']))
check('안내 줄: 마지막 처리 시각, 차량 2대/구간 4개/일지 28일', any('마지막 처리 2026-11-10 10:20' in x and '차량 2대 / 구간 4개 / 일지 28일' in x for x in st['info']), str([x for x in st['info'] if '마지막' in x]))
check('조회한 구간 목록에 "마지막 처리 (전체)" 가 들어가고 선택된 상태', st['combo'][0] == '마지막 처리 (전체)' and '마지막 처리 (전체)' in st['combo'][1] and st['n_entries'] == 28, str(st['combo']))
check('여러 구간 동시 입력 시 요약: 고정 2일 합계 30km (구간 4개 중 2개 구간에 입력)', any('고정 2일 합계 30km' in x and '구간 4개 중 2개' in x for x in st['summary']), str(st['summary']))
check('구간 하나만 보기로 바꿨다가 "마지막 처리 (전체)" 로 돌아오면 다시 전체가 보이고(안내 포함) 입력값 유지', len(st['single_rows']) == 7 and [r[0] for r in st['single_rows']] == [str(i) for i in range(1, 8)] and {r[1] for r in st['single_rows']} == {'4474'} and len(st['again']) == 28 and st['kept'] == ['10', '20'] and st['again_info'], str((len(st['single_rows']), st['kept'])))
check('마지막 처리 조회로 입력한 값이 한꺼번에 돌려지고, 조회 이력·기간 조회 이력은 모두 늘지 않음', out == [('1799', '2026-10-01', 10), ('1799', '2026-10-08', 20)] and st['last_hist'][0] == storage.load_period_query_history() and st['last_hist'][1] == before_range_hist, str(out))

# ---- 오른쪽 위 [화면 설정] 단추 ----
CALLS_SCREEN = []
def make_fake_screen(changes, ret=True):
    def fake_ask(parent, start_tab=None):
        CALLS_SCREEN.append((parent, start_tab))
        if ret:
            for k, v in changes.items(): setattr(settings, k, v)
        return ret
    mod = types.ModuleType('ui_screen'); mod.ask_screen_options = fake_ask
    sys.modules['ui_screen'] = mod
def s_screen(dlg):
    btn = button(dlg, '화면 설정')
    tb = btn.master
    st['sc_pos'] = (type(tb).__name__, tb.master is dlg, tb.grid_kw.get('row'), tb.grid_kw.get('column'), tb.grid_kw.get('sticky'), btn.pack_kw.get('side'),
                    [l.pack_kw.get('side') for l in tb.children if type(l).__name__ == 'Label'])
    button(dlg, '마지막 처리 조회').command()
    new_entries(dlg)[0].set('10')
    ids0 = [id(x) for x in inner_of(dlg).children]
    make_fake_screen({'PIN_CAR_BG': '#999999'}, ret=False)
    btn.command()
    st['sc_cancel'] = ([id(x) for x in inner_of(dlg).children] == ids0, bands(dlg)[0][1], list(dlg.geoms))
    make_fake_screen({'PIN_CAR_BG': '#112233', 'PIN_CAR_BG2': '#445566', 'PIN_CAR_FG': '#FFFFFF', 'PIN_CARNO_BG': '#AABBCC', 'PIN_CARNO_BG2': '#CCBBAA',
                      'PIN_HEAD_BG': '#010203', 'PIN_HEAD_FG': '#FEFEFE', 'PIN_PERIOD_BG': '#0A0B0C', 'PIN_RO_BG': '#0D0E0F', 'PIN_WINDOW_WIDTH': 1000, 'PIN_WINDOW_HEIGHT': 700})
    btn.command()
    st['sc_call'] = (CALLS_SCREEN[-1][0] is dlg, CALLS_SCREEN[-1][1])
    st['sc_bands'] = bands(dlg); st['sc_carno'] = sorted(set(carno_cells(dlg)))
    st['sc_head'] = {(l.kw.get('bg'), l.kw.get('fg')) for l in head_of(dlg).children}
    st['sc_geo'] = list(dlg.geoms)
    st['sc_ro'] = {lb.kw.get('bg') for lb in table_labels(dlg) if lb.grid_kw.get('column') == 3}
    st['sc_period'] = {lb.kw.get('bg') for lb in table_labels(dlg) if lb.grid_kw.get('columnspan') and lb.text.startswith('구간')}
    st['sc_keep'] = (new_entries(dlg)[0].get(), len(data_rows(dlg)), top_widgets(dlg)[2].get())
    make_fake_screen({'PIN_WINDOW_WIDTH': 0, 'PIN_WINDOW_HEIGHT': 0})
    btn.command(); st['sc_auto'] = list(dlg.geoms)
    REQ['on'] = True
    make_fake_screen({'PIN_WINDOW_WIDTH': 1200, 'PIN_WINDOW_HEIGHT': 0})
    btn.command(); REQ['on'] = False
    st['sc_w_only'] = list(dlg.geoms)
    button(dlg, '취소').command()
run(s_screen)
restore_pin()
check('[화면 설정] 단추는 맨 윗줄 오른쪽(pack right)에, 안내문은 왼쪽에 있음', st['sc_pos'] == ('Frame', True, 0, 0, 'ew', 'right', ['left']), str(st['sc_pos']))
check('[화면 설정] 취소하면 표를 다시 그리지 않고 색·크기 그대로', st['sc_cancel'] == (True, settings.PIN_CAR_BG, []), str(st['sc_cancel']))
check("[화면 설정]은 화면 설정 창을 '구간 조회 창' 메뉴로 열고(start_tab), 부모는 이 창", st['sc_call'] == (True, '구간 조회 창'), str(st['sc_call']))
check('확인하면 차량 띠 색 1/2·글자색, 줄마다 차량번호 칸 색 1/2 가 즉시 바뀜', st['sc_bands'] == [('차량 1799', '#112233', '#FFFFFF'), ('차량 4474', '#445566', '#FFFFFF')] and st['sc_carno'] == [('1799', '#AABBCC'), ('4474', '#CCBBAA')], str((st['sc_bands'], st['sc_carno'])))
check('확인하면 컬럼명 줄·구간 줄·읽기 전용 칸 색도 즉시 바뀜', st['sc_head'] == {('#010203', '#FEFEFE')} and st['sc_period'] == {'#0A0B0C'} and st['sc_ro'] == {'#0D0E0F'}, str((st['sc_head'], st['sc_period'], st['sc_ro'])))
check('확인하면 창 크기가 1000x700 으로 바뀜', st['sc_geo'] == ['1000x700'], str(st['sc_geo']))
check('색·크기를 바꿔도 입력해 둔 값·표 내용·선택한 구간 보기는 그대로', st['sc_keep'] == ('10', 28, '마지막 처리 (전체)'), str(st['sc_keep']))
check('크기를 0/0 으로 되돌리면 자동 크기로 복귀(geometry 빈 문자열)', st['sc_auto'] == ['1000x700', ''], str(st['sc_auto']))
check('가로만 지정하면 세로는 지금 크기를 유지', st['sc_w_only'][-1] == '1200x500', str(st['sc_w_only']))
settings.PIN_WINDOW_WIDTH, settings.PIN_WINDOW_HEIGHT = 1100, 800
box = {}
def s_geo(dlg): box['geo'] = list(dlg.geoms); button(dlg, '취소').command()
run(s_geo)
restore_pin()
check('저장된 창 크기가 있으면 창을 열 때부터 적용', box['geo'] == ['1100x800'], str(box['geo']))
check('크기 설정이 0/0 이면 창 크기를 건드리지 않음(자동)', (lambda: (run(s_geo), box['geo'] == [])[1])())
saved_attr = settings.PIN_CAR_BG; del settings.PIN_CAR_BG
check('settings 에 값이 없어도(예전 settings.py) 코드 기본값으로 동작', ui_pin._pin_cfg('PIN_CAR_BG') == '#BFD3EE' and ui_pin._car_colors(0)[0] == '#BFD3EE' and ui_pin._car_colors(1)[0] == settings.PIN_CAR_BG2)
settings.PIN_CAR_BG = saved_attr
check('차량 순서가 3번째면 다시 색 1 (색 1/2 번갈아)', ui_pin._car_colors(2) == ui_pin._car_colors(0) and ui_pin._car_colors(3) == ui_pin._car_colors(1) and ui_pin._car_colors(0) != ui_pin._car_colors(1))

# ---- (4) 화면 설정 항목 / 저장 / ui_screen ----
check("화면 설정 항목: '구간 조회 창' 메뉴에 크기 2개 + 색상 11개", len(PIN_KEYS) == 13 and PIN_KEYS[:2] == ['PIN_WINDOW_WIDTH', 'PIN_WINDOW_HEIGHT'] and all(k[2] == ('color',) for k in PIN_NAMES[2:]), str(PIN_KEYS))
check('차량번호 구분 색상(차량 띠 색 1/2, 글자색, 줄마다 차량번호 칸 색 1/2)이 항목에 있음', {'PIN_CAR_BG', 'PIN_CAR_BG2', 'PIN_CAR_FG', 'PIN_CARNO_BG', 'PIN_CARNO_BG2'} <= set(PIN_KEYS))
check('항목 이름(키)이 중복되지 않음', len({k[0] for k in specs.UI_SPECS}) == len(specs.UI_SPECS))
check('ui_pin 의 코드 기본값 항목이 화면 설정 항목과 같고, 화면 설정 값 읽기(_ui_get)가 settings 값과 같음', set(ui_pin._PIN_DEFAULTS) == set(PIN_KEYS) and all(getattr(settings, k) == specs._ui_get(k) for k in PIN_KEYS))
check('색 값은 글자 <-> 색 변환이 왕복해도 같음, 크기는 0 이상 정수', all(specs._ui_from_text(kd, specs._ui_to_text(kd, getattr(settings, k))) == getattr(settings, k) for k, _l, kd, _t in PIN_NAMES))
try:
    specs._ui_from_text(('color',), '빨강색아님'); bad = False
except ValueError:
    bad = True
check('잘못된 색 값은 화면 설정에서 오류로 막힘', bad)
os.makedirs(os.path.join(tmp, 'cfg'), exist_ok=True)
saved_cfg = settings.PATH_CONFIG_FILE; settings.PATH_CONFIG_FILE = os.path.join(tmp, 'cfg', settings.PATH_CONFIG_NAME)
specs._UI_DEFAULTS.clear()
with contextlib.redirect_stdout(io.StringIO()):
    storage._init_saved_ui()
    msg = storage._save_ui({'PIN_CAR_BG': '#112233', 'PIN_CAR_BG2': '#445566', 'PIN_WINDOW_WIDTH': 1000})
    settings.PIN_CAR_BG, settings.PIN_CAR_BG2, settings.PIN_WINDOW_WIDTH = PIN_SAVED['PIN_CAR_BG'], PIN_SAVED['PIN_CAR_BG2'], 0
    storage._init_saved_ui()
check('화면 설정에서 바꾼 구간 조회 창 색·크기는 저장되고 다음 실행에 다시 적용됨', (settings.PIN_CAR_BG, settings.PIN_CAR_BG2, settings.PIN_WINDOW_WIDTH) == ('#112233', '#445566', 1000), msg)
restore_pin()
settings.PATH_CONFIG_FILE = saved_cfg
src_screen = open(os.path.join(HERE, 'ui_screen.py'), encoding='utf-8').read()
fn = next(n for n in ast.walk(ast.parse(src_screen)) if isinstance(n, ast.FunctionDef) and n.name == 'ask_screen_options')
check('ui_screen.ask_screen_options 가 start_tab 인자를 받고, 그 메뉴를 먼저 연다', [a.arg for a in fn.args.args] == ['parent', 'start_tab'] and 'nb.select(frames[start_tab])' in ast.get_source_segment(src_screen, fn))
src_pin = open(os.path.join(HERE, 'ui_pin.py'), encoding='utf-8').read()
check("ui_pin 의 화면 설정 메뉴 이름이 specs.py 의 탭 이름과 같음", ui_pin._SCREEN_TAB == '구간 조회 창' and {k[3] for k in PIN_NAMES} == {'구간 조회 창'} and 'start_tab=_SCREEN_TAB' in src_pin)

# ---- 조회 이력 관리(날짜): 하나 고르면 나머지 비활성화 ----
os.remove(lr_file)
def s_fallback(dlg):
    button(dlg, '마지막 처리 조회').command()
    st['fb_layout'] = layout(dlg); st['fb_info'] = info_texts(dlg)
    button(dlg, '취소').command()
run(s_fallback)
fb = st['fb_layout']
check('기록이 없으면 처리 로그의 차량별 마지막 구간으로 대신 표시하고 그 사실을 안내', [x[1] for x in fb if x[0] == 'band'] == ['차량 1799', '차량 4474'] and any('처리 로그의 차량별 마지막 구간' in x for x in st['fb_info']), str([x for x in st['fb_info'] if '마지막' in x]))
os.remove(settings.FILES['log_file'])
def s_none(dlg):
    button(dlg, '마지막 처리 조회').command(); button(dlg, '취소').command()
run(s_none)
check('기록도 처리 로그도 없으면 안내만 하고 표는 비어 있음', len(MSG) == 1 and '기록이 없습니다' in MSG[0], str(MSG))
storage.save_last_run([('9999', '2026-10-01', '2026-10-08'), ('1799', '2026-10-01', '2026-10-08'), ('4474', '2026-12-01', '2026-12-08')], when='2026-11-10 10:20')
def s_part(dlg):
    button(dlg, '마지막 처리 조회').command(); st['part'] = [x[1] for x in layout(dlg) if x[0] == 'band']; button(dlg, '취소').command()
run(s_part)
check('일부 구간을 불러오지 못해도(없는 차량/구간) 나머지는 표시하고 못 불러온 것을 안내', st['part'] == ['차량 1799'] and len(MSG) == 1 and '9999' in MSG[0] and '4474' in MSG[0], str((st['part'], MSG)))

os.remove(storage._period_query_file()) if os.path.exists(storage._period_query_file()) else None
storage.remember_period_query('1799', '2026-10-10', '2026-10-08', '2026-10-15', when='2026-11-09 09:00')
storage.remember_period_query('1799', '2026-10-03', '2026-10-01', '2026-10-08', when='2026-11-09 10:00'); storage.remember_period_query('4474', '2026-10-12', '2026-10-08', '2026-10-15', when='2026-11-09 11:00')
def s_manage(dlg):
    def manage(m):
        boxes = find(m, 'Checkbutton')
        st['rows'] = [b.text for b in boxes]; st['m_title'] = list(m.titles)
        st['state0'] = [b.kw.get('state') for b in boxes]
        mc = [c for c in walk(m) if type(c).__name__ == 'Canvas'][0]
        st['m_wheel'] = (m.binds.get('<MouseWheel>')(Ev(delta=-120)), list(mc.scrolls), find(m, 'Combobox')[0].binds.get('<MouseWheel>') is not None)
        mc.scrolls.clear(); mc.yv = (0.0, 0.5); st['m_top'] = (m.binds['<MouseWheel>'](Ev(delta=120)), list(mc.scrolls))
        mc.yv = (0.0, 1.0); st['m_short'] = (m.binds['<MouseWheel>'](Ev(delta=-120)), list(mc.scrolls)); mc.yv = None
        mc.vp = (520, 260); mc.bb = (0, 0, 400, 60); mc.binds['<Configure>'](Ev(520)); st['m_region'] = mc.kw.get('scrollregion')
        boxes[1].kw['variable'].set(True)                                              # 두 번째 이력 하나를 선택
        st['state1'] = [b.kw.get('state') for b in boxes]
        boxes[1].kw['variable'].set(False)                                             # 선택을 풀면 다시 모두 활성화
        st['state2'] = [b.kw.get('state') for b in boxes]
        boxes[0].kw['variable'].set(True)
        flt = find(m, 'Combobox')[0]
        flt.set('1799'); flt.binds['<<ComboboxSelected>>'](Ev())                       # 필터를 바꾸면 선택이 풀림
        boxes2 = find(m, 'Checkbutton')
        st['after_filter'] = ([b.kw['variable'].get() for b in boxes2], [b.kw.get('state') for b in boxes2])
        boxes2[0].kw['variable'].set(True)
        st['state3'] = [b.kw.get('state') for b in boxes2]
        button(m, '선택 조회').command()
    SCRIPTS.insert(0, manage)
    button(dlg, '조회 이력 관리').command()
    st['hist_loaded'] = list(top_widgets(dlg)[2].kw.get('values', []))
    button(dlg, '취소').command()
out = run(s_manage)
check('조회 이력 관리 창(날짜): 이름이 따로 있고, 처음에는 모두 선택 가능, 최근 조회가 위·연번 표시, 기간 조회 이력은 섞이지 않음', st['m_title'] == ['구간 조회 이력 관리'] and st['state0'] == ['normal'] * 3 and st['rows'][0].startswith(' 1.') and '4474' in st['rows'][0] and all('조회일' in r for r in st['rows']), str((st['m_title'], st['rows'])))
check('조회 이력 관리 창: 마우스 휠도 창이 선택된 상태에서는 어디서든 목록 스크롤(콤보 위 포함)', st['m_wheel'] == ('break', [(1, 'units')], True), str(st['m_wheel']))
check('조회 이력 관리 창: 맨 위에서 더 올리거나 내용이 짧으면 움직이지 않고, 스크롤 범위는 창 크기 이상', st['m_top'] == ('break', []) and st['m_short'] == ('break', []) and st['m_region'] == (0, 0, 520, 260), str((st['m_top'], st['m_short'], st['m_region'])))
check('조회 이력 관리 창: 하나를 선택하면 나머지는 비활성화(disabled), 선택한 것만 활성', st['state1'] == ['disabled', 'normal', 'disabled'], str(st['state1']))
check('조회 이력 관리 창: 선택을 풀면 모두 다시 활성화', st['state2'] == ['normal'] * 3, str(st['state2']))
check('조회 이력 관리 창: 차량 필터를 바꾸면 선택이 모두 풀리고 다시 고를 수 있음', st['after_filter'] == ([False, False], ['normal', 'normal']), str(st['after_filter']))
check('조회 이력 관리 창: 필터된 목록에서도 하나 선택하면 나머지 비활성화', st['state3'] == ['normal', 'disabled'], str(st['state3']))
check('조회 이력 관리 창: [선택 조회]는 선택한 1건만 다시 조회', len(st['hist_loaded']) == 1, str(st['hist_loaded']))

def s_delete(dlg):
    def manage(m):
        boxes = find(m, 'Checkbutton')
        next(b for b in boxes if '2026-10-10' in b.text).kw['variable'].set(True)
        button(m, '선택 삭제').command()
        st['after'] = [b.text for b in find(m, 'Checkbutton')]; st['after_state'] = [b.kw.get('state') for b in find(m, 'Checkbutton')]
        button(m, '닫기').command()
    SCRIPTS.insert(0, manage)
    button(dlg, '조회 이력 관리').command(); button(dlg, '취소').command()
before_r = storage.load_range_query_history()
run(s_delete)
left = storage._period_query_entries(storage.load_period_query_history())
check('조회 이력 관리 창: 선택한 1건만 확인 후 삭제하고 목록 갱신(남은 항목은 다시 활성), 기간 조회 이력은 그대로', len(YN) == 1 and len(st['after']) == 2 and st['after_state'] == ['normal', 'normal'] and {(e[0], e[1]) for e in left} == {('4474', '2026-10-12'), ('1799', '2026-10-03')} and storage.load_range_query_history() == before_r, str(left))
def s_empty(dlg):
    def manage(m):
        button(m, '선택 조회').command(); button(m, '닫기').command()
    SCRIPTS.insert(0, manage); button(dlg, '조회 이력 관리').command(); button(dlg, '취소').command()
run(s_empty)
check('조회 이력 관리 창: 아무것도 선택하지 않고 [선택 조회]하면 안내', len(MSG) == 1 and '선택한 항목이 없습니다' in MSG[0], str(MSG))

# ---- 오류 안내 / 미리 채움 ----
def s_bad(dlg):
    query(dlg, '9999', '10-09'); query(dlg, '1799', '10-22'); query(dlg, '1799', 'abc')
    button(dlg, '입력한 값 적용').command()
before = storage.load_period_query_history()
run(s_bad)
check('없는 차량/구간 밖 날짜/날짜 오류/값 없음은 안내만 하고 이력에 남기지 않음', len(MSG) == 4 and "'고정할 값' 칸" in MSG[-1] and storage.load_period_query_history() == before, str(MSG))
def s_pre(dlg):
    query(dlg, '1799', '10-09')
    st['pre'] = [e.get() for e in new_entries(dlg)][:2]
    button(dlg, '입력한 값 적용').command()
out = run(s_pre, existing={('1799', '2026-10-09'): '25'})
check('입력 창에 이미 있던 같은 날 값은 미리 채워 주고 그대로 돌려줌', st['pre'] == ['', '25'] and out == [('1799', '2026-10-09', 25)], str((st['pre'], out)))

# ---------- (3-2) 메인 입력 창에 합쳐 넣기 ----------
fake_tk = types.ModuleType('tkinter'); fake_tk.__dict__.update(vars(tk))
fake_ttk = types.ModuleType('tkinter.ttk'); fake_ttk.Combobox = ttk.Combobox
fake_mb = types.ModuleType('tkinter.messagebox'); fake_mb.__dict__.update(vars(messagebox))
fake_tk.ttk, fake_tk.messagebox = fake_ttk, fake_mb
sys.modules.update({'tkinter': fake_tk, 'tkinter.ttk': fake_ttk, 'tkinter.messagebox': fake_mb})
def run_main(picks, preset=None):
    ui_pin._ask_period_pins = lambda *a, **k: picks
    class P(tk.Toplevel):
        def wait_window(self, win):
            if preset:
                cb = find(win, 'Combobox')[0]; ents = [e for e in find(win, 'Entry')]
                cb.set(preset[0]); ents[0].set(preset[1]); ents[1].set(str(preset[2]))
            button(win, '구간 조회로 입력').command(); button(win, '실행').command()
    return ui_pin.ask_pinned_values(mileage, ask_first=False, parent=P())
with contextlib.redirect_stdout(io.StringIO()):
    out = run_main([('1799', '2026-10-08', 30), ('1799', '2026-10-10', 40)])
check('메인 입력 창: 구간 조회 결과 2건이 한꺼번에 고정값으로 들어감', out == {'1799': {'2026-10-08': 30, '2026-10-10': 40}}, str(out))
with contextlib.redirect_stdout(io.StringIO()):
    out = run_main([('1799', '2026-10-10', 40)], preset=('1799', '10-10', 5))
check('메인 입력 창: 같은 차량·날짜 줄은 중복 없이 값만 바뀜', out == {'1799': {'2026-10-10': 40}}, str(out))

# ---------- (5) 엔진 ----------
engine = REAL_ENGINE
if engine is not None and hasattr(engine, 'distribute_distance'):
    def _even(files, total, rng=None):
        for i, tf in enumerate(files):
            tf['운행거리'] = int(total) // len(files) + (1 if i < int(total) % len(files) else 0)
        return True
    engine._distribute_core = _even
    tfs = [{'date': f'2026-10-{d:02d}', 'filename': f'{d}.xlsx'} for d in range(8, 12)]
    with contextlib.redirect_stdout(io.StringIO()):
        ok = engine.distribute_distance(tfs, 150, None, {'2026-10-08': 30, '2026-10-10': 40})
    km_ = {t_['date']: t_['운행거리'] for t_ in tfs}
    check('엔진: 한 구간의 고정 2일은 입력값 그대로, 나머지 2일이 남은 80km를 나눠 가짐',
          ok and km_['2026-10-08'] == 30 and km_['2026-10-10'] == 40 and km_['2026-10-09'] + km_['2026-10-11'] == 80 and sum(km_.values()) == 150, str(km_))
    with contextlib.redirect_stdout(io.StringIO()):
        bad = engine.distribute_distance([dict(x) for x in tfs], 150, None, {'2026-10-08': 100, '2026-10-09': 60})
    check('엔진: 고정값 합계가 총거리를 넘으면 실패로 처리', bad is False)
else:
    print('안내 | engine.py 를 불러오지 못해(pandas 없음 등) 엔진 시험은 건너뜁니다.')

for k, v in PIN_SAVED.items(): setattr(settings, k, v)
settings.FILES['log_file'] = saved_log
shutil.rmtree(tmp, ignore_errors=True)
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
sys.exit(0 if all(results) else 1)
