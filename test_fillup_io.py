# -*- coding: utf-8 -*-
"""test_fillup_io.py - [주유기록]의 엑셀 기록 계획·쓰기 시험 (fillup_io.py): ODO 기록 + 운행거리 계산·기록 + 평균 점검 + 속도(엑셀 재사용)
실제 엑셀(COM) 대신 openpyxl 로 만든 임시 운행거리 파일과, 엑셀 COM 과 같은 모양의 가짜 객체를 쓴다. 기록한 뒤에는 실제 프로그램이 파일을 읽는 함수
(engine.parse_mileage_data, pandas)로 다시 읽어 "프로그램이 읽을 수 있는 모양으로 기록됐는지"까지 확인한다. (실제 엑셀·실제 파일은 건드리지 않음)
사용:  python test_fillup_io.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import os, shutil, sys, tempfile, time, types
from datetime import date, datetime

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import openpyxl
import settings, fillup_io
from engine import parse_mileage_data
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

TMP = tempfile.mkdtemp()
D = date

def make_book(path, with_dist=True):
    """운행거리 파일 모양: 날짜 열 + 차량마다 (ODO, 비고) / 3행 차량번호·1회 급유량 / 5행부터 날짜·ODO / 맨 아래 합계 줄
    with_dist=True 이면 1799 의 비고 칸에 이 프로그램이 계산해 쓴 운행거리(= ODO 차이)가 이미 들어 있다."""
    wb = openpyxl.Workbook(); ws = wb.active
    ws['B1'], ws['D1'] = '덤프', '살수'
    ws['A3'], ws['B3'], ws['C3'], ws['D3'], ws['E3'] = '차량번호', '1799', 50, '4474', 80
    ws['A4'], ws['B4'], ws['C4'], ws['D4'], ws['E4'] = '날짜', 'ODO', '비고', 'ODO', '비고'
    rows = [(date(2026, 9, 1), 10000, '운행시작', 5000), (date(2026, 9, 15), 10400, 400 if with_dist else None, None),
            (date(2026, 10, 1), 10900, 500 if with_dist else None, 5600), (date(2026, 10, 14), 11300, 400 if with_dist else None, None)]
    for i, (d, o1, note, o2) in enumerate(rows):
        r = 5 + i
        ws.cell(r, 1, datetime(d.year, d.month, d.day)).number_format = 'yyyy-mm-dd'
        ws.cell(r, 2, o1).number_format = '#,##0'
        if note is not None: ws.cell(r, 3, note).number_format = '#,##0'
        if o2 is not None: ws.cell(r, 4, o2).number_format = '#,##0'
    ws['A9'] = '합계(예시)'
    wb.save(path)

class OpenpyxlSheet:
    """fillup_io 가 쓰는 시트 모양을 openpyxl 로 흉내 낸 것 (시험용)"""
    def __init__(self, ws): self.ws = ws
    def grid(self): return [[c for c in row] for row in self.ws.iter_rows(values_only=True)]
    def set_value(self, r, c, v): self.ws.cell(r, c).value = v
    def insert_row(self, r): self.ws.insert_rows(r)
    def get_number_format(self, r, c): return self.ws.cell(r, c).number_format
    def set_number_format(self, r, c, fmt): self.ws.cell(r, c).number_format = fmt

def grid_of(path): return OpenpyxlSheet(openpyxl.load_workbook(path).active).grid()
def recs(path, car): return [(r['date'], r['odo']) for r in parse_mileage_data(path)[car]['records']]
def cell(path, ref): return openpyxl.load_workbook(path).active[ref].value
def fmt_of(path, ref): return openpyxl.load_workbook(path).active[ref].number_format
def write_with(path, car, d, odo):
    wb = openpyxl.load_workbook(path); ws = OpenpyxlSheet(wb.active)
    plan = fillup_io.make_plan(ws.grid(), car, d, odo); assert not plan['errors'], plan['errors']
    fillup_io.apply_plan(ws, plan); wb.save(path); return plan

# ===== 0) 평균 운행거리·오타 점검 =====
pts = [(D(2026, 9, 1), 10000), (D(2026, 9, 15), 10400), (D(2026, 10, 1), 10900), (D(2026, 10, 14), 11300)]
avg, ds = fillup_io.recent_average(pts, D(2026, 10, 20))
check("최근 평균 운행거리: 기록 사이 거리 400·500·400 의 평균 433", ds == [400, 500, 400] and round(avg) == 433, str((avg, ds)))
check("평균은 입력한 날짜 이전 기록만 사용(10-05 로 입력하면 400·500 만)", fillup_io.recent_average(pts, D(2026, 10, 5))[1] == [400, 500])
check("평균에 쓰는 구간 수 제한(FILLUP_AVG_COUNT): 2 로 하면 최근 두 구간(500·400)", (setattr(settings, 'FILLUP_AVG_COUNT', 2), fillup_io.recent_average(pts, D(2026, 10, 20))[1])[1] == [500, 400] and (setattr(settings, 'FILLUP_AVG_COUNT', 5), True)[1])
check("0 이하 차이(같은 ODO 등)는 평균에서 제외, 기록이 1건뿐이면 평균 없음", fillup_io.recent_average([(D(2026, 1, 1), 5), (D(2026, 1, 2), 5), (D(2026, 1, 3), 105)], D(2026, 2, 1))[1] == [100] and fillup_io.recent_average([(D(2026, 1, 1), 5)], D(2026, 2, 1)) == (None, []))
check("평균과 비교: 2.5배 -> high / 0.1배 -> low / 1.0배 -> ok / 평균 없음 -> None", [fillup_io.distance_status(x, 433) for x in (1100, 40, 430)] == ['high', 'low', 'ok'] and fillup_io.distance_status(100, None) is None)
check("경고 문구에 이번 값·평균·배수와 오타 확인 안내", all(s in fillup_io.distance_warning(1100, 433, 3) for s in ('1,100', '433', '2.5배', '오타')) and fillup_io.distance_warning(430, 433, 3) is None)

# ===== 1) 기록 계획 =====
base = os.path.join(TMP, 'base.xlsx'); make_book(base); G = grid_of(base)
p = fillup_io.make_plan(G, '1799', D(2026, 10, 20), 11700)
check("새 날짜: 새 줄 9행·B열, 이전 기록 대비 400km, 운행거리는 같은 차량의 비고 열(C, 3열)에 기록 계획, 평균(433)과 구간 수 3",
      p['action'] == 'insert' and p['row'] == 9 and p['odo_col'] == 2 and p['delta'] == 400 and p['dist_col'] == 3 and p['dist'] == 400 and p['dist_action'] == 'write' and round(p['avg']) == 433 and p['avg_n'] == 3 and not p['errors'] and not p['warnings'], str(p))
p = fillup_io.make_plan(G, '1799', D(2026, 10, 20), 12400)
check("운행거리가 평균의 2.5배이면 경고(오타 의심)가 확인 창 주의에 들어감", any('2.5배' in w and '오타' in w for w in p['warnings']) and not p['errors'], str(p['warnings']))
check("운행거리가 평균의 0.1배이면 경고(너무 작음)", any('작습니다' in w for w in fillup_io.make_plan(G, '1799', D(2026, 10, 20), 11350)['warnings']))
p = fillup_io.make_plan(G, '4474', D(2026, 10, 14), 5900)
check("같은 날짜 줄(8행)의 빈 ODO 칸에 기록 + 운행거리(300)는 E열(5열) 8행", p['action'] == 'fill' and p['row'] == 8 and p['odo_col'] == 4 and p['dist_col'] == 5 and p['dist'] == 300 and p['dist_action'] == 'write', str(p))
G2 = [list(r) for r in G]; G2[7][4] = '점검'
p = fillup_io.make_plan(G2, '4474', D(2026, 10, 14), 5900)
check("운행거리 칸(비고)에 이미 다른 내용이 있으면 덮어쓰지 않고 건너뜀 + 참고 안내(ODO 는 기록)", p['dist_action'] == 'skip' and any("'점검'" in n for n in p['notes']) and p['action'] == 'fill' and '건너뜀' in fillup_io.plan_text(p), str(p['notes']))
p = fillup_io.make_plan(G, '1799', D(2026, 9, 20), 10700)
check("중간 날짜 삽입: 새 줄 7행, 운행거리 300(10700-10400), 다음 기록(10-01)의 운행거리 칸(500=계산값)은 200 으로 고침 예정", p['row'] == 7 and p['dist'] == 300 and p['next_fix'] == {'row': 7, 'value': 200, 'old': 500} and not p['errors'], str(p['next_fix']))
G3 = [list(r) for r in G]; G3[6][2] = 480
p = fillup_io.make_plan(G3, '1799', D(2026, 9, 20), 10700)
check("다음 기록의 운행거리 칸이 계산값과 다르면(사람이 적은 값) 그대로 두고 참고 안내", p['next_fix'] is None and any('그대로 둡니다' in n for n in p['notes']))
G4 = [list(r) for r in G]; G4[6][2] = None
check("다음 기록의 운행거리 칸이 비어 있으면(예전부터 안 적던 줄) 새로 만들지 않음", fillup_io.make_plan(G4, '1799', D(2026, 9, 20), 10700)['next_fix'] is None)
p = fillup_io.make_plan(G, '1799', D(2026, 10, 1), 10950)
check("덮어쓰기: 같은 줄 운행거리(500=계산값)는 550 으로 새로 쓰고, 다음 기록(10-14)의 운행거리도 350 으로 고침", p['action'] == 'overwrite' and p['dist'] == 550 and p['dist_action'] == 'write' and p['next_fix'] and p['next_fix']['value'] == 350, str(p['next_fix']))
p = fillup_io.make_plan(G, '4474', D(2026, 8, 1), 4000)
check("가장 처음 기록(이전 기록 없음): 운행거리는 기록하지 않고 참고 안내", p['dist'] is None and p['dist_action'] is None and any('이전 기록이 없어' in n for n in p['notes']) and p['next'] is not None)
settings.FILLUP_WRITE_DISTANCE = False
p = fillup_io.make_plan(G, '1799', D(2026, 10, 20), 11700)
check("FILLUP_WRITE_DISTANCE=False 이면 운행거리 칸 관련 계획이 없음(ODO 만 기록)", p['dist_col'] is None and p['dist'] is None and p['next_fix'] is None)
settings.FILLUP_WRITE_DISTANCE = True
settings.FILLUP_DISTANCE_COL_OFFSET = 2
check("운행거리 열 간격이 차량 한 대의 열 범위를 벗어나면(다음 차량 ODO 열) 기록 불가 오류", any('FILLUP_DISTANCE_COL_OFFSET' in e for e in fillup_io.make_plan(G, '1799', D(2026, 10, 20), 11700)['errors']))
settings.FILLUP_DISTANCE_COL_OFFSET = 1
settings.FILLUP_DISTANCE_TEXT = '운행 {km}km'
p = fillup_io.make_plan(G, '1799', D(2026, 10, 20), 11700)
check("FILLUP_DISTANCE_TEXT 를 쓰면 글자('운행 400km')로 기록하고, 확인 문구도 그 글자", fillup_io._dist_value(p['dist']) == '운행 400km' and '운행 400km' in fillup_io.plan_text(p))
settings.FILLUP_DISTANCE_TEXT = ''
txt = fillup_io.plan_text(fillup_io.make_plan(G, '1799', D(2026, 10, 20), 11700))
check("확인 창 문구: 차량·날짜·ODO·기록 위치·이전 기록·이번 운행거리(평균)·운행거리 기록 칸이 모두 나옴", all(s in txt for s in ('1799', '2026-10-20', '11,700', '9행', 'B열', '2026-10-14', '이번 운행거리: 400 km', '최근 3구간 평균 433 km', '운행거리 기록: C9 칸에 400')), txt)
check("같은 날짜·같은 ODO 는 'same' 이고 운행거리도 쓰지 않음", fillup_io.make_plan(G, '1799', D(2026, 10, 14), 11300)['action'] == 'same' and fillup_io.make_plan(G, '1799', D(2026, 10, 14), 11300)['dist_action'] is None)
check("이전 기록 이하 / 다음 기록 이상 ODO 는 오류(운행거리 계산 안 함), 없는 차량번호도 오류", bool(fillup_io.make_plan(G, '1799', D(2026, 10, 20), 11300)['errors']) and bool(fillup_io.make_plan(G, '1799', D(2026, 9, 20), 10950)['errors']) and fillup_io.make_plan(G, '1799', D(2026, 10, 20), 100)['dist'] is None and 'XXXX' in fillup_io.make_plan(G, 'XXXX', D(2026, 10, 20), 1)['errors'][0])
check("열 글자 변환·칸 값 해석", [fillup_io.col_letter(i) for i in (1, 2, 26, 27)] == ['A', 'B', 'Z', 'AA'] and fillup_io.cell_to_date(46000.0) == D(2025, 12, 9) and fillup_io.cell_to_text(1799.0) == '1799' and fillup_io.cell_to_number('12,345') == 12345.0)

# ===== 2) 시트에 쓰고 프로그램이 읽는 방식으로 다시 읽기 (openpyxl 시트) =====
f = os.path.join(TMP, 'a.xlsx'); shutil.copy(base, f); before1799 = recs(f, '1799'); before4474 = recs(f, '4474')
write_with(f, '1799', D(2026, 10, 20), 11700)
check("새 줄 삽입: 프로그램이 읽으면 1799 에 새 기록(2026-10-20, 11700)이 순서대로 들어 있고 다른 기록·차량은 그대로", recs(f, '1799') == before1799 + [('2026-10-20', 11700.0)] and recs(f, '4474') == before4474, str(recs(f, '1799')))
check("새 줄의 운행거리: C9 = 400, 서식은 위 줄(#,##0)을 따라 함, 날짜·ODO 서식도 복사", cell(f, 'C9') == 400 and fmt_of(f, 'C9') == '#,##0' and fmt_of(f, 'A9') == 'yyyy-mm-dd' and fmt_of(f, 'B9') == '#,##0')
check("기존 줄의 운행거리(비고)와 '운행시작' 표시는 그대로, 합계 줄은 한 칸 아래(10행)로 밀림", cell(f, 'C5') == '운행시작' and cell(f, 'C6') == 400 and cell(f, 'C7') == 500 and cell(f, 'C8') == 400 and cell(f, 'A10') == '합계(예시)')
check("'운행시작' 표시를 프로그램이 그대로 인식(is_start_marker)", parse_mileage_data(f)['1799']['records'][0]['is_start_marker'] is True)
f = os.path.join(TMP, 'b.xlsx'); shutil.copy(base, f)
write_with(f, '1799', D(2026, 9, 20), 10700)
check("중간 날짜 삽입: 새 줄(7행) 운행거리 300, 밀려난 다음 기록(8행, 10-01)의 운행거리는 200 으로 갱신, 그 아래 줄 값은 그대로", cell(f, 'C7') == 300 and cell(f, 'C8') == 200 and cell(f, 'C9') == 400 and cell(f, 'B8') == 10900, str([cell(f, f'C{r}') for r in range(5, 11)]))
f = os.path.join(TMP, 'c.xlsx'); shutil.copy(base, f)
write_with(f, '1799', D(2026, 10, 1), 10950)
check("덮어쓰기: 10-01 ODO 10950, 운행거리 550, 다음 기록(10-14)의 운행거리 350 (7행·8행)", cell(f, 'B7') == 10950 and cell(f, 'C7') == 550 and cell(f, 'C8') == 350 and len(recs(f, '1799')) == len(before1799))
f = os.path.join(TMP, 'd.xlsx'); shutil.copy(base, f)
write_with(f, '4474', D(2026, 10, 14), 5900)
check("같은 날짜 줄의 빈 칸: 4474 ODO 5900(D8), 운행거리 300(E8), 줄 수 그대로", cell(f, 'D8') == 5900 and cell(f, 'E8') == 300 and len(grid_of(f)) == len(G))
f = os.path.join(TMP, 'e.xlsx'); wb = openpyxl.Workbook(); ws = wb.active
ws['B1'], ws['A2'] = '덤프', '구분'; ws['B3'], ws['C3'], ws['A3'] = '1799', 50, '차량번호'; ws['A4'], ws['B4'] = '날짜', 'ODO'; wb.save(f)
write_with(f, '1799', D(2026, 10, 5), 1234.5)
check("날짜 줄이 하나도 없는 파일에 첫 기록: ODO 만 기록(운행거리 없음), 소수 ODO 가능", recs(f, '1799') == [('2026-10-05', 1234.5)] and cell(f, 'C5') is None)
f = os.path.join(TMP, 'g.xlsx'); make_book(f, with_dist=False)
write_with(f, '1799', D(2026, 10, 20), 11700)
check("예전 줄에 운행거리를 안 적어 둔 파일: 새 줄에만 운행거리를 적고 예전 줄은 건드리지 않음", cell(f, 'C9') == 400 and cell(f, 'C6') is None and cell(f, 'C7') is None)

# ===== 3) 파일 직접 읽기(read_grid) =====
t0 = time.monotonic(); gr = fillup_io.read_grid(base); t_read = time.monotonic() - t0
check("read_grid(): 엑셀 없이 파일에서 바로 읽음 - 칸 값이 openpyxl 일반 읽기와 같고(맨 아래 빈 줄 제외) 빠름", gr[2][1] == '1799' and gr[4][0] == datetime(2026, 9, 1) and gr[8][0] == '합계(예시)' and len(gr) == 9, f"{t_read * 1000:.0f}ms")
check("read_grid() 로 세운 계획이 일반 읽기로 세운 계획과 같음", fillup_io.make_plan(gr, '1799', D(2026, 10, 20), 11700) == fillup_io.make_plan(G, '1799', D(2026, 10, 20), 11700))

# ===== 4) 엑셀(COM) 모양의 가짜 객체로 record / preview 전체 흐름 =====
class FCell:
    def __init__(s, ws, r, c): s.ws, s.r, s.c = ws, r, c
    @property
    def Value2(s):
        v = s.ws.cell(s.r, s.c).value
        return (v.date() - date(1899, 12, 30)).days * 1.0 if isinstance(v, datetime) else v
    @Value2.setter
    def Value2(s, v): s.ws.cell(s.r, s.c).value = v
    @property
    def NumberFormat(s): return s.ws.cell(s.r, s.c).number_format
    @NumberFormat.setter
    def NumberFormat(s, v): s.ws.cell(s.r, s.c).number_format = v
class FRange:
    def __init__(s, a, b): s.a, s.b = a, b
    @property
    def Value2(s):
        ws = s.a.ws
        return tuple(tuple(FCell(ws, r, c).Value2 for c in range(s.a.c, s.b.c + 1)) for r in range(s.a.r, s.b.r + 1))
class FRows:
    def __init__(s, ws, r): s.ws, s.r = ws, r
    def Insert(s): s.ws.insert_rows(s.r)
class FWs:
    def __init__(s, ws): s.ws = ws
    @property
    def UsedRange(s):
        ws = s.ws
        return types.SimpleNamespace(Row=1, Column=1, Rows=types.SimpleNamespace(Count=ws.max_row), Columns=types.SimpleNamespace(Count=ws.max_column))
    def Cells(s, r, c): return FCell(s.ws, r, c)
    def Range(s, a, b): return FRange(a, b)
    def Rows(s, r): return FRows(s.ws, r)
STATE = {'open_names': [], 'readonly': False, 'fail_write': False, 'open_error': False, 'saves': 0, 'enter': 0, 'quit': 0, 'opens': 0}
class FWb:
    def __init__(s, path, read_only):
        s.path, s.ro = path, read_only; s.wb = openpyxl.load_workbook(path)
    @property
    def ReadOnly(s): return STATE['readonly'] or s.ro
    @property
    def FullName(s): return s.path
    def Worksheets(s, i): return FWs(s.wb.worksheets[i - 1])
    def Save(s):
        if STATE['fail_write']: return
        STATE['saves'] += 1; s.wb.save(s.path)
    def Close(s, SaveChanges=False): pass
class FWorkbooks:
    @property
    def Count(s): return len(STATE['open_names'])
    def __call__(s, i): return types.SimpleNamespace(FullName=STATE['open_names'][i - 1])
    def Open(s, path, UpdateLinks=0, ReadOnly=False):
        STATE['opens'] += 1
        if STATE['open_error']: raise RuntimeError('엑셀이 응답하지 않음')
        return FWb(path, ReadOnly)
class FApp: Workbooks = FWorkbooks()
class FSession:
    def __enter__(s): STATE['enter'] += 1; s.app = FApp(); return s
    def __exit__(s, *a): STATE['quit'] += 1; return False
import excel_io
excel_io.ExcelSession = FSession
def reset_state():
    STATE.update(open_names=[], readonly=False, fail_write=False, open_error=False, saves=0, enter=0, quit=0, opens=0)

f = os.path.join(TMP, 'f.xlsx'); shutil.copy(base, f)
settings.FILLUP_BACKUP_KEEP = 3
m0 = open(f, 'rb').read(); reset_state()
t0 = time.monotonic(); pv = fillup_io.preview(f, '1799', D(2026, 10, 20), 11700); t_prev = time.monotonic() - t0
check("preview(): 엑셀을 띄우지 않고(실행 0회) 파일에서 바로 읽어 계획(운행거리 포함)을 돌려줌, 파일은 그대로", pv['action'] == 'insert' and pv['dist'] == 400 and open(f, 'rb').read() == m0 and STATE['enter'] == 0 and STATE['saves'] == 0, f"{t_prev * 1000:.0f}ms")
orig_read = fillup_io.read_grid
fillup_io.read_grid = lambda p: (_ for _ in ()).throw(OSError('읽기 실패'))
reset_state(); pv_com = fillup_io.preview(f, '1799', D(2026, 10, 20), 11700)
fillup_io.read_grid = orig_read
check("파일 직접 읽기가 실패하면 엑셀로 읽어 같은 계획을 돌려줌(엑셀 1회 실행·종료)", pv_com['action'] == 'insert' and pv_com['dist'] == 400 and STATE['enter'] == 1 and STATE['quit'] == 1)
reset_state()
plan, bak = fillup_io.record(f, '1799', D(2026, 10, 20), 11700, expected=pv)
check("record()(엑셀 재사용 없이): 엑셀은 저장 한 번에 1회만 실행·종료(예전 3회) / 백업이 먼저 만들어지고 원본 내용 그대로", STATE['enter'] == 1 and STATE['quit'] == 1 and STATE['saves'] == 1 and os.path.dirname(bak).endswith(settings.FILLUP_BACKUP_DIRNAME) and open(bak, 'rb').read() == m0, str(STATE))
check("record() 결과: 프로그램이 읽으면 새 기록이 있고(날짜가 날짜로 읽힘), 운행거리 C9=400 이 저장됨", recs(f, '1799')[-1] == ('2026-10-20', 11700.0) and cell(f, 'C9') == 400)
# 엑셀 재사용(holder): 여러 번 기록해도 엑셀은 한 번만 실행
reset_state(); h = fillup_io.ExcelHolder()
check("ExcelHolder: 처음에는 엑셀이 떠 있지 않음(alive=False)", h.alive is False and STATE['enter'] == 0)
for i in range(5):
    fillup_io.record(f, '1799', D(2026, 11, 1 + i), 11800 + i * 100, holder=h)
check("엑셀 재사용: 5번 연속 기록해도 엑셀은 1번만 실행, 아직 종료 전(alive=True), 저장 5회", STATE['enter'] == 1 and STATE['quit'] == 0 and h.alive and STATE['saves'] == 5, str(STATE))
h.close()
check("close(): 띄워 둔 엑셀을 종료(1회), alive=False, 다시 close 해도 안전", STATE['quit'] == 1 and not h.alive and (h.close() or True) and STATE['quit'] == 1)
files = sorted(os.listdir(os.path.dirname(bak)))
check("백업은 최근 3개만 남김(FILLUP_BACKUP_KEEP=3), 같은 초에 여러 번 기록해도 서로 덮어쓰지 않음", len(files) == 3, str(files))
check("연속 기록한 운행거리: 10-20 은 400, 이어서 11-01~11-05 는 모두 100 (C9~C14)", [cell(f, f'C{r}') for r in range(9, 15)] == [400, 100, 100, 100, 100, 100], str([cell(f, f'C{r}') for r in range(9, 15)]))
reset_state(); h = fillup_io.ExcelHolder(); STATE['open_error'] = True
try:
    fillup_io.record(f, '1799', D(2026, 12, 1), 12500, holder=h); ok = False
except RuntimeError:
    ok = True
check("재사용 중인 엑셀이 이상해지면(예외) 그 엑셀을 버리고(alive=False) 예외를 알림 - 다음 기록 때 새로 띄움", ok and not h.alive and STATE['quit'] == 1)
reset_state(); read_ok = fillup_io.read_grid
fillup_io.read_grid = lambda p: (_ for _ in ()).throw(OSError('읽기 실패'))
fillup_io.record(f, '1799', D(2026, 12, 1), 12500)
fillup_io.read_grid = read_ok
check("저장 후 확인에서 파일 직접 읽기가 실패해도 엑셀로 다시 열어 확인(엑셀 2회: 쓰기 1 + 확인 1)", STATE['enter'] == 2 and cell(f, 'B15') == 12500, str(STATE))
m1 = open(f, 'rb').read(); reset_state()
try:
    fillup_io.record(f, '1799', D(2026, 11, 20), 11000); ok = False
except fillup_io.FillupError as e:
    ok = '이전 기록' in str(e)
check("ODO 가 이전 기록 이하이면 FillupError 로 거부하고 파일은 그대로", ok and open(f, 'rb').read() == m1)
pv2 = fillup_io.preview(f, '1799', D(2027, 1, 5), 13000)
shutil.copy(base, f); reset_state()
try:
    fillup_io.record(f, '1799', D(2027, 1, 5), 13000, expected=pv2); ok = False
except fillup_io.FillupError as e:
    ok = '바뀌었습니다' in str(e)
check("미리 보여 준 계획과 달라졌으면(그 사이 파일이 바뀜) 쓰지 않고 안내", ok and recs(f, '1799') == before1799)
shutil.copy(base, f); reset_state(); STATE['open_names'] = [f]
try:
    fillup_io.record(f, '1799', D(2026, 10, 20), 11700); ok = False
except fillup_io.FillupError as e:
    ok = '열려 있습니다' in str(e)
check("엑셀에서 그 파일이 열려 있으면 기록하지 않고 닫으라고 안내", ok and recs(f, '1799') == before1799)
reset_state(); STATE['readonly'] = True
try:
    fillup_io.record(f, '1799', D(2026, 10, 20), 11700); ok = False
except fillup_io.FillupError as e:
    ok = '읽기 전용' in str(e)
check("읽기 전용으로만 열리면 기록하지 않음", ok and recs(f, '1799') == before1799)
reset_state(); STATE['fail_write'] = True
try:
    fillup_io.record(f, '1799', D(2026, 10, 20), 11700); ok = False
except fillup_io.FillupError as e:
    ok = '기록 후 확인에 실패' in str(e) and '백업 파일' in str(e)
check("저장이 되지 않았다면(저장된 파일을 읽어 확인) 실패로 알리고 백업 경로를 안내, 파일은 그대로", ok and recs(f, '1799') == before1799)
try:
    fillup_io.preview(os.path.join(TMP, 'none.xlsx'), '1799', D(2026, 10, 20), 1); ok = False
except fillup_io.FillupError as e:
    ok = '찾을 수 없습니다' in str(e)
check("파일이 없으면 FillupError", ok)
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
shutil.rmtree(TMP, ignore_errors=True)
sys.exit(0 if all(results) else 1)
