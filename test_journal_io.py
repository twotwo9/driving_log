# -*- coding: utf-8 -*-
"""test_journal_io.py - [일지작성] 칸별 글자 수·줄 수 제한 / 줄바꿈 자리 그대로 읽고 쓰기 / 엑셀 칸 맞춤 / 줄마다 출발·도착 시간 / 같은 날짜 일지 불러오기·같은 이름으로 덮어쓰기 / 여러 파일 나누기 / 병합 칸 시험 (journal_io.py)
실제 엑셀(COM) 대신 openpyxl 로 만든 임시 일지 양식(실제 양식과 같은 병합 칸 배치)과, 엑셀 COM 과 같은 모양의 가짜 객체를 쓴다.
가짜 엑셀은 실제 엑셀처럼 ① 글자 서식이 아닌 칸에 쓴 날짜·"3-5" 모양 글자를 날짜 값으로 바꾸고 ② 병합된 칸의 일부를 따로 바꾸려 하면 오류를 낸다. (실제 엑셀·실제 일지는 건드리지 않음)
사용:  python test_journal_io.py        (프로그램 파일과 같은 폴더에서 실행)
"""
import os, re, shutil, sys, tempfile, types
from datetime import date, datetime, time as dtime

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string, get_column_letter
import settings, fillup_io, journal_io, engine, excel_io
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)

D = date
TMP = tempfile.mkdtemp()
settings.TARGET_BASE_DIR = os.path.join(TMP, '일지')
settings.FILES['mileage_file'] = os.path.join(TMP, '운행거리.xlsx')
MERGES = "A12:A14 A15:A16 A1:C1 A4:G5 A7:G7 A8:A11 B12:C14 B15:B16 B8:C11 C15:G16 D8:D14 E10:E12 E13:E14 E8:E9 F10:F12 F13:F14 F8:F9 G10:G12 G13:G14 G8:G9 H15:J15 H4:I4 H5:I7 H8:H14 I11:L12 I13:L13 I14:L14 I8:L8 I9:L10 J4:L4 J5:L7 K15:M16 M11:N12 M13:N13 M14:N14 M4:N4 M5:N7 M8:O8 M9:N10 N15:O16 N2:O2 O11:O12 O4:O7 O9:O10 C17:G17 I17:J17 K17:M17 N17:O17 C18:G18 I18:J18 K18:M18 N18:O18 C19:G19 I19:J19 K19:M19 N19:O19 C20:G20 I20:J20 K20:M20 N20:O20 C21:G21 I21:J21 K21:M21 N21:O21 C22:G22 I22:J22 K22:M22 N22:O22 C23:G23 I23:J23 K23:M23 N23:O23 C24:G24 I24:J24 K24:M24 N24:O24 C25:G25 I25:J25 K25:M25 N25:O25 C26:G26 I26:J26 K26:M26 N26:O26 C27:G27 I27:J27 K27:M27 N27:O27 C28:G28 I28:J28 K28:M28 N28:O28".split()

def make_form(path, rider='손창오 外2명', car='86너 4474', rows=None, extra_merges=(), times=(dtime(9, 0), 'I21', dtime(18, 0))):
    """실제 일지 양식과 같은 칸 배치: A7 날짜 / B8 차량번호 / A17 승차자 / 17~28행 용무(B)·목적지(C:G)·출발(H)·도착(I:J)·운행(K)·확인(N)"""
    wb = openpyxl.Workbook(); ws = wb.active
    for m in list(MERGES) + list(extra_merges): ws.merge_cells(m)
    ws['A4'] = '차 량 운 행 일 지'; ws['A7'] = 46325; ws['A8'] = '차량번호'; ws['B8'] = car; ws['A12'] = '운 전 원'; ws['B12'] = '치수과'
    ws['A15'], ws['B15'], ws['C15'] = '승차자', '용 무', '경유지  및  목적지'; ws['I8'], ws['M8'] = '유    종', '경유'
    ws['F8'], ws['F10'], ws['F13'], ws['M9'], ws['M11'], ws['M13'], ws['M14'] = 35, 77154, 77189, 7.8, 20, 7.8, 0
    ws['K17'] = 35; ws['N17'] = '확인'
    if times:
        ws['H17'] = times[0]; ws['H17'].number_format = 'hh:mm'; ws[times[1]] = times[2]; ws[times[1]].number_format = 'hh:mm'
    ws['A17'] = rider
    if not any(m.startswith('A17') for m in extra_merges): ws['A18'] = '다른 승차자'
    for i, (p, t) in enumerate(rows or [('악취차단기설치', '제기동 122-521'), ('도로동공', '휘경동 119-35'), ('빗파손', '용두동 238-177')]):
        for col, v in (('B', p), ('C', t)):
            if not isinstance(ws[f'{col}{17 + i}'], MergedCell): ws[f'{col}{17 + i}'] = v
    wb.save(path)

def put(sub, name, **kw):
    d = os.path.join(settings.TARGET_BASE_DIR, sub); os.makedirs(d, exist_ok=True)
    p = os.path.join(d, name); make_form(p, **kw); return p
def cell(path, ref): return openpyxl.load_workbook(path).active[ref].value
def rows12(*pairs): return list(pairs) + [('', '')] * (12 - len(pairs))
def raises(fn, text):
    try: fn(); return False
    except fillup_io.FillupError as e: return text in str(e)
def dest_rows(k): return [(f'용무{i + 1}', f'목적지{i + 1}') for i in range(k)]
def mins(v): return journal_io._cell_minutes(v)
def cells_of(plan, k=0): return [(a, h) for a, h, _k in plan['files'][k]['time_cells']]

# ===== 1) 파일 이름 =====
fn = lambda i: journal_io.file_name(D(2026, 10, 30), i)
check("새로 만들 때의 기본 이름: 1장 '10월30일.xlsx', 2장 '10월30일-1.xlsx', 3장 '10월30일-2.xlsx' (한 자리 달·일은 0 없이 '1월5일.xlsx') / A7 글자 '2026년 10월 30일'", [fn(1), fn(2), fn(3)] == ['10월30일.xlsx', '10월30일-1.xlsx', '10월30일-2.xlsx'] and journal_io.file_name(D(2026, 1, 5)) == '1월5일.xlsx' and journal_io.date_text(D(2026, 1, 3)) == '2026년 1월 3일')
check("engine 이 모두 같은 날짜로 읽음 / 같은 날짜 일지의 장 순서는 번호 순서(10월30일 -> -1 -> -2 -> -10)", all(engine.extract_date_from_filename(n, '2026') == '2026-10-30' for n in ('10월30일.xlsx', '10월30일-1.xlsx', '10월30일-2.xlsx'))
      and journal_io.same_names([{'filename': '10월30일-2.xlsx'}, {'filename': '10월30일-1.xlsx'}, {'filename': '10월30일.xlsx'}, {'filename': '10월30일-10.xlsx'}]) == ['10월30일.xlsx', '10월30일-1.xlsx', '10월30일-2.xlsx', '10월30일-10.xlsx'])
d3 = D(2026, 1, 3)
check("기존 일지를 불러와 고치는 경우의 파일 이름(page_names): 불러온 이름이 없으면 기본 규칙, 있으면 그 이름 그대로(같은 이름으로 덮어쓰기)", journal_io.page_names(d3, 2) == ['1월3일.xlsx', '1월3일-1.xlsx'] and journal_io.page_names(d3, 2, ['1월3일-1.xlsx', '1월3일-2.xlsx']) == ['1월3일-1.xlsx', '1월3일-2.xlsx'] and journal_io.page_names(d3, 2, ['1월3일.xlsx', '1월3일-1.xlsx']) == ['1월3일.xlsx', '1월3일-1.xlsx'] and journal_io.page_names(d3, 1, ['1월3일.xlsx']) == ['1월3일.xlsx'])
check("불러온 이름보다 장이 늘면 가장 큰 번호 다음부터 이어서(불러온 -1, -2 이면 새 장은 -3 / 불러온 이름이 10월30일, -1 이면 새 장은 -2), 장이 줄면 앞의 이름만", journal_io.page_names(d3, 3, ['1월3일-1.xlsx', '1월3일-2.xlsx']) == ['1월3일-1.xlsx', '1월3일-2.xlsx', '1월3일-3.xlsx'] and journal_io.page_names(d3, 3, ['1월3일.xlsx', '1월3일-1.xlsx']) == ['1월3일.xlsx', '1월3일-1.xlsx', '1월3일-2.xlsx'] and journal_io.page_names(d3, 1, ['1월3일-1.xlsx', '1월3일-2.xlsx']) == ['1월3일-1.xlsx'])
check("다른 날짜의 이름이 섞여 있으면 불러온 이름을 쓰지 않고 기본 규칙", journal_io.page_names(d3, 2, ['10월30일.xlsx']) == ['1월3일.xlsx', '1월3일-1.xlsx'] and journal_io.page_names(d3, 2, ['1월3일.xlsx', '메모.xlsx']) == ['1월3일.xlsx', '1월3일-1.xlsx'])

# ===== 2) 글자 수 제한 =====
check("칸 제한 기본값: 차량번호 한글 8자 x 4줄 / 승차자 4자 x 3줄 / 용무 5자 x 3줄 / 목적지 17자(영문·숫자 34자) x 3줄", [journal_io.field_spec(f) for f in ('car', 'rider', 'purpose', 'dest')] == [(8, 4), (4, 3), (5, 3), (17, 3)])
P = journal_io.field_problem
check("용무: 한 줄 한글 5자까지, 6자는 안 됨 / 줄 수 3줄까지 / 원하는 곳에서 줄바꿈('가나다' Enter '라마')", P('가나다라마', 'purpose') is None and P('가나다라마바', 'purpose') is not None and P('가\n나\n다', 'purpose') is None and P('가\n나\n다\n라', 'purpose') is not None and P('가나다\n라마', 'purpose') is None)
check("승차자 한 줄 4자 x 3줄 / 차량번호 한 줄 8자 x 4줄 / 목적지 한 줄 17자(숫자 34자) x 3줄", P('가나다라\n가나다라', 'rider') is None and P('가나다라마', 'rider') is not None and P('가' * 8, 'car') is None and P('가' * 9, 'car') is not None and P('1\n2\n3\n4', 'car') is None and P('1\n2\n3\n4\n5', 'car') is not None
      and P('가' * 17 + '\n' + '나' * 17 + '\n' + '다' * 17, 'dest') is None and P('가' * 18, 'dest') is not None and P('1' * 34, 'dest') is None and P('1' * 35, 'dest') is not None)
e, w = journal_io.check_rows(rows12(('가나다라마바', '나' * 18), ('가나다\n라마', '가' * 17 + '\n' + '나' * 17)))
check("줄 검사: 1번 줄의 용무·목적지는 오류(칸 제한), 2번 줄은 통과 / 목적지 중간 빈 줄은 오류", len(e) == 2 and all(x.startswith('1번 줄') for x in e) and len(journal_io.check_rows(rows12(('a', 'x'), ('', ''), ('c', 'z')))[0]) == 1)
check("12줄씩 나누기: 0~12줄 -> 1개, 13줄 -> 2개, 25줄 -> 3개, 맨 뒤 빈 줄·빈 장은 무시", [len(journal_io.split_files(dest_rows(k))) for k in (0, 12, 13, 25)] == [1, 1, 2, 3] and len(journal_io.split_files(dest_rows(5) + [('', '')] * 30)) == 1)

# ===== 3) 줄바꿈 자리 그대로 =====
check("글자 정리(_clean): 줄바꿈(\\r\\n)만 \\n 으로 바꾸고, 맨 앞의 빈 줄·줄 끝 공백·중간 빈 줄은 입력한 그대로 둠 / 공백·줄바꿈뿐이면 빈 글자", journal_io._clean('\n 가나 \r\n\n다 ') == '\n 가나 \n\n다 ' and journal_io._clean(' \n  ') == '' and journal_io._clean('가나') == '가나')
check("칸 값 읽기(_to_text): 줄바꿈 자리·앞뒤 빈 줄·공백을 자르지 않음 / 공백뿐이면 빈 글자 / 숫자 4474.0 -> '4474'", journal_io._to_text('\n가나 \n다 ') == '\n가나 \n다 ' and journal_io._to_text('  \n') == '' and journal_io._to_text(4474.0) == '4474' and journal_io._to_text(None) == '')
check("불러온 글자를 칸 폭에 맞춰 보여 주기(fit_loaded): 직접 넣은 줄바꿈과 폭 안에 드는 줄은 그대로 / 승차자 '손창오 外2명' -> '손창오' / '外2명' / 용무 '맨홀추락방지이탈복구' -> '맨홀추락방' / '지이탈복구'", journal_io.fit_loaded('가나다\n라마', 'purpose') == '가나다\n라마' and journal_io.fit_loaded('\n가나다라마\n', 'purpose') == '\n가나다라마\n' and journal_io.fit_loaded('손창오 外2명', 'rider') == '손창오\n外2명' and journal_io.fit_loaded('맨홀추락방지이탈복구', 'purpose') == '맨홀추락방\n지이탈복구')

# ===== 4) 시간 글자·기본 배치 =====
check("시간 글자: '6:00' '0600' '600' '18' '6시' '6시 30분' -> HH:MM, 범위 밖·글자는 None, 빈 글자는 ''", [journal_io.normalize_time(x) for x in ('6:00', '0600', '600', '18', '6시', '6시 30분', '24:00', '6:60', 'abc', '  ')] == ['06:00', '06:00', '06:00', '18:00', '06:00', '06:30', None, None, None, ''])
check("칸 값 -> 분: 시간·날짜시간·하루 중 비율(0.25 = 06:00)·'18:00' 글자 모두 같은 분", mins(dtime(6, 0)) == 360 and mins(0.25) == 360 and mins('18:00') == 1080 and mins(datetime(2026, 1, 1, 18, 0)) == 1080 and mins('abc') is None and mins(None) is None)
check("기본 도착 자리 = 마지막 파일의 마지막 목적지 줄: 없음 (0,0) / 3줄 (0,2) / 5줄 (0,4) / 13줄 (1,0) / 15줄 (1,2)", [journal_io.arrival_position(r) for r in (rows12(), dest_rows(3), dest_rows(5), dest_rows(13), dest_rows(15))] == [(0, 0), (0, 2), (0, 4), (1, 0), (1, 2)])
dt = journal_io.default_times(dest_rows(15), '06:00', '18:00')
check("기본 시간 배치: 줄마다 (출발, 도착) 24줄 중 출발은 0번 줄, 도착은 14번 줄(15번째 목적지 줄)에만", len(dt) == 24 and dt[0] == ('06:00', '') and dt[14] == ('', '18:00') and sum(1 for a, b in dt if a) == 1 and sum(1 for a, b in dt if b) == 1)

# ===== 5) 기준 일지·같은 날짜 일지 =====
put('2026년-4474', '10월28일.xlsx'); put('2026년-4474', '10월30일.xlsx', rider='손창오 外2명'); put('2026년-4474', '11월2일.xlsx', rider='김철수'); put('2026년-4474', '~작성중_11월3일.xlsx')
s = journal_io.find_sources('4474', D(2026, 11, 1))
check("기준 일지 = 작성 날짜 이전 중 가장 늦은 날짜 (11-01 -> 10월30일), 일지 수 3 (~ 임시 파일 제외)", s['source']['filename'] == '10월30일.xlsx' and s['count'] == 3 and s['same'] == [])
s = journal_io.find_sources('4474', D(2026, 11, 2))
check("같은 날짜 일지는 same 에 담고 기준에서 제외 (11-02 -> same 11월2일, 기준 10월30일)", [i['filename'] for i in s['same']] == ['11월2일.xlsx'] and s['source']['filename'] == '10월30일.xlsx')
os.remove(os.path.join(settings.TARGET_BASE_DIR, '2026년-4474', '~작성중_11월3일.xlsx'))
check("차량 폴더가 없으면 / 차량번호가 비어 있으면 JournalError", raises(lambda: journal_io.find_sources('9999', D(2026, 11, 1)), '9999') and raises(lambda: journal_io.find_sources('  ', D(2026, 11, 1)), '차량번호'))
check("read_header(): 차량번호(B8)와 승차자(A17) 값만 읽음", journal_io.read_header(os.path.join(settings.TARGET_BASE_DIR, '2026년-4474', '10월30일.xlsx')) == {'car': '86너 4474', 'rider': '손창오 外2명'})
odd = put('2026년-4474', '9월1일.xlsx', rider='\n손창오 \n外2명', car='86너\n\n4474', rows=[('\n가나', '  제기동\n\n122-521 '), ('도로\n동공 ', '휘경동')])
hd = journal_io.read_header(odd); ro = journal_io.read_rows(odd)
check("엑셀 칸에 있는 줄바꿈 자리를 그대로 읽음: 맨 앞 빈 줄·줄 끝 공백·중간 빈 줄 포함", hd == {'car': '86너\n\n4474', 'rider': '\n손창오 \n外2명'} and ro[0] == ('\n가나', '  제기동\n\n122-521 ') and ro[1] == ('도로\n동공 ', '휘경동') and ro[2] == ('', ''), str((hd, ro[:2])))
os.remove(odd)
fa = put('2026년-4474', '12월5일.xlsx', rows=[(f'용무{i}\n둘째줄{i}', f'목적지{i}\n둘째줄') for i in range(1, 13)], times=(dtime(6, 30), 'I28', dtime(10, 0)))
fb = put('2026년-4474', '12월5일-1.xlsx', rows=[('마지막\n용무', '마지막\n목적지')], times=(dtime(7, 0), 'I17', dtime(19, 30)))
rr = journal_io.read_rows(fa)
check("같은 날짜 일지의 용무·목적지 읽기: 12줄, 칸 안의 줄바꿈 그대로, 빈 줄은 빈 글자", len(rr) == 12 and rr[0] == ('용무1\n둘째줄1', '목적지1\n둘째줄') and journal_io.read_rows(fb)[1] == ('', ''))
same = journal_io.find_sources('4474', D(2026, 12, 5))['same']; allr = journal_io.read_same_rows(same)
check("같은 날짜 일지가 여러 개면 모두 불러옴: 12월5일(1장) -> 12월5일-1(2장) 순서 (24줄), 각 일지 12줄씩", journal_io.same_names(same) == ['12월5일.xlsx', '12월5일-1.xlsx'] and len(allr) == 24 and allr[0][0].startswith('용무1') and allr[12] == ('마지막\n용무', '마지막\n목적지'))
rt = journal_io.read_row_times(fa); rts = journal_io.read_same_row_times(same)
check("줄마다 시간 읽기: 12월5일 일지는 H17=06:30(0번 줄 출발), I28=10:00(11번 줄 도착) / 같은 날짜 일지(들)의 줄마다 시간은 줄과 같은 순서(24줄)", len(rt) == 12 and rt[0] == ('06:30', '') and rt[11] == ('', '10:00') and len(rts) == 24 and rts[12] == ('07:00', '19:30'))
for f_ in (fa, fb): os.remove(f_)

# ===== 6) 저장 폴더·저장 계획 =====
car_folder = engine.find_car_folder('4474'); src = journal_io.find_sources('4474', D(2026, 11, 1))['source']
check("저장 폴더 = 기준 일지가 있는 폴더 (같은 연도)", journal_io.pick_target_dir(car_folder, '4474', src, D(2026, 11, 1)) == (os.path.dirname(src['path']), None))
S1 = journal_io.find_sources('4474', D(2026, 11, 1))
p = journal_io.build_plan('4474', D(2026, 11, 1), '86너 4474', '손창오\n外2명', rows12(('a', 'x'), ('b', 'y')), sources=S1)
check("저장 계획(12줄 이하): 파일 하나 '11월1일.xlsx', A7 '2026년 11월 1일', 목적지 2줄, 오류·주의 없음", p['n_files'] == 1 and p['target_path'].endswith('11월1일.xlsx') and p['date_text'] == '2026년 11월 1일' and p['n_dest'] == 2 and not p['errors'] and not p['warnings'], str(p['warnings'] + p['errors']))
check("시간 기본 배치(엑셀 일지 양식과 같은 자리): 출발 06:00 은 첫 줄(H17), 도착 18:00 은 마지막 목적지 줄(목적지 2줄 -> I18)", cells_of(p) == [('H17', '06:00'), ('I18', '18:00')] and p['dep'] == '06:00' and p['arr'] == '18:00')
p5 = journal_io.build_plan('4474', D(2026, 11, 1), '86너 4474', '손창오\n外2명', dest_rows(5), sources=S1, dep='7:30', arr='1730')
check("기본 배치의 시간을 고치면 그대로 반영('7:30' -> 07:30, '1730' -> 17:30), 목적지 5줄이면 도착은 I21", cells_of(p5) == [('H17', '07:30'), ('I21', '17:30')] and not p5['errors'])
tl = [('06:00', '')] + [('', '')] * 11
tl[2] = ('08:30', '09:15'); tl[4] = ('', '12:00'); tl[10] = ('13:00', '17:45')
pt = journal_io.build_plan('4474', D(2026, 11, 1), '86너 4474', '손창오\n外2명', dest_rows(5), sources=S1, times=tl)
check("출발·도착을 줄마다 지정하면(모든 칸 수정 가능) 지정한 줄 그대로: 출발 H17·H19·H27, 도착 I19·I21·I27", cells_of(pt) == [('H17', '06:00'), ('H19', '08:30'), ('I19', '09:15'), ('I21', '12:00'), ('H27', '13:00'), ('I27', '17:45')] and not pt['errors'], str(cells_of(pt)))
pt3 = journal_io.build_plan('4474', D(2026, 11, 1), '86너 4474', '손창오\n外2명', dest_rows(5), sources=S1, times=[('25:00', 'abc')] + [('', '')] * 11)
check("줄마다 지정한 시간의 형식이 틀리면 어느 줄인지 알려 주는 오류 / 모두 비면 시간 칸 없음", any('1번 줄 출발 시간' in e and '25:00' in e for e in pt3['errors']) and journal_io.build_plan('4474', D(2026, 11, 1), '86너 4474', '손창오\n外2명', dest_rows(5), sources=S1, times=[('', '')] * 12)['files'][0]['time_cells'] == [])
p13 = journal_io.build_plan('4474', D(2026, 11, 1), '86너 4474', '손창오\n外2명', dest_rows(13), sources=S1)
check("새로 만들 때 목적지 13줄이면 파일 2개 '11월1일.xlsx'(1장)·'11월1일-1.xlsx'(2장) + 나눠 저장 주의 / 시간: 출발은 1장 H17, 도착은 2장 마지막 목적지 줄 I17", [f['filename'] for f in p13['files']] == ['11월1일.xlsx', '11월1일-1.xlsx'] and cells_of(p13, 0) == [('H17', '06:00')] and cells_of(p13, 1) == [('I17', '18:00')] and any('2개 파일' in w for w in p13['warnings']))
pe = journal_io.build_plan('4474', D(2026, 11, 1), '가' * 9, '가나다라마', dest_rows(1), sources=S1)
check("차량번호·승차자도 칸 제한을 지키지 않으면 저장 계획이 오류 / 줄바꿈 가능", any('차량번호' in e for e in pe['errors']) and any('승차자' in e for e in pe['errors']) and not journal_io.build_plan('4474', D(2026, 11, 1), '86너\n4474', '손창오\n外2명', dest_rows(1), sources=S1)['errors'])
check("비울 칸 목록: 단일 칸 7개 + 12줄 x 7열 - 승차자 첫 칸(A17) = 90칸 (출발 H·도착 I 열 포함)", len(journal_io.clear_addresses()) == 90 and 'A17' not in journal_io.clear_addresses() and 'H17' in journal_io.clear_addresses() and 'I21' in journal_io.clear_addresses())

# ===== 7) 가짜 엑셀(COM) =====
def split(a): c, r = coordinate_from_string(a); return column_index_from_string(c), r
class FRange:
    def __init__(s, ws, a): s.ws, s.a = ws, a
    Column = property(lambda s: split(s.a)[0]); Row = property(lambda s: split(s.a)[1])
    def _merge(s): return next((r for r in s.ws.merged_cells.ranges if s.a in r), None)
    MergeCells = property(lambda s: s._merge() is not None)
    @property
    def MergeArea(s):
        rg = s._merge(); tl = f"{get_column_letter(rg.min_col)}{rg.min_row}"
        return types.SimpleNamespace(Row=rg.min_row, Column=rg.min_col, Address=lambda *a: rg.coord, Cells=lambda r, c: FRange(s.ws, tl), ClearContents=lambda: FRange(s.ws, tl).ClearContents())
    def _need_writable(s):
        if isinstance(s.ws[s.a], MergedCell): raise Exception('병합된 셀의 일부를 변경할 수 없습니다.')
    def _al(s, **k):
        s._need_writable(); a = s.ws[s.a].alignment
        d = dict(wrap_text=a.wrap_text, horizontal=a.horizontal, vertical=a.vertical); d.update(k); s.ws[s.a].alignment = Alignment(**d)
    NumberFormat = property(lambda s: s.ws[s.a].number_format, lambda s, v: (s._need_writable(), setattr(s.ws[s.a], 'number_format', v)))
    WrapText = property(lambda s: s.ws[s.a].alignment.wrap_text, lambda s, v: s._al(wrap_text=v))
    HorizontalAlignment = property(lambda s: None, lambda s, v: s._al(horizontal={-4131: 'left', -4108: 'center', -4152: 'right'}[v]))
    VerticalAlignment = property(lambda s: None, lambda s, v: s._al(vertical={-4108: 'center'}[v]))
    @property
    def Value2(s): return s.ws[s.a].value
    @Value2.setter
    def Value2(s, v):
        s._need_writable()
        if s.ws[s.a].number_format != '@' and isinstance(v, str):         # 실제 엑셀처럼 글자 서식이 아니면 날짜처럼 보이는 글자를 날짜 값으로 바꾼다
            m = re.match(r'^(\d{4})년 (\d{1,2})월 (\d{1,2})일$', v)
            if m: v = datetime(int(m[1]), int(m[2]), int(m[3]))
            elif re.match(r'^\d{1,2}-\d{1,2}$', v): v = datetime(2026, int(v.split('-')[0]), int(v.split('-')[1]))
        s.ws[s.a].value = v
    def ClearContents(s): s._need_writable(); s.ws[s.a].value = None
class FWs:
    def __init__(s, ws): s.ws = ws
    def Range(s, a): return FRange(s.ws, a)
STATE = {'readonly': False, 'no_save': False, 'open_error': False, 'open_error_after': None, 'opens': 0, 'saves': 0, 'enter': 0, 'quit': 0, 'open_names': []}
class FWb:
    def __init__(s, path, ro): s.path, s.ro = path, ro; s.wb = openpyxl.load_workbook(path)
    @property
    def ReadOnly(s): return STATE['readonly'] or s.ro
    @property
    def FullName(s): return s.path
    def Worksheets(s, i): return FWs(s.wb.worksheets[i - 1])
    def Save(s):
        if STATE['no_save']: return
        STATE['saves'] += 1; s.wb.save(s.path)
    def Close(s, SaveChanges=False): pass
class FWorkbooks:
    @property
    def Count(s): return len(STATE['open_names'])
    def __call__(s, i): return types.SimpleNamespace(FullName=STATE['open_names'][i - 1])
    def Open(s, path, UpdateLinks=0, ReadOnly=False):
        STATE['opens'] += 1
        if STATE['open_error'] or (STATE['open_error_after'] is not None and STATE['opens'] > STATE['open_error_after']): raise RuntimeError('엑셀이 응답하지 않음')
        return FWb(path, ReadOnly)
class FApp: Workbooks = FWorkbooks()
class FSession:
    def __enter__(s): STATE['enter'] += 1; s.app = FApp(); return s
    def __exit__(s, *a): STATE['quit'] += 1; return False
excel_io.ExcelSession = FSession
def reset(): STATE.update(readonly=False, no_save=False, open_error=False, open_error_after=None, opens=0, saves=0, enter=0, quit=0, open_names=[])
def tmp_left(): return [f for f in os.listdir(os.path.join(settings.TARGET_BASE_DIR, '2026년-4474')) if f.startswith('~')]
def names(): return sorted(os.listdir(os.path.join(settings.TARGET_BASE_DIR, '2026년-4474')))

src_path = os.path.join(settings.TARGET_BASE_DIR, '2026년-4474', '10월30일.xlsx'); src_bytes = open(src_path, 'rb').read(); merged0 = len(openpyxl.load_workbook(src_path).active.merged_cells.ranges)
rows = rows12(('악취\n차단기', '제기동\n122-521'), ('도로동공', '3-5'), ('빗파손', '회기동 67-3'))
plan = journal_io.build_plan('4474', D(2026, 11, 1), '86너\n4474', '손창오\n外2명', rows)
reset(); paths, baks = journal_io.create_journal(plan)
tgt = paths[0]; w = openpyxl.load_workbook(tgt).active
check("새 일지 저장: 파일 하나 '11월1일.xlsx', 기준 일지가 있던 폴더, 백업 없음, 엑셀 1회 실행·종료·저장 1회", paths == [os.path.join(os.path.dirname(src_path), '11월1일.xlsx')] and baks == [] and STATE['enter'] == 1 and STATE['quit'] == 1 and STATE['saves'] == 1)
check("입력한 줄바꿈 그대로 엑셀 칸에 들어감 / '3-5' 는 날짜로 바뀌지 않음 / A7 은 글자('2026년 11월 1일')", w['B17'].value == '악취\n차단기' and w['C17'].value == '제기동\n122-521' and w['B8'].value == '86너\n4474' and w['A17'].value == '손창오\n外2명' and w['C18'].value == '3-5' and w['A7'].value == '2026년 11월 1일' and isinstance(w['A7'].value, str))
al = lambda a: (w[a].alignment.horizontal, w[a].alignment.vertical, w[a].alignment.wrap_text)
check("칸마다 글자 위치: 차량번호·승차자·용무는 가운데, 목적지는 왼쪽, 모두 세로 가운데 + 자동 줄 바꿈", al('B8') == ('center', 'center', True) and al('A17') == ('center', 'center', True) and al('B17') == ('center', 'center', True) and al('C17') == ('left', 'center', True))
check("엑셀 일지처럼: 출발 H17 = 06:00, 도착 I19 = 18:00 (마지막 목적지 줄), 진짜 시간 값·hh:mm 서식·가운데, 기준 일지의 옛 도착(I21)은 비워짐", mins(w['H17'].value) == 360 and w['H17'].number_format == 'hh:mm' and not isinstance(w['H17'].value, str) and mins(w['I19'].value) == 1080 and w['C19'].value == '회기동 67-3' and w['I21'].value is None)
check("입력하지 않은 줄·거리·유량 칸·운행확인·두 번째 줄 이하 승차자는 비워짐, 양식 고정 내용과 병합은 그대로 / 기준 일지는 바뀌지 않고 임시 파일은 남지 않음", all(w[f'{c}{r}'].value is None for r in range(20, 29) for c in 'BC') and all(w[a].value is None for a in ('F8', 'F10', 'F13', 'M9', 'K17', 'N17', 'A18')) and w['B12'].value == '치수과' and len(w.merged_cells.ranges) == merged0 and open(src_path, 'rb').read() == src_bytes and tmp_left() == [])
rt_rows = rows12(('\n가나', '  제기동\n\n122-521 '), ('도로\n동공 ', '휘경동'))
reset(); prt = journal_io.build_plan('4474', D(2026, 11, 7), '86너\n\n4474', '\n손창오\n外2명', rt_rows); prp, _ = journal_io.create_journal(prt)
check("맨 앞 빈 줄·줄 끝 공백·중간 빈 줄이 있는 글자도 저장 -> 다시 불러오기에서 똑같이 나옴", journal_io.read_rows(prp[0])[0] == ('\n가나', '  제기동\n\n122-521 ') and journal_io.read_rows(prp[0])[1] == ('도로\n동공 ', '휘경동') and journal_io.read_header(prp[0]) == {'car': '86너\n\n4474', 'rider': '\n손창오\n外2명'})
reset(); ptm = journal_io.build_plan('4474', D(2026, 11, 3), '86너 4474', '손창오\n外2명', dest_rows(5), times=tl); ptp, _ = journal_io.create_journal(ptm); wt = openpyxl.load_workbook(ptp[0]).active
check("줄마다 지정한 시간이 그대로 엑셀의 그 줄에 들어감 / 쓰지 않은 칸은 비워짐 / 모두 비우면 시간 칸이 모두 비어 있음", [mins(wt[a].value) for a in ('H17', 'H19', 'H27', 'I19', 'I21', 'I27')] == [360, 510, 780, 555, 720, 1065] and all(wt[a].value is None for a in ('H18', 'H20', 'I17', 'I18', 'I20', 'H28')))
reset(); pz = journal_io.build_plan('4474', D(2026, 11, 5), '86너 4474', '손창오\n外2명', rows12(('가', '나')), times=[('', '')] * 12); pzp, _ = journal_io.create_journal(pz)
check("시간을 모두 비우면 시간 칸이 모두 비어 있음(기준 일지의 옛 시간도 지워짐)", all(cell(pzp[0], f'{c}{r}') is None for r in range(17, 29) for c in 'HI'))

# ===== 8) 12칸이 넘으면 =====
reset()
paths13, _ = journal_io.create_journal(journal_io.build_plan('4474', D(2026, 11, 10), '86너 4474', '손창오\n外2명', dest_rows(13)))
w1, w2 = openpyxl.load_workbook(paths13[0]).active, openpyxl.load_workbook(paths13[1]).active
check("목적지 13줄(새로 만들 때): 1장 '11월10일.xlsx'·2장 '11월10일-1.xlsx', 엑셀 1번 실행, 저장 2회, 임시 파일 없음 / 시간: 출발은 1장 H17, 도착은 2장 I17", [os.path.basename(x) for x in paths13] == ['11월10일.xlsx', '11월10일-1.xlsx'] and w1['C28'].value == '목적지12' and w2['C17'].value == '목적지13' and STATE['enter'] == 1 and STATE['saves'] == 2 and tmp_left() == [] and mins(w1['H17'].value) == 360 and w2['H17'].value is None and mins(w2['I17'].value) == 1080)
reset(); STATE['open_error_after'] = 1
try:
    journal_io.create_journal(journal_io.build_plan('4474', D(2026, 11, 12), '86너 4474', '김', dest_rows(13))); ok = False
except RuntimeError:
    ok = True
check("둘째 파일을 만들다 실패하면 첫 파일도 만들지 않고 임시 파일을 모두 지움", ok and not any(n.startswith('11월12일') for n in names()) and tmp_left() == [])

# ===== 9) 기존 파일을 불러와 고친 경우: 파일 이름을 바꾸지 않고 같은 이름으로 덮어쓰기 =====
# 예전 규칙으로 만들어진 '1월3일-1', '1월3일-2' 두 개 (1장·2장) 를 불러와 고치는 경우
old1 = put('2026년-4474', '1월3일-1.xlsx', rows=dest_rows(12)); old2 = put('2026년-4474', '1월3일-2.xlsx', rows=[('옛용무13', '옛목적지13')])
S3 = journal_io.find_sources('4474', D(2026, 1, 3)); nm = journal_io.same_names(S3['same']); rows_loaded = journal_io.read_same_rows(S3['same'])
rows_edit = list(rows_loaded); rows_edit[12] = ('고친용무13', '고친목적지13')
before = {os.path.basename(p): open(p, 'rb').read() for p in (old1, old2)}
pn = journal_io.build_plan('4474', D(2026, 1, 3), '86너 4474', '손창오\n外2명', rows_edit, sources=S3, names=nm)
check("예전 규칙('1월3일-1', '1월3일-2')의 일지를 불러와 고치면 저장 이름이 그대로 ['1월3일-1.xlsx', '1월3일-2.xlsx'] (1월3일.xlsx 로 바뀌지 않음), '다른 이름 일지' 주의 없음, 둘 다 덮어쓴다는 주의", [f['filename'] for f in pn['files']] == ['1월3일-1.xlsx', '1월3일-2.xlsx'] and all(f['exists'] for f in pn['files']) and not any('다른 이름 일지' in w for w in pn['warnings']) and sum(1 for w in pn['warnings'] if '덮어씁니다' in w) == 2, str(pn['warnings']))
reset(); pth, bk = journal_io.create_journal(pn)
check("저장하면 같은 이름 그대로 덮어씀: 폴더의 파일 이름 목록은 그대로(새 이름·옛 이름 중복 없음), 옛 파일 2개는 백업 폴더에 복사, 내용만 고쳐짐", [os.path.basename(x) for x in pth] == ['1월3일-1.xlsx', '1월3일-2.xlsx'] and [n for n in names() if n.startswith('1월3일')] == ['1월3일-1.xlsx', '1월3일-2.xlsx'] and len(bk) == 2 and sorted(open(b, 'rb').read() for b in bk) == sorted(before.values()) and cell(pth[1], 'C17') == '고친목적지13' and cell(pth[0], 'C17') == '목적지1')
S3b = journal_io.find_sources('4474', D(2026, 1, 3))
pm = journal_io.build_plan('4474', D(2026, 1, 3), '86너 4474', '손창오\n外2명', dest_rows(25), sources=S3b, names=journal_io.same_names(S3b['same']))
check("장이 늘어 3장이 되면 불러온 이름은 그대로 두고 새 장은 다음 번호('1월3일-3.xlsx')로 이어서 만듦", [f['filename'] for f in pm['files']] == ['1월3일-1.xlsx', '1월3일-2.xlsx', '1월3일-3.xlsx'] and [f['exists'] for f in pm['files']] == [True, True, False], str([f['filename'] for f in pm['files']]))
pf = journal_io.build_plan('4474', D(2026, 1, 3), '86너 4474', '손창오\n外2명', dest_rows(5), sources=S3b, names=journal_io.same_names(S3b['same']))
check("장이 1개로 줄면 앞의 이름('1월3일-1.xlsx')만 쓰고, 남는 '1월3일-2.xlsx' 은 겹칠 수 있다고 알려 줌", [f['filename'] for f in pf['files']] == ['1월3일-1.xlsx'] and any('다른 이름 일지' in w and '1월3일-2.xlsx' in w for w in pf['warnings']))
pd = journal_io.build_plan('4474', D(2026, 1, 3), '86너 4474', '손창오\n外2명', dest_rows(5), sources=S3b)
check("불러온 이름 없이(새로 쓰기) 저장하면 기본 규칙('1월3일.xlsx')이고, 같은 날짜의 다른 이름 일지가 있다고 알려 줌", [f['filename'] for f in pd['files']] == ['1월3일.xlsx'] and any('다른 이름 일지' in w for w in pd['warnings']))

# ===== 10) 병합된 칸 =====
settings.TARGET_BASE_DIR = os.path.join(TMP, '일지2'); put('2026년-4474', '10월30일.xlsx', extra_merges=('A17:A20', 'H17:H18', 'B18:B19'))
reset()
pthm, _ = journal_io.create_journal(journal_io.build_plan('4474', D(2026, 11, 1), '86너 4474', '손창오\n外2명', [('악취\n차단기', '제기동 122-521')] + [('', '')] * 11)); wm = openpyxl.load_workbook(pthm[0]).active
check("승차자(A17:A20)·출발(H17:H18)·용무(B18:B19)가 병합된 일지에서도 멈추지 않고 저장, 병합 유지, 출발 시간은 병합 H17:H18 의 맨 위 칸(H17)에", wm['A17'].value == '손창오\n外2명' and mins(wm['H17'].value) == 360 and wm['B17'].value == '악취\n차단기' and {'A17:A20', 'H17:H18', 'B18:B19'} <= {str(r) for r in wm.merged_cells.ranges} and tmp_left() == [])
try:
    journal_io.ComJournalSheet(FWs(openpyxl.load_workbook(os.path.join(settings.TARGET_BASE_DIR, '2026년-4474', '10월30일.xlsx')).active)).set_time('H18', '06:00'); ok = False
except journal_io.JournalError as e:
    ok = 'H18' in str(e) and 'H17:H18' in str(e)
check("병합 범위의 다른 칸(H18)에 시간을 쓰라고 하면 칸 주소와 병합 범위를 알려 주고 멈춤", ok)
settings.TARGET_BASE_DIR = os.path.join(TMP, '일지')

# ===== 11) 덮어쓰기·실패 처리 =====
p3 = journal_io.build_plan('4474', D(2026, 11, 2), '86너 4474', '김철수', rows12(('새 용무', '새 목적지')))
exist = os.path.join(settings.TARGET_BASE_DIR, '2026년-4474', '11월2일.xlsx'); before = open(exist, 'rb').read()
reset(); paths3, baks3 = journal_io.create_journal(p3)
check("같은 이름 파일이 있으면 옛 파일을 운행거리 파일 옆 '일지_백업' 폴더에 복사한 뒤 덮어씀 (백업 폴더는 일지 폴더 밖)", len(baks3) == 1 and os.path.dirname(baks3[0]).endswith('일지_백업') and open(baks3[0], 'rb').read() == before and cell(paths3[0], 'C17') == '새 목적지' and not journal_io._inside(baks3[0], settings.TARGET_BASE_DIR) and tmp_left() == [])
p5b = journal_io.build_plan('4474', D(2026, 11, 8), '86너 4474', '김철수', rows12(('a', 'b')))
reset(); STATE['no_save'] = True
check("엑셀이 저장하지 않았다면(저장된 파일을 다시 읽어 확인) 실패로 알리고 최종 파일을 만들지 않음, 임시 파일 정리", raises(lambda: journal_io.create_journal(p5b), '저장 후 확인에 실패') and not os.path.exists(p5b['target_path']) and tmp_left() == [])
reset(); STATE['readonly'] = True
check("읽기 전용으로만 열리면 안내하고 저장하지 않음", raises(lambda: journal_io.create_journal(p5b), '읽기 전용') and not os.path.exists(p5b['target_path']) and tmp_left() == [])
check("검사 오류(용무 한 줄 6자 / 시간 형식)가 있는 계획은 만들지 않음", raises(lambda: journal_io.create_journal(journal_io.build_plan('4474', D(2026, 11, 9), '86너 4474', '', rows12(('가나다라마바', 'x')))), '1번 줄 용무') and raises(lambda: journal_io.create_journal(journal_io.build_plan('4474', D(2026, 11, 9), '86너 4474', '', rows12(('a', 'x')), times=[('99', '')] + [('', '')] * 11)), '출발 시간'))
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
shutil.rmtree(TMP, ignore_errors=True)
sys.exit(0 if all(results) else 1)
