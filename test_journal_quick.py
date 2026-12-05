# -*- coding: utf-8 -*-
"""test_journal_quick.py - [일지작성] 핵심 동작 빠른 시험 (가짜 엑셀: 병합 범위의 일부를 바꾸면 실제 엑셀처럼 오류를 냄. 실제 엑셀·파일은 건드리지 않음)
사용:  python test_journal_quick.py   (프로그램 파일과 같은 폴더에서 실행)
"""
import os, re, shutil, sys, tempfile, types
from datetime import date, datetime
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string, get_column_letter
import settings, fillup_io, journal_io, engine, excel_io
results = []
def check(name, cond, extra=''):
    results.append(bool(cond)); print(('통과' if cond else '실패'), '|', name, extra)
D = date; TMP = tempfile.mkdtemp()
settings.TARGET_BASE_DIR = os.path.join(TMP, '일지'); settings.FILES['mileage_file'] = os.path.join(TMP, '운행거리.xlsx')
MERGES = "A7:G7 B8:C11 F8:F9 F10:F12 F13:F14 M9:N10 M11:N12 M13:N13 M14:N14".split() + [f"{c}{r}:{e}{r}" for r in range(17, 29) for c, e in (('C', 'G'), ('I', 'J'), ('K', 'M'), ('N', 'O'))]
def make_form(path, extra=()):
    wb = openpyxl.Workbook(); ws = wb.active
    for m in MERGES + list(extra): ws.merge_cells(m)
    ws['A7'] = 46325; ws['B8'] = '86너 4474'; ws['A17'] = '손창오 外2명'; ws['B12'] = '치수과'; ws['M8'] = '경유'
    ws['F8'], ws['F10'], ws['F13'], ws['M9'], ws['K17'], ws['H17'] = 35, 77154, 77189, 7.8, 35, '9:00'
    if not any(m.startswith('A17') for m in extra): ws['A18'] = '다른 승차자'
    ws['B17'], ws['C17'] = '악취', '제기동 122-521'
    wb.save(path)
def put(extra=()):
    d = os.path.join(settings.TARGET_BASE_DIR, '2026년-4474'); os.makedirs(d, exist_ok=True)
    p = os.path.join(d, '10월30일.xlsx'); make_form(p, extra); return d
def split(a): c, r = coordinate_from_string(a); return column_index_from_string(c), r
class FR:
    def __init__(s, ws, a): s.ws, s.a = ws, a
    Column = property(lambda s: split(s.a)[0]); Row = property(lambda s: split(s.a)[1])
    def _m(s): return next((r for r in s.ws.merged_cells.ranges if s.a in r), None)
    MergeCells = property(lambda s: s._m() is not None)
    @property
    def MergeArea(s):
        r = s._m(); tl = f"{get_column_letter(r.min_col)}{r.min_row}"
        return types.SimpleNamespace(Row=r.min_row, Column=r.min_col, Address=lambda *a: r.coord, ClearContents=lambda: FR(s.ws, tl).ClearContents())
    def _w(s):
        if isinstance(s.ws[s.a], MergedCell): raise Exception('병합된 셀의 일부를 변경할 수 없습니다.')
    NumberFormat = property(lambda s: s.ws[s.a].number_format, lambda s, v: (s._w(), setattr(s.ws[s.a], 'number_format', v)))
    def _sw(s, v):
        s._w(); al = s.ws[s.a].alignment; s.ws[s.a].alignment = openpyxl.styles.Alignment(wrap_text=v, horizontal=al.horizontal, vertical=al.vertical)
    WrapText = property(lambda s: s.ws[s.a].alignment.wrap_text, _sw)
    def _sv(s, v):
        s._w()
        if s.ws[s.a].number_format != '@' and isinstance(v, str) and re.match(r'^\d{4}년 \d{1,2}월 \d{1,2}일$', v): v = datetime(2026, 1, 1)
        s.ws[s.a].value = v
    Value2 = property(lambda s: s.ws[s.a].value, _sv)
    def ClearContents(s): s._w(); s.ws[s.a].value = None
class FW:
    def __init__(s, ws): s.ws = ws
    def Range(s, a): return FR(s.ws, a)
class FB:
    ReadOnly = False
    def __init__(s, p): s.p = p; s.wb = openpyxl.load_workbook(p)
    FullName = property(lambda s: s.p)
    def Worksheets(s, i): return FW(s.wb.worksheets[0])
    def Save(s): s.wb.save(s.p)
    def Close(s, SaveChanges=False): pass
class FBs:
    Count = 0
    def Open(s, p, UpdateLinks=0, ReadOnly=False): return FB(p)
class FA: Workbooks = FBs()
ENTER = [0]
class FS:
    def __enter__(s): ENTER[0] += 1; s.app = FA(); return s
    def __exit__(s, *a): return False
excel_io.ExcelSession = FS
def rows(pairs): return list(pairs) + [('', '')] * (12 - len(pairs))

check("글자 수: 한글 1 / 영문·숫자 0.5, 용무 6자 줄바꿈·최대 10자, 목적지 17자 줄바꿈·최대 34자", journal_io.text_width('회기동 67-3') == 5.5 and journal_io.wrap_text('악취차단기설치', 6) == '악취차단기설\n치' and journal_io.fits_purpose('가' * 10) and not journal_io.fits_purpose('가' * 11) and journal_io.fits_dest('가' * 34) and not journal_io.fits_dest('가' * 35) and journal_io.wrap_lines('가' * 18, 17) == ['가' * 17, '가'])
check("파일 이름: 10월30일.xlsx / 여러 개면 10월30일-1.xlsx, -2.xlsx (engine 이 모두 같은 날짜로 읽음)", journal_io.file_name(D(2026, 10, 30)) == '10월30일.xlsx' and journal_io.file_name(D(2026, 10, 30), 2, 2) == '10월30일-2.xlsx' and engine.extract_date_from_filename('10월30일-2.xlsx', '2026') == '2026-10-30')
d = put(('A17:A20', 'H17:H18', 'B18:B19'))
x = FR(openpyxl.load_workbook(os.path.join(d, '10월30일.xlsx')).active, 'A18')
try: x.ClearContents(); sane = False
except Exception as e: sane = '병합된 셀의 일부' in str(e)
check("[시험 장치] 가짜 엑셀은 병합 범위의 일부(A18)를 따로 비우면 '병합된 셀의 일부를 변경할 수 없습니다' 오류를 냄", sane)
pl = journal_io.build_plan('4474', D(2026, 11, 2), '86너 4474', '손창오 外2명', rows([('악취차단기설치', '제기동 122-521')]))
ENTER[0] = 0; paths, baks = journal_io.create_journal(pl); w = openpyxl.load_workbook(paths[0]).active
check("승차자(A17:A20)·출발(H17:H18)·용무(B18:B19)가 병합된 일지에서도 멈추지 않고 저장, 병합 유지, 승차자는 A17, 용무는 6자에서 줄바꿈", w['A17'].value == '손창오 外2명' and w['H17'].value is None and w['C17'].value == '제기동 122-521' and w['B17'].value == '악취차단기설\n치' and w['B17'].alignment.wrap_text and {'A17:A20', 'H17:H18', 'B18:B19'} <= {str(r) for r in w.merged_cells.ranges})
check("A7 은 글자 '2026년 11월 2일', 거리·유량 칸(F8·F10·F13·M9·K17)·시간 칸 비워짐, 양식 고정 내용(운전원·유종) 유지", w['A7'].value == '2026년 11월 2일' and all(w[a].value is None for a in ('F8', 'F10', 'F13', 'M9', 'K17', 'H17')) and w['B12'].value == '치수과' and w['M8'].value == '경유')
try: journal_io.ComJournalSheet(FW(openpyxl.load_workbook(paths[0]).active)).set_text('B19', 'x'); ok = False
except journal_io.JournalError as e: ok = 'B19' in str(e) and 'B18:B19' in str(e)
check("병합 범위의 다른 칸(B19)에 쓰라고 하면 칸 주소와 병합 범위를 알려 주고 멈춤", ok)
shutil.rmtree(settings.TARGET_BASE_DIR); put()
r13 = [(f'용무{i + 1}', f'목적지{i + 1}') for i in range(13)]
pl = journal_io.build_plan('4474', D(2026, 11, 10), '86너 4474', '손창오 外2명', r13)
ENTER[0] = 0; paths, _ = journal_io.create_journal(pl); w1, w2 = (openpyxl.load_workbook(p).active for p in paths)
check("목적지 13줄 -> 파일 2개(11월10일-1.xlsx 12줄 / 11월10일-2.xlsx 1줄), 엑셀은 1번만 실행, 임시 파일 없음", [os.path.basename(p) for p in paths] == ['11월10일-1.xlsx', '11월10일-2.xlsx'] and w1['C28'].value == '목적지12' and w2['C17'].value == '목적지13' and w2['C18'].value is None and ENTER[0] == 1 and not [f for f in os.listdir(os.path.dirname(paths[0])) if f.startswith('~')])
e, wn = journal_io.check_rows(rows([('a', 'x'), ('', ''), ('c', 'z')]))
check("목적지 중간에 빈 줄이면 오류 / 글자 수 제한 초과(용무 11자·목적지 35자)는 오류", len(e) == 1 and '2번 줄' in e[0] and len(journal_io.check_rows(rows([('가' * 11, '나' * 35)]))[0]) == 2)
print('결과:', '모두 통과' if all(results) else '확인 필요', f'({sum(results)}/{len(results)})')
shutil.rmtree(TMP, ignore_errors=True); sys.exit(0 if all(results) else 1)
