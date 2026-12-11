# -*- coding: utf-8 -*-
"""journal_io.py - [일지작성] 새 차량운행일지 파일 만들기 (기준 일지 찾기 + 값 읽기 + 칸별 글자 수·줄 수 제한 + 줄마다 출발·도착 시간 + 파일 만들기)

[역할] - find_sources     : 차량번호의 일지 폴더(engine.find_car_folder)에서 일지들을 모으고(engine.collect_log_files), 작성 날짜 기준으로
                            "가장 최근 일지"(작성 날짜 이전 중 가장 늦은 날짜, 없으면 이후 중 가장 빠른 날짜)와 같은 날짜 일지를 찾는다.
       - read_header      : 기준 일지에서 '차량번호'(B8)와 '승차자'(A17) 셀 값만 읽는다. (엑셀을 띄우지 않고 openpyxl 로 읽음)
       - read_same_rows / read_same_row_times : 같은 날짜의 일지(2026-10-30(4474).xlsx / 2026-10-30(4474)-1.xlsx ..., 예전 이름 10월30일.xlsx 도 포함)가 이미 있으면 그 용무·목적지 전부와
                            줄마다 출발·도착 시간을 읽는다. 칸 안의 줄바꿈 자리·공백·빈 줄은 엑셀 칸에 있는 그대로 읽는다.
       - fit_loaded / fit_loaded_rows : 불러온 글자 중 칸의 한 줄 폭보다 긴 줄(엑셀에서 자동 줄 바꿈으로 여러 줄처럼 보이던 글자)을 칸 폭에 맞춰 공백 자리(없으면 글자 단위)에서 나눠 보여 준다.
                            직접 넣은 줄바꿈은 그대로 두고, 폭 안에 드는 줄은 건드리지 않는다.
       - field_problem / fits_* : 칸마다 한 줄 글자 수(칸의 넓이)와 줄 수(칸의 높이) 제한 검사. 줄은 입력한 사람이 Enter 로 원하는 곳에서 바꾼다.
                            한글 1자 = 1, 영문·숫자·공백·기호 = 0.5. 기본: 차량번호 한글 8자 x 4줄 / 승차자 4자 x 3줄 / 용무 5자 x 3줄 / 목적지 한글 16자(영문·숫자 32자) x 3줄
       - parse_time / normalize_time : 출발·도착 시간 글자('6:00', '0600', '18' 등)를 'HH:MM' 으로 바꾼다. 형식이 틀리면 None.
       - file_name / page_names : 새로 만드는 일지의 파일 이름 '2026-01-03(4474).xlsx' (작성 날짜 + 괄호 안에 차량번호만). 12줄이 넘으면 둘째 장 '2026-01-03(4474)-1.xlsx', 셋째 장 '-2' ...
                            기존 일지를 불러와 고친 경우(names)는 불러온 파일 이름을 그대로 쓰고(같은 이름으로 덮어쓰기), 모자란 장만 다음 번호로 이어 만든다.
       - build_plan       : 입력값을 검사하고 저장할 파일 이름·위치와 A7 날짜 글자, 시간 칸 위치를 정한다. (엑셀 없이 시험 가능)
                            저장 위치 = 기준 일지가 있는 폴더(연도 폴더가 다르면 새 연도 폴더). A7 = '2026년 10월 30일' (글자)
                            용무·목적지가 12줄을 넘으면 12줄씩 나눠 여러 파일을 만든다.
                            시간: 줄마다 출발(H열)·도착(I열)을 쓸 수 있다. 따로 지정하지 않으면 출발(기본 06:00)은 첫 줄(H17), 도착(기본 18:00)은 마지막 목적지 줄(I열)에 들어간다.
       - fill_sheet       : 시트에 값을 쓴다. 기준 일지를 그대로 복사한 시트에서 '그날그날 달라지는 칸'을 비우고, A7 / 차량번호 / 승차자 / 용무 / 목적지(12줄) / 출발·도착 시간을 채운다.
                            입력한 줄바꿈(맨 앞·맨 뒤의 빈 줄과 공백 포함)을 그대로 쓰고, 칸마다 정해 둔 맞춤을 지정한다: 차량번호·승차자·용무는 좌우·위아래 가운데,
                            목적지는 위아래만 가운데(좌우는 왼쪽), 모두 자동 줄 바꿈. 시간은 진짜 시간 값(hh:mm 서식, 가운데)으로 쓴다. 병합된 칸은 병합 범위째 비우고, 병합 범위의 맨 왼쪽 위 칸에만 쓴다.
       - create_journal   : 파일마다 기준 일지를 임시 파일(~작성중_...)로 복사 -> 엑셀(COM)로 열어 값 쓰고 저장 -> 저장된 파일을 다시 읽어 확인한 뒤,
                            모두 성공했을 때만 최종 이름으로 바꾼다. (같은 이름 파일이 이미 있으면 백업 폴더로 복사한 뒤 덮어쓴다)
[왜 파일을 복사한 뒤 엑셀로 고치나] 일지 양식에는 제목 밑줄 같은 도형이 있어 openpyxl 로 저장하면 사라진다. 파일을 그대로 복사하고 엑셀이 저장하면 양식이 그대로 유지된다.
[왜 임시 이름이 '~' 로 시작하나] engine.collect_log_files 가 '~' 로 시작하는 파일은 일지로 보지 않아서, 작성 중인 파일이 계산 대상에 끼지 않는다.
[바꿀 수 있는 설정] settings.py 에 같은 이름의 값을 적으면 이 파일의 기본값 대신 쓴다 (없으면 아래 기본값):
          JOURNAL_CAR_CELL / JOURNAL_RIDER_CELL / JOURNAL_DATE_CELL / JOURNAL_FIRST_ROW / JOURNAL_ROWS / JOURNAL_PURPOSE_COL / JOURNAL_DEST_COL /
          JOURNAL_CAR_W·_LINES / JOURNAL_RIDER_W·_LINES / JOURNAL_PURPOSE_W·_LINES / JOURNAL_DEST_W·_LINES (한 줄 글자 수는 '영문·숫자 기준' 폭, 한글은 2배 폭) /
          JOURNAL_DEP_COL / JOURNAL_ARR_COL / JOURNAL_DEP_DEFAULT / JOURNAL_ARR_DEFAULT / JOURNAL_TIME_FORMAT /
          JOURNAL_ALIGN / JOURNAL_CLEAR_CELLS / JOURNAL_CLEAR_COLS / JOURNAL_BACKUP_DIRNAME
[이 파일을 고치는 경우] 일지 양식의 칸 위치가 바뀌거나, 글자 수·줄 수 제한·시간 칸·맞춤·비울 칸·저장 이름·저장 위치 규칙을 바꿀 때. 화면은 ui_journal.py.
[불러다 쓰는 파일] ui_journal.py
[이 파일이 부르는 파일] engine.py(find_car_folder, collect_log_files, get_year_from_path), fillup_io.py(엑셀 열기·재사용), settings.py, openpyxl
"""
import math
import os
import re
import shutil
import stat
import time as _time
import unicodedata
from datetime import date, datetime, time as dtime
import settings
import fillup_io
import engine

_DEFAULTS = {
    'JOURNAL_CAR_CELL': 'B8',                 # 차량번호 (기준 일지에서 불러옴, 수정 가능)
    'JOURNAL_RIDER_CELL': 'A17',              # 승차자 (기준 일지에서 불러옴, 수정 가능)
    'JOURNAL_DATE_CELL': 'A7',                # 일지 날짜 글자 (예: 2026년 10월 30일)
    'JOURNAL_FIRST_ROW': 17,                  # 용무·목적지 첫 줄
    'JOURNAL_ROWS': 12,                       # 한 파일의 용무·목적지 줄 수 (양식은 17~28행). 목적지가 이 줄 수를 넘으면 파일을 나눈다
    'JOURNAL_PURPOSE_COL': 'B',               # 용무 열
    'JOURNAL_DEST_COL': 'C',                  # 경유지 및 목적지 열 (C:G 병합 -> 맨 왼쪽 C)
    # 칸마다 '한 줄 폭'(영문·숫자 기준 글자 수, 한글은 2글자 폭 = 한글 N자는 2N)과 '줄 수'. 글자 수는 칸의 넓이, 줄 수는 칸의 높이다.
    'JOURNAL_CAR_W': 16, 'JOURNAL_CAR_LINES': 4,            # 차량번호: 한글 8자 x 4줄
    'JOURNAL_RIDER_W': 8, 'JOURNAL_RIDER_LINES': 3,          # 승차자: 한글 4자 x 3줄
    'JOURNAL_DRIVER_CELL': 'B12',                            # 운전원 (A12:A14 '운 전 원' 라벨, B12:C14 병합 -> 맨 왼쪽 B12)
    'JOURNAL_DRIVER_W': 16, 'JOURNAL_DRIVER_LINES': 4,       # 운전원: 한글 8자 x 4줄
    'JOURNAL_PURPOSE_W': 10, 'JOURNAL_PURPOSE_LINES': 3,     # 용무: 한글 5자 x 3줄
    'JOURNAL_DEST_W': 32, 'JOURNAL_DEST_LINES': 3,           # 목적지: 한글 16자(영문·숫자 32자) x 3줄. 양식의 목적지 칸(C:G 병합)은 들여쓰기를 0으로 해도 엑셀이 한 줄에 한글 약 16.9자(영문·숫자 33.9자)까지만 담는다. 34 로 두면 17자 줄에서 엑셀이 마지막 낱말을 한 줄 더 내려 보낸다
    'JOURNAL_DEST_INDENT': 0,                                # 목적지 칸 왼쪽 들여쓰기(칸 수). 저장할 때 목적지 줄 전체(글자가 없는 줄 포함)를 이 값으로 맞춘다. 새 일지는 기준 일지(바로 전 일지)를 복사해 만들므로 기준 일지에 들여쓰기 1이 걸려 있으면 그대로 이어지는데, 들여쓰기가 있으면 엑셀이 한 줄에 더 적게 담는다. 0 = 들여쓰기 없음(프로그램 입력 칸과 같은 위치). None = 양식 그대로 두기(이때는 JOURNAL_DEST_W 를 30 으로 줄이세요)
    # 칸마다 가로 맞춤 (세로는 항상 가운데). 차량번호·승차자·용무 = 좌우·위아래 가운데, 목적지 = 위아래만 가운데(좌우는 왼쪽). 프로그램 입력 칸도 같은 모양으로 보여 준다.
    'JOURNAL_ALIGN': {'car': 'center', 'rider': 'center', 'driver': 'center', 'purpose': 'center', 'dest': 'left', 'time': 'center'},
    # 시간: 줄마다 출발은 JOURNAL_DEP_COL 칸, 도착은 JOURNAL_ARR_COL 칸(I:J 병합 -> 맨 왼쪽 I). 따로 지정하지 않으면 출발은 첫 줄, 도착은 마지막 목적지 줄
    'JOURNAL_DEP_COL': 'H', 'JOURNAL_ARR_COL': 'I',
    'JOURNAL_DEP_DEFAULT': '09:00', 'JOURNAL_ARR_DEFAULT': '18:00',     # 화면에 처음 채워 두는 시간 (수정 가능, 비우면 그 시간은 쓰지 않음)
    'JOURNAL_TIME_FORMAT': 'hh:mm',                                      # 엑셀 시간 서식
    # 새 일지에서 비울 칸 (병합된 칸은 맨 왼쪽 위 칸 주소로 적는다). 이 값들은 처음 일지 처리(engine)가 다시 계산해 채운다.
    'JOURNAL_CLEAR_CELLS': ['F8', 'F10', 'F13', 'M9', 'M11', 'M13', 'M14'],        # 금일누계 / 전일누계 / 운행계 / 전일잔량 / 급유량 / 소비량 / 잔량
    'JOURNAL_CLEAR_COLS': ['A', 'B', 'C', 'H', 'I', 'K', 'N'],                    # 12줄 안에서 비울 열: 승차자(첫 줄 제외)·용무·목적지·출발·도착·운행(km)·운행확인
    'JOURNAL_BACKUP_DIRNAME': '일지_백업',                                          # 같은 이름 파일을 덮어쓸 때 옛 파일을 복사해 두는 폴더 (운행거리 파일과 같은 폴더 안)
}
_FIELD_LABEL = {'car': '차량번호', 'rider': '승차자', 'driver': '운전원', 'purpose': '용무', 'dest': '목적지'}


def cfg(name):
    return getattr(settings, name, _DEFAULTS[name])


class JournalError(fillup_io.FillupError):
    """일지를 만들 수 없는 상황 (사용자에게 그대로 보여 줄 문구를 담는다)"""


class CarFolderMissing(JournalError):
    """일지 폴더 아래에 차량 폴더가 없다. 화면이 '새로 만들까요?' 하고 물을 수 있게 다른 오류와 구분한다."""


def date_text(d):
    """A7 에 쓸 글자: 2026년 10월 30일"""
    return f"{d.year}년 {d.month}월 {d.day}일"


_BAD_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]')               # 윈도우 파일 이름에 못 쓰는 글자


_BAD_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]')


def file_stem(d, car_no=None):
    """새 일지 파일 이름의 기본 부분: YYYY-MM-DD(차량번호). 차량번호가 없으면 월일만 쓴다."""
    car = _BAD_FILENAME_CHARS.sub('', str(car_no or '')).strip()
    return f"{d.strftime('%Y-%m-%d')}({car})" if car else f"{d.month}월{d.day}일"


def file_name(d, index=1, car_no=None):
    """첫 장은 YYYY-MM-DD(차량번호).xlsx, 이어지는 장은 -1, -2 순으로 이름을 붙인다."""
    base = file_stem(d, car_no)
    return f"{base}.xlsx" if index <= 1 else f"{base}-{index - 1}.xlsx"


def _page_numbers(filenames):
    """같은 날짜 일지들의 장 번호 -> {파일 이름: 0(첫 장), 1, 2 ...}.
    파일 이름의 모양(07월17일 / 7월17일 / 2026-07-17(차량번호) ...)에 기대지 않고 서로의 이름 차이로 정한다:
    가장 짧은 이름을 첫 장(0)으로 보고, 그 이름 뒤에 '-숫자' 가 붙은 이름은 그 숫자를 장 번호로 쓴다. (예: 07월17일, 07월17일-1, 07월17일-2)
    그렇지 않으면 이름 끝의 '-숫자' 를 장 번호로 보고, 그것도 없으면 0."""
    stems = {n: re.sub(r'\.xlsx$', '', n, flags=re.I) for n in filenames}
    if not stems:
        return {}
    base = min(stems.values(), key=len)
    nums = {}
    for n, s in stems.items():
        m = re.fullmatch(r'-(\d+)', s[len(base):]) if s.startswith(base) and s != base else None
        if s == base:
            nums[n] = 0
        elif m:
            nums[n] = int(m.group(1))
        else:
            m2 = re.search(r'-(\d+)$', s)
            nums[n] = int(m2.group(1)) if m2 else 0
    return nums


def page_names(d, total, names=None, car_no=None):
    """기존 일지 이름이 있으면 그 이름 그대로 쓰고, 추가 장은 이미 있는 이름과 겹치지 않게 번호를 이어 붙인다. 새 작성은 YYYY-MM-DD(차량번호).xlsx 규칙."""
    if not names:
        return [file_name(d, k + 1, car_no) for k in range(total)]
    names = list(names)
    nums = _page_numbers(names)
    out = list(names[:total])
    base_old = re.sub(r'\.xlsx$', '', min(names, key=len), flags=re.I)         # 첫 장의 이름(번호 없음)이 새 장 이름의 바탕
    used = {n.lower() for n in names}
    highest = max(nums.values())
    while len(out) < total:
        highest += 1
        cand = f"{base_old}-{highest}.xlsx"
        while cand.lower() in used:                                              # 이미 있는 이름이면 다음 번호
            highest += 1
            cand = f"{base_old}-{highest}.xlsx"
        used.add(cand.lower())
        out.append(cand)
    return out


def _to_text(v):
    """칸 값 -> 글자 (4474.0 -> '4474', 없으면 ''). 칸 안의 줄바꿈 자리·공백·빈 줄은 엑셀 칸에 있는 그대로 두고(앞뒤를 자르지 않음), 공백뿐이면 빈 글자로 본다."""
    if v is None:
        return ''
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    s = str(v).replace('\r\n', '\n').replace('\r', '\n')
    return s if s.strip() else ''


def _split_addr(addr):
    return ''.join(ch for ch in addr if ch.isalpha()).upper(), int(''.join(ch for ch in addr if ch.isdigit()))


# ---------------------------------------------------------------------
# 시간 (출발·도착)
# ---------------------------------------------------------------------
def parse_time(text):
    """'6:00' / '06:00' / '0600' / '600' / '18' / '6시' / '6시 30분' -> (시, 분). 형식이 틀리거나 범위 밖이면 None"""
    t = str(text).strip().replace('：', ':')
    if not t:
        return None
    m = re.fullmatch(r'(\d{1,2})\s*[:시]\s*(?:(\d{1,2})\s*분?)?', t) or re.fullmatch(r'(\d{1,2})(\d{2})', t) or re.fullmatch(r'(\d{1,2})()', t)
    if not m:
        return None
    h, mi = int(m.group(1)), int(m.group(2) or 0)
    return (h, mi) if 0 <= h <= 23 and 0 <= mi <= 59 else None


def normalize_time(text):
    """시간 글자를 'HH:MM' 으로. 비어 있으면 '', 형식이 틀리면 None"""
    if not str(text).strip():
        return ''
    p = parse_time(text)
    return f"{p[0]:02d}:{p[1]:02d}" if p else None


def _minutes(hhmm):
    h, m = parse_time(hhmm)
    return h * 60 + m


def _cell_minutes(v):
    """칸 값(시간·날짜시간·시간 번호(하루의 비율)·'HH:MM' 글자) -> 0시부터의 분. 시간이 아니면 None"""
    if isinstance(v, (dtime, datetime)):
        return v.hour * 60 + v.minute
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return int(round((float(v) % 1.0) * 1440)) % 1440
    p = parse_time(str(v))
    return p[0] * 60 + p[1] if p else None


def _fmt_minutes(mn):
    return None if mn is None else f"{mn // 60:02d}:{mn % 60:02d}"


# ---------------------------------------------------------------------
# 칸별 글자 수(넓이)·줄 수(높이) 제한
# ---------------------------------------------------------------------
def _char_w(ch):
    """글자 폭: 한글·한자·전각 = 1, 영문·숫자·공백·기호 = 0.5"""
    return 1.0 if unicodedata.east_asian_width(ch) in ('W', 'F') else 0.5


def text_width(s):
    """한 줄의 한글 기준 글자 수 (한글 1자 = 1, 영문·숫자·공백·기호 = 0.5)"""
    return sum(_char_w(c) for c in str(s))


def field_spec(field):
    """칸 종류('car'|'rider'|'purpose'|'dest') -> (한 줄 폭(한글 기준 글자 수), 줄 수)"""
    key = field.upper()
    return cfg(f'JOURNAL_{key}_W') / 2.0, int(cfg(f'JOURNAL_{key}_LINES'))


def field_problem(text, field):
    """글자 수·줄 수 제한을 어기면 문구, 지키면 None. 줄은 입력한 사람이 Enter 로 바꾼 곳이 기준이다."""
    width, lines = field_spec(field)
    parts = str(text).replace('\r\n', '\n').replace('\r', '\n').split('\n')
    label = _FIELD_LABEL[field]
    if len(parts) > lines:
        return f"{label}은(는) {lines}줄까지만 쓸 수 있습니다. ({len(parts)}줄)"
    for i, p in enumerate(parts, 1):
        if text_width(p) > width + 1e-9:
            return f"{label}은(는) 한 줄에 한글 {width:g}자(영문·숫자 {width * 2:g}자)까지 쓸 수 있습니다. ({i}번째 줄 {text_width(p):g}자)"
    return None


def fits_field(text, field):
    return field_problem(text, field) is None


def limit_text(field):
    """화면에 보여 줄 제한 설명: '한글 5자 x 3줄'"""
    width, lines = field_spec(field)
    return f"한글 {width:g}자 x {lines}줄"


def _clean(s):
    """입력 글자 정리: 줄바꿈(\\r\\n)을 \\n 으로, 탭을 공백으로만 바꾼다. 줄바꿈 자리·맨 앞 빈 줄·공백은 입력한 그대로 둔다(자르지 않음). 공백·줄바꿈뿐이면 빈 글자."""
    s = str(s).replace('\r\n', '\n').replace('\r', '\n').replace('\t', ' ')
    return s if s.strip() else ''


def one_line(s):
    """목록·안내 문구에 보여 줄 한 줄 모양: 줄바꿈을 ' / ' 로"""
    return str(s).replace('\n', ' / ')


# ---------------------------------------------------------------------
# 불러온 글자를 칸 폭에 맞춰 보여 주기
# ---------------------------------------------------------------------
def _wrap_line(line, cap):
    """한 줄이 cap(한글 기준 글자 수)보다 길면 엑셀의 자동 줄 바꿈처럼 공백 자리에서 나눈다. 공백 없이 긴 낱말은 글자 단위로 나눈다. cap 안에 드는 줄은 그대로."""
    if text_width(line) <= cap + 1e-9:
        return [line]
    out, cur = [], ''
    for word in line.split(' '):
        cand = word if cur == '' else cur + ' ' + word
        if text_width(cand) <= cap + 1e-9:
            cur = cand
            continue
        if cur != '':
            out.append(cur)
            cur = ''
        while text_width(word) > cap + 1e-9:
            piece = ''
            for ch in word:
                if text_width(piece + ch) > cap + 1e-9:
                    break
                piece += ch
            piece = piece or word[0]
            out.append(piece)
            word = word[len(piece):]
        cur = word
    out.append(cur)
    return out


def fit_loaded(text, field):
    """불러온 글자를 칸의 한 줄 폭에 맞춰 보여 줄 모양으로: 직접 넣은 줄바꿈은 그대로 두고, 한 줄 폭보다 긴 줄만 위 규칙대로 나눈다."""
    cap = field_spec(field)[0]
    return '\n'.join(piece for line in str(text).split('\n') for piece in _wrap_line(line, cap))


def fit_loaded_rows(rows):
    """줄 목록 [(용무, 목적지), ...] 에 fit_loaded 를 적용"""
    return [(fit_loaded(p, 'purpose') if p else p, fit_loaded(t, 'dest') if t else t) for p, t in rows]


# ---------------------------------------------------------------------
# 기준 일지·같은 날짜 일지 찾기·읽기
# ---------------------------------------------------------------------
def find_sources(car_no, d):
    """반환 {'folder': 차량 일지 폴더, 'source': 기준 일지(dict 또는 None), 'same': 같은 날짜 일지 목록, 'count': 일지 수}
    기준 일지 = 작성 날짜 이전 중 가장 늦은 날짜의 일지(없으면 이후 중 가장 빠른 날짜). 같은 날짜 일지는 기준에서 제외한다."""
    car_no = str(car_no).strip()
    if not car_no:
        raise JournalError("차량번호를 입력하세요.")
    folder = engine.find_car_folder(car_no)
    if not folder:
        raise CarFolderMissing(f"일지 폴더 '{settings.TARGET_BASE_DIR}' 아래에서 차량번호 '{car_no}' 가 이름에 들어간 폴더를 찾지 못했습니다.")
    items = engine.collect_log_files(folder, car_no, str(d.year))
    ds = d.strftime('%Y-%m-%d')                                         # engine 이 돌려주는 일지 날짜는 'YYYY-MM-DD' 글자
    before = [i for i in items if i['date'] < ds]
    after = [i for i in items if i['date'] > ds]
    source = max(before, key=lambda x: (x['date'], x['path'])) if before else (min(after, key=lambda x: (x['date'], x['path'])) if after else None)
    return {'folder': folder, 'source': source, 'same': [i for i in items if i['date'] == ds], 'count': len(items)}


def new_car_folder_path(car_no):
    """새 차량 폴더 위치: 일지 폴더(TARGET_BASE_DIR) 바로 아래, 폴더 이름 = 차량번호. (find_car_folder 는 이름에 차량번호가 든 폴더를 찾는다)"""
    name = _BAD_FILENAME_CHARS.sub('', str(car_no).strip()).strip().rstrip('.')
    return os.path.join(settings.TARGET_BASE_DIR, name)


def create_car_folder(car_no):
    """차량 폴더를 만든다 -> 만든(또는 이미 있던) 폴더 경로. 일지 폴더가 없거나 만들 수 없으면 JournalError.
    일지 폴더 자체는 만들지 않는다 (경로 설정이 틀렸을 때 엉뚱한 곳에 폴더 트리가 생기는 것을 막는다)."""
    car_no = str(car_no).strip()
    if not car_no:
        raise JournalError("차량번호를 입력하세요.")
    base = settings.TARGET_BASE_DIR
    if not os.path.isdir(base):
        raise JournalError(f"일지 폴더 '{base}' 가 없어 차량 폴더를 만들 수 없습니다. [경로 입력]에서 일지 폴더 경로를 확인하세요.")
    path = new_car_folder_path(car_no)
    if os.path.basename(path) != car_no:
        raise JournalError(f"차량번호 '{car_no}' 에 폴더 이름으로 쓸 수 없는 글자가 있어 폴더를 만들 수 없습니다.")
    try:
        os.makedirs(path, exist_ok=True)
    except OSError as e:
        raise JournalError(f"차량 폴더를 만들지 못했습니다: {path}\n{e}")
    if not engine.find_car_folder(car_no):
        raise JournalError(f"차량 폴더를 만들었지만 찾을 수 없습니다: {path}")
    return path


def last_journal_date(car_no):
    """차량 폴더의 일지 중 가장 늦은 날짜(date). 일지가 없거나 폴더를 못 찾으면 None. (작성 날짜 기본값 = 이 날짜의 다음날)"""
    car_no = str(car_no).strip()
    if not car_no:
        return None
    folder = engine.find_car_folder(car_no)
    if not folder:
        return None
    items = engine.collect_log_files(folder, car_no, str(date.today().year))
    if not items:
        return None
    y, m, dd = (int(x) for x in max(i['date'] for i in items).split('-'))
    return date(y, m, dd)


def header_source(src):
    """차량번호·승차자·운전원을 불러올 일지를 고른다. -> (일지 dict 또는 None, 작성 날짜 일지인지 True/False)
    작성 날짜에 이미 일지가 있으면(빈 문서가 아니면) 그 일지의 첫 장, 없으면(빈 문서) 바로 앞 날짜의 기준 일지."""
    if src['same']:
        return _sorted_same(src['same'])[0], True
    return src['source'], False


def read_header(path):
    """기준 일지에서 차량번호·승차자 셀 값만 읽는다 -> {'car': 글자, 'rider': 글자} (칸 안의 줄바꿈 자리 그대로). 엑셀을 띄우지 않는다."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        return {'car': _to_text(ws[cfg('JOURNAL_CAR_CELL')].value), 'rider': _to_text(ws[cfg('JOURNAL_RIDER_CELL')].value), 'driver': _to_text(ws[cfg('JOURNAL_DRIVER_CELL')].value)}
    except Exception as e:
        raise JournalError(f"기준 일지를 읽지 못했습니다: {path}\n{e}")
    finally:
        wb.close()


def read_rows(path):
    """일지 한 개의 용무·목적지 JOURNAL_ROWS 줄 -> [(용무, 목적지), ...]. 칸 안의 줄바꿈 자리·공백·빈 줄은 그대로 둔다. 엑셀을 띄우지 않는다."""
    import openpyxl
    first, n = int(cfg('JOURNAL_FIRST_ROW')), int(cfg('JOURNAL_ROWS'))
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        return [(_to_text(ws[f"{cfg('JOURNAL_PURPOSE_COL')}{first + i}"].value), _to_text(ws[f"{cfg('JOURNAL_DEST_COL')}{first + i}"].value)) for i in range(n)]
    except Exception as e:
        raise JournalError(f"일지를 읽지 못했습니다: {path}\n{e}")
    finally:
        wb.close()


def read_row_times(path):
    """일지 한 개의 줄마다 (출발, 도착) 시간 -> [('06:00', ''), ('', '18:00'), ...] (JOURNAL_ROWS 줄, 시간이 없으면 ''). 엑셀을 띄우지 않는다."""
    import openpyxl
    first, n = int(cfg('JOURNAL_FIRST_ROW')), int(cfg('JOURNAL_ROWS'))
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        return [(_fmt_minutes(_cell_minutes(ws[f"{cfg('JOURNAL_DEP_COL')}{first + i}"].value)) or '', _fmt_minutes(_cell_minutes(ws[f"{cfg('JOURNAL_ARR_COL')}{first + i}"].value)) or '') for i in range(n)]
    except Exception as e:
        raise JournalError(f"일지를 읽지 못했습니다: {path}\n{e}")
    finally:
        wb.close()


def _same_order(item):
    """(예전 방식, 하나만 볼 때) 같은 날짜 일지의 장 순서. 여러 개를 정렬할 때는 _sorted_same 을 쓴다."""
    m = re.search(r'-(\d+)\.xlsx$', item['filename'], re.I)
    return (int(m.group(1)) if m else 0, item['filename'])


def _sorted_same(items):
    """같은 날짜 일지들을 장 순서(첫 장 -> -1 -> -2 ...)로 정렬한다. 장 번호는 서로의 이름 차이로 정한다 (_page_numbers)."""
    nums = _page_numbers([it['filename'] for it in items])
    return sorted(items, key=lambda it: (nums.get(it['filename'], 0), it['filename']))


def read_same_rows(same_items):
    """같은 날짜 일지(들)의 용무·목적지 전부 -> 줄 목록 (일지 하나당 12줄, 첫 장 -> -1 -> -2 ... 순서). 없으면 []"""
    rows = []
    for it in _sorted_same(same_items):
        rows += read_rows(it['path'])
    return rows


def read_same_row_times(same_items):
    """같은 날짜 일지(들)의 줄마다 (출발, 도착) 시간 -> read_same_rows 와 같은 순서·같은 줄 수(일지 하나당 12줄)"""
    out = []
    for it in _sorted_same(same_items):
        out += read_row_times(it['path'])
    return out


def same_names(same_items):
    """같은 날짜 일지들의 파일 이름 (장 순서). 기존 일지를 불러와 고칠 때 같은 이름으로 덮어쓰려고 기억해 둔다."""
    return [it['filename'] for it in _sorted_same(same_items)]



def same_folder_for_new(car_no, d):
    """같은 날짜 일지가 이미 있으면 그 일지가 있는 폴더를 저장 위치로 쓴다 (이어 쓰기 시 기준 날짜가 없는 새 장을 다른 연도 폴더에 잘못 두지 않게)."""
    car_no = str(car_no).strip()
    folder = engine.find_car_folder(car_no)
    if not folder:
        return None
    items = engine.collect_log_files(folder, car_no, str(d.year))
    same = [i for i in items if i['date'] == d.strftime('%Y-%m-%d')]
    if not same:
        return None
    return os.path.dirname(_sorted_same(same)[0]['path'])


def same_folder_for_new(car_no, d):
    """If appending to same-date journals, use their folder for new pages too."""
    folder=engine.find_car_folder(str(car_no).strip())
    if not folder: return None
    ds=d.strftime('%Y-%m-%d')
    same=[x for x in engine.collect_log_files(folder, str(car_no).strip(), str(d.year)) if x['date']==ds]
    return os.path.dirname(sorted(same,key=lambda x:(x['date'],x['path']))[0]['path']) if same else None

def _has_journals(folder):
    try:
        return any(f.lower().endswith('.xlsx') and not f.startswith('~') for f in os.listdir(folder))
    except OSError:
        return False


def pick_target_dir(car_folder, car_no, source, d):
    """저장 폴더를 정한다 -> (폴더, 주의 문구 또는 None).
    기본은 기준 일지가 있는 폴더. 그 폴더 경로의 연도(예: '2026년-4474')가 작성 날짜의 연도와 다르면 차량 폴더 아래에서 작성 연도의 폴더를 찾아 쓴다."""
    src_dir = os.path.dirname(source['path'])
    y = engine.get_year_from_path(os.path.relpath(src_dir, car_folder), None, car_no)
    if y is None or str(y) == str(d.year):
        return src_dir, None
    cands = []
    for root, _dirs, _files in os.walk(car_folder):
        rel = os.path.relpath(root, car_folder)
        if rel != '.' and engine.get_year_from_path(rel, None, car_no) == str(d.year):
            cands.append((0 if _has_journals(root) else 1, rel.count(os.sep), root))
    if cands:
        return sorted(cands)[0][2], None
    return src_dir, f"{d.year}년 폴더를 찾지 못해 기준 일지와 같은 폴더({src_dir})에 저장합니다. 저장 위치를 확인하세요."


# ---------------------------------------------------------------------
# 입력 검사·저장 계획 (엑셀 없이 계산)
# ---------------------------------------------------------------------
def check_rows(rows):
    """용무·목적지 줄 검사 -> (오류 목록, 주의 목록). rows = [(용무, 목적지), ...] (한 파일 12줄 x 파일 수. 12줄을 넘는 줄도 허용)
    오류: 목적지 중간에 빈 줄 / 칸의 글자 수·줄 수 제한 초과"""
    errors, warns = [], []
    rows = [(_clean(p), _clean(t)) for p, t in rows]
    dests = [t for _p, t in rows]
    first_blank = next((i for i, t in enumerate(dests) if not t), None)
    if first_blank is not None:
        later = [i + 1 for i in range(first_blank + 1, len(dests)) if dests[i]]
        if later:                                                       # engine.read_destinations 는 첫 빈 칸에서 읽기를 멈춘다
            errors.append(f"{first_blank + 1}번 줄 목적지가 비어 있는데 {later[0]}번 줄에는 목적지가 있습니다. 목적지는 위에서부터 빈 줄 없이 입력하세요. (거리 계산이 첫 빈 줄에서 멈춥니다)")
    for i, (p, t) in enumerate(rows):
        for field, text in (('purpose', p), ('dest', t)):
            prob = field_problem(text, field) if text else None
            if prob:
                errors.append(f"{i + 1}번 줄 {prob}")
    only_purpose = [i + 1 for i, (p, t) in enumerate(rows) if p and not t]
    if only_purpose:
        warns.append(f"{', '.join(map(str, only_purpose))}번 줄은 용무만 있고 목적지가 없습니다.")
    return errors, warns


def split_files(rows):
    """줄 전체를 12줄씩 나눈다 -> [그 파일의 12줄, ...]. 내용이 있는 마지막 줄까지만 파일로 만든다(맨 뒤의 빈 줄·빈 장은 무시, 최소 1개)."""
    n = int(cfg('JOURNAL_ROWS'))
    rows = [(_clean(p), _clean(t)) for p, t in rows]
    last = max((i for i, (p, t) in enumerate(rows) if p or t), default=-1)
    count = max(1, math.ceil((last + 1) / n))
    rows = (rows + [('', '')] * (count * n))[:count * n]
    return [rows[k * n:(k + 1) * n] for k in range(count)]


def arrival_position(rows):
    """기본 도착 시간 자리 -> (장(파일) 번호 0부터, 그 장 안의 줄 번호 0부터). 마지막 파일의 '마지막 목적지 줄'(목적지가 없으면 첫 줄).
    화면에서 도착 칸을 보여 줄 기본 자리와 엑셀에 쓸 자리가 같도록 한 곳에서 정한다."""
    chunks = split_files(rows)
    k = len(chunks) - 1
    return k, max((i for i, (_p, t) in enumerate(chunks[k]) if t), default=0)


def default_times(rows, dep, arr):
    """줄마다 시간을 따로 지정하지 않았을 때의 기본 배치 -> 줄마다 (출발, 도착) 목록 (파일 수 x 12줄).
    출발은 맨 첫 줄에, 도착은 마지막 파일의 마지막 목적지 줄에 둔다. dep / arr 가 비어 있으면 그 시간은 없다."""
    n = int(cfg('JOURNAL_ROWS'))
    total = len(split_files(rows)) * n
    out = [['', ''] for _ in range(total)]
    k, idx = arrival_position(rows)
    if dep:
        out[0][0] = dep
    if arr:
        out[k * n + idx][1] = arr
    return [tuple(x) for x in out]


def build_plan(car_no, d, car_cell, rider, rows, sources=None, dep=None, arr=None, times=None, names=None, driver=None):
    """저장 계획. sources 는 find_sources 결과(없으면 새로 찾는다). rows 는 12줄 이상이어도 된다(12줄씩 나눠 파일 여러 개).
    names = 기존 일지를 불러와 고치는 경우 불러온 파일 이름들(장 순서): 그 이름 그대로 같은 이름으로 덮어쓴다 (page_names 참고). 없으면 새 이름 '2026-01-03(차량번호).xlsx' 규칙.
    시간: times = 줄마다 (출발, 도착) 글자 목록(rows 와 같은 순서, 어느 줄에든 쓸 수 있음). times 가 없으면 기본 배치(출발은 첫 줄 dep, 도착은 마지막 목적지 줄 arr)를 쓴다.
    dep / arr = 기본 배치의 시간 글자 (None 이면 기본값 06:00 / 18:00, '' 이면 그 시간은 쓰지 않음)
    반환 dict: car_no, date, date_text, dep / arr (맨 처음 출발 / 맨 마지막 도착 'HH:MM' 또는 ''), times(줄마다 (출발, 도착) 'HH:MM'),
              files(파일마다 {index, filename, target_path, exists, rows(12줄), n_dest, time_cells[(칸 주소, 'HH:MM', 'dep'|'arr'), ...]}), n_files,
              filename·target_path(첫 파일), source(기준 일지 dict), source_path, target_dir, exists(하나라도), car_cell, rider, rows(전체), n_dest, warnings, errors"""
    chunks = split_files(rows)
    total = len(chunks)
    n = int(cfg('JOURNAL_ROWS'))
    try:
        sources = sources or find_sources(car_no, d)
    except JournalError:
        sources = None
    same_items = _sorted_same(sources['same']) if sources else []
    existing_paths = {os.path.basename(i['path']): i['path'] for i in same_items}
    if same_items:
        names = [i['filename'] for i in same_items]   # 같은 날짜 일지가 있으면 항상 그 파일에 덮어쓴다 (화면 상태와 무관)
    fnames = page_names(d, total, names, str(car_no).strip())
    plan = {'car_no': str(car_no).strip(), 'date': d, 'date_text': date_text(d), 'filename': fnames[0], 'source': None, 'source_path': None,
            'target_dir': None, 'target_path': None, 'exists': False, 'car_cell': _clean(car_cell), 'rider': _clean(rider), 'driver': (_clean(driver) if driver is not None else None),
            'dep': '', 'arr': '', 'times': [], 'rows': [r for c in chunks for r in c], 'files': [], 'n_files': total, 'n_dest': 0, 'warnings': [], 'errors': []}
    # ----- 시간 -----
    if times is None:
        dep_raw = cfg('JOURNAL_DEP_DEFAULT') if dep is None else dep
        arr_raw = cfg('JOURNAL_ARR_DEFAULT') if arr is None else arr
        dep_n, arr_n = normalize_time(dep_raw), normalize_time(arr_raw)
        if dep_n is None:
            plan['errors'].append(f"출발 시간 '{str(dep_raw).strip()}' 형식이 올바르지 않습니다. (예: 06:00)")
        if arr_n is None:
            plan['errors'].append(f"도착 시간 '{str(arr_raw).strip()}' 형식이 올바르지 않습니다. (예: 18:00)")
        tl = default_times(plan['rows'], dep_n or '', arr_n or '')
    else:
        tl = []
        for g, pair in enumerate(list(times)):
            d_raw, a_raw = (list(pair) + ['', ''])[:2]
            dn, an = normalize_time(d_raw), normalize_time(a_raw)
            if dn is None:
                plan['errors'].append(f"{g + 1}번 줄 출발 시간 '{str(d_raw).strip()}' 형식이 올바르지 않습니다. (예: 06:00)")
            if an is None:
                plan['errors'].append(f"{g + 1}번 줄 도착 시간 '{str(a_raw).strip()}' 형식이 올바르지 않습니다. (예: 18:00)")
            tl.append((dn or '', an or ''))
        beyond = [g + 1 for g in range(total * n, len(tl)) if tl[g][0] or tl[g][1]]
        if beyond:
            plan['warnings'].append(f"{', '.join(map(str, beyond[:5]))}번 줄의 시간은 내용이 없는 장에 있어 쓰지 않습니다.")
        tl = (tl + [('', '')] * (total * n))[:total * n]
    plan['times'] = tl
    deps = [p[0] for p in tl if p[0]]
    arrs = [p[1] for p in tl if p[1]]
    plan['dep'], plan['arr'] = (deps[0] if deps else ''), (arrs[-1] if arrs else '')
    if plan['dep'] and plan['arr'] and _minutes(plan['arr']) <= _minutes(plan['dep']):
        plan['warnings'].append(f"도착 시간({plan['arr']})이 출발 시간({plan['dep']})보다 늦지 않습니다.")
    try:
        sources = sources or find_sources(car_no, d)
    except JournalError as e:
        plan['errors'].append(str(e))
        return plan
    src = sources['source']
    if src is None:
        plan['errors'].append(f"차량 폴더({sources['folder']})에 기준이 될 일지가 하나도 없습니다. 첫 일지는 양식 파일을 복사해 직접 만들어 주세요.")
        return plan
    plan['source'], plan['source_path'] = src, src['path']
    tdir, warn = pick_target_dir(sources['folder'], plan['car_no'], src, d)
    if same_items:
        tdir = os.path.dirname(same_items[0]['path'])
    elif names:
        prior_dir = same_folder_for_new(plan['car_no'], d)
        if prior_dir:
            tdir = prior_dir
    plan['target_dir'] = tdir
    first = int(cfg('JOURNAL_FIRST_ROW'))
    for k, chunk in enumerate(chunks):
        fn = fnames[k]
        path = existing_paths.get(fn) or os.path.join(tdir, fn)
        cells = []
        for i in range(n):                                              # 이 파일 줄마다 쓸 시간 칸 (출발 H열, 도착 I열)
            dv, av = tl[k * n + i]
            if dv:
                cells.append((f"{cfg('JOURNAL_DEP_COL')}{first + i}", dv, 'dep'))
            if av:
                cells.append((f"{cfg('JOURNAL_ARR_COL')}{first + i}", av, 'arr'))
        plan['files'].append({'index': k + 1, 'filename': fn, 'target_path': path, 'exists': os.path.exists(path), 'rows': chunk, 'n_dest': sum(1 for _p, t in chunk if t), 'time_cells': cells})
    plan['filename'], plan['target_path'] = plan['files'][0]['filename'], plan['files'][0]['target_path']
    plan['exists'] = any(f['exists'] for f in plan['files'])
    plan['n_dest'] = sum(f['n_dest'] for f in plan['files'])
    if warn:
        plan['warnings'].append(warn)
    if not plan['car_cell']:
        plan['errors'].append("일지의 차량번호 칸이 비어 있습니다.")
    elif field_problem(plan['car_cell'], 'car'):
        plan['errors'].append(field_problem(plan['car_cell'], 'car'))
    if not plan['rider']:
        plan['warnings'].append("승차자가 비어 있습니다.")
    elif field_problem(plan['rider'], 'rider'):
        plan['errors'].append(field_problem(plan['rider'], 'rider'))
    if len({f['filename'].lower() for f in plan['files']}) != len(plan['files']):
        plan['errors'].append("저장할 파일 이름이 서로 겹칩니다: " + ", ".join(f['filename'] for f in plan['files']))
    if plan['driver'] and field_problem(plan['driver'], 'driver'):
        plan['errors'].append(field_problem(plan['driver'], 'driver'))
    errs, warns = check_rows(plan['rows'])
    plan['errors'] += errs
    plan['warnings'] += warns
    if total > 1:
        plan['warnings'].append(f"목적지가 {plan['n_dest']}줄이라 12줄씩 {total}개 파일({', '.join(f['filename'] for f in plan['files'])})로 나눠 저장합니다.")
    for f in plan['files']:
        if f['exists']:
            plan['warnings'].append(f"'{f['filename']}' 파일이 이미 있습니다. 저장하면 덮어씁니다. (옛 파일은 백업 폴더에 복사됩니다)")
    expected = {f['filename'] for f in plan['files']}
    others = sorted({i['filename'] for i in sources['same']} - expected)
    if others:
        plan['warnings'].append(f"같은 날짜의 다른 이름 일지가 이미 있습니다: {', '.join(others)} (같은 날짜 일지가 겹칠 수 있으니 확인하세요)")
    return plan


def time_summary(plan):
    """확인 창·미리보기에 보여 줄 시간 목록: ['출발 06:00 (H17)', '도착 18:00 (I21)', ...] (장이 여러 개면 장 순서대로)"""
    return [f"{'출발' if kind == 'dep' else '도착'} {hhmm} ({addr})" for f in plan['files'] for addr, hhmm, kind in f['time_cells']]


def plan_text(plan):
    """확인 창에 보여 줄 저장 내용 (칸 안의 줄바꿈은 ' / ' 로 보여 준다)"""
    lines = [f"저장 위치: {plan['target_dir']}",
             "저장 파일: " + ", ".join(f['filename'] for f in plan['files']) + (f"  (총 {plan['n_files']}개)" if plan['n_files'] > 1 else ''),
             f"일지 날짜(A7): {plan['date_text']}", f"차량번호: {one_line(plan['car_cell'])}", f"승차자: {one_line(plan['rider']) or '(없음)'}", f"운전원: {one_line(plan['driver']) or '(없음)'}" if plan.get('driver') is not None else "운전원: (일지 그대로)",
             "시간: " + (" / ".join(time_summary(plan)) or '(없음)'),
             f"목적지 {plan['n_dest']}줄 / 용무 {sum(1 for p, _t in plan['rows'] if p)}줄", f"기준 일지: {plan['source']['filename']} ({plan['source']['date']})"]
    for i, (p, t) in enumerate(plan['rows'], 1):
        if p or t:
            lines.append(f"  {i:>2}. {one_line(p) or '-'}  →  {one_line(t) or '-'}")
    return "\n".join(lines)


# ---------------------------------------------------------------------
# 시트에 쓰기
# ---------------------------------------------------------------------
def clear_addresses():
    """새 일지에서 비울 칸 주소 목록 (승차자 칸은 뒤에서 값을 쓰므로 제외)"""
    first, n = int(cfg('JOURNAL_FIRST_ROW')), int(cfg('JOURNAL_ROWS'))
    keep = cfg('JOURNAL_RIDER_CELL').upper()
    out = list(cfg('JOURNAL_CLEAR_CELLS'))
    for r in range(first, first + n):
        for col in cfg('JOURNAL_CLEAR_COLS'):
            if f"{col}{r}" != keep:
                out.append(f"{col}{r}")
    return out


def fill_sheet(ws, plan, f):
    """ws 는 clear(주소) / set_text(주소, 글자, align) / set_time(주소, 'HH:MM', align) 를 가진 시트(ComJournalSheet 등), f 는 plan['files'] 의 한 파일.
    값은 '글자'로 쓴다(엑셀이 '3-5' 를 날짜로, '2026년 10월 30일' 을 날짜 값으로 바꿔 버리는 것을 막으려고 칸 서식을 글자로 지정한 뒤 쓴다).
    차량번호·승차자·용무·목적지는 입력한 줄바꿈 그대로 쓰고, 칸마다 정한 가로 맞춤 + 세로 가운데 + 자동 줄 바꿈을 지정한다.
    출발·도착은 줄마다 진짜 시간 값(hh:mm 서식)으로 쓴다."""
    align = cfg('JOURNAL_ALIGN')
    first_ = int(cfg('JOURNAL_FIRST_ROW'))
    will_write = {cfg('JOURNAL_DATE_CELL').upper(), cfg('JOURNAL_CAR_CELL').upper()}      # 어차피 새 값으로 덮어쓸 칸은 먼저 비우지 않는다 (병합된 칸을 비우는 데 칸마다 0.2초 넘게 걸린다)
    if plan['rider']:
        will_write.add(cfg('JOURNAL_RIDER_CELL').upper())
    if plan.get('driver'):
        will_write.add(cfg('JOURNAL_DRIVER_CELL').upper())
    for i_, (p_, t_) in enumerate(f['rows']):
        if p_:
            will_write.add(f"{cfg('JOURNAL_PURPOSE_COL')}{first_ + i_}".upper())
        if t_:
            will_write.add(f"{cfg('JOURNAL_DEST_COL')}{first_ + i_}".upper())
    will_write.update(a_.upper() for a_, _h, _k in f['time_cells'])
    to_clear = [a_ for a_ in clear_addresses() if a_.upper() not in will_write]
    if hasattr(ws, 'clear_many'):
        ws.clear_many(to_clear)                                         # 칸마다 따로 비우면 엑셀을 수백 번 부르게 되어 느리다: 덩어리로 비운다
    else:
        for addr in to_clear:
            ws.clear(addr)
    if hasattr(ws, 'format_many'):                                      # 같은 서식을 쓸 칸들은 한 번에 지정한다 (값은 아래에서 칸마다 넣는다)
        ind_ = cfg('JOURNAL_DEST_INDENT')
        pur = [f"{cfg('JOURNAL_PURPOSE_COL')}{first_ + i}" for i, (p, t) in enumerate(f['rows']) if p]
        dst = [f"{cfg('JOURNAL_DEST_COL')}{first_ + i}" for i, (p, t) in enumerate(f['rows']) if t]
        emp = [f"{cfg('JOURNAL_DEST_COL')}{first_ + i}" for i, (p, t) in enumerate(f['rows']) if not t]
        ws.format_many(pur, number_format='@', align=align['purpose'])
        ws.format_many(dst, number_format='@', align=align['dest'], indent=ind_)
        if ind_ is not None and align['dest'] == 'left':
            ws.format_many(emp, align='left', indent=ind_, wrap=False, vcenter=False)
        ws.format_many([a_ for a_, _h, _k in f['time_cells']], number_format=cfg('JOURNAL_TIME_FORMAT'), align=align.get('time', 'center'), wrap=False)
    ws.set_text(cfg('JOURNAL_DATE_CELL'), plan['date_text'])
    ws.set_text(cfg('JOURNAL_CAR_CELL'), plan['car_cell'], align=align['car'])
    if plan['rider']:
        ws.set_text(cfg('JOURNAL_RIDER_CELL'), plan['rider'], align=align['rider'])
    else:
        ws.clear(cfg('JOURNAL_RIDER_CELL'))
    if plan.get('driver') is not None:
        if plan['driver']:
            ws.set_text(cfg('JOURNAL_DRIVER_CELL'), plan['driver'], align=align.get('driver', 'center'))
        else:
            ws.clear(cfg('JOURNAL_DRIVER_CELL'))
    first = int(cfg('JOURNAL_FIRST_ROW'))
    for i, (p, t) in enumerate(f['rows']):
        if p:
            ws.set_text(f"{cfg('JOURNAL_PURPOSE_COL')}{first + i}", p, align=align['purpose'])
        daddr = f"{cfg('JOURNAL_DEST_COL')}{first + i}"
        ind = cfg('JOURNAL_DEST_INDENT')
        if t:
            ws.set_text(daddr, t, align=align['dest'], **({} if ind is None else {'indent': ind}))   # 목적지만 들여쓰기를 맞춘다
        elif ind is not None and hasattr(ws, 'set_indent'):
            ws.set_indent(daddr, ind, align['dest'])                    # 글자가 없는 줄도 같은 들여쓰기로 맞춘다 (다음 일지가 이 파일을 기준으로 삼아도 들여쓰기가 이어지지 않게)
    for addr, hhmm, _kind in f['time_cells']:
        ws.set_time(addr, hhmm, align=align.get('time', 'center'))


_XL_ALIGN = {'left': -4131, 'center': -4108, 'right': -4152}      # 엑셀 xlLeft / xlCenter / xlRight
_XL_VCENTER = -4108


class ComJournalSheet:
    """엑셀(COM) 시트를 fill_sheet 가 쓰는 모양으로 감싼다. 병합된 칸을 알아서 다룬다.
    - clear / clear_many: 병합된 칸이면 병합 범위 전체를 비운다 (병합 범위의 일부만 비우면 엑셀이 '병합된 셀의 일부를 변경할 수 없습니다' 라며 멈춘다)
    - format_many: 같은 서식을 쓸 칸들에 서식을 한 번에 지정한다. 지정한 칸은 set_text / set_time 이 서식 없이 값만 넣는다.
    - set_text / set_time: 병합 범위의 맨 왼쪽 위 칸에만 쓴다. 병합 범위의 다른 칸에 쓰라고 하면 다른 줄 값을 덮어쓰지 않도록 어느 칸인지 알려 주고 멈춘다.
    - 어떤 칸에서 오류가 나든 그 칸 주소를 문구에 넣는다.
    - 단계마다 걸린 시간을 LAST_TIMING('· ...' 항목)에 모아 어느 동작이 느린지 볼 수 있게 한다."""

    area_cache = None                                                   # 한 번 저장하는 동안 같은 기준 일지에서 복사한 파일들은 병합 모양이 같으므로, 한 번 알아낸 병합 범위를 다시 묻지 않는다

    def __init__(self, ws):
        self.ws = ws
        self.done = set()                                               # format_many 로 서식을 이미 지정한 칸

    @staticmethod
    def _chunks(addrs, limit=200):
        """여러 칸 주소를 쉼표로 이어 한 번에 부를 수 있게 묶는다 (엑셀은 주소 글자 수가 255자를 넘으면 안 된다)."""
        cur, size = [], 0
        for a in addrs:
            if cur and size + len(a) + 1 > limit:
                yield cur
                cur, size = [], 0
            cur.append(a)
            size += len(a) + 1
        if cur:
            yield cur

    def _areas(self, addrs):
        """각 칸을 '병합 범위 전체' 주소로 바꾼다 (중복 제거). 범위의 위치·크기로 주소를 직접 만든다."""
        from openpyxl.utils import get_column_letter
        t = _time.monotonic()
        cache = ComJournalSheet.area_cache
        out, seen = [], set()
        for a in addrs:
            ad = cache.get(a) if cache is not None else None
            if ad is None:
                try:
                    rg = self.ws.Range(a)
                    if rg.MergeCells:
                        ar = rg.MergeArea
                        r1, c1 = int(ar.Row), int(ar.Column)
                        r2, c2 = r1 + int(ar.Rows.Count) - 1, c1 + int(ar.Columns.Count) - 1
                        ad = f"{get_column_letter(c1)}{r1}" + ('' if (r1, c1) == (r2, c2) else f":{get_column_letter(c2)}{r2}")
                    else:
                        ad = a
                except Exception as e:
                    ad = a
                    k = '· 병합 범위 확인 실패(' + re.sub(r'\s+', ' ', str(e))[-40:] + ')'
                    LAST_TIMING[k] = LAST_TIMING.get(k, 0.0)
                if cache is not None:
                    cache[a] = ad
            if ad not in seen:
                seen.add(ad)
                out.append(ad)
        _tick('· 칸 찾기', t)
        return out

    @staticmethod
    def _blocks(areas):
        """병합 범위 주소들을 '같은 열 범위가 위아래로 이어진 덩어리'로 합친다 -> [(덩어리 주소, [들어 있는 범위 주소...]), ...]."""
        from openpyxl.utils import get_column_letter, range_boundaries
        rects, plain = [], []
        for a in areas:
            try:
                c1, r1, c2, r2 = range_boundaries(a)
                rects.append((c1, r1, c2, r2, [a]))
            except Exception:
                plain.append(a)
        merged = []
        for c1, r1, c2, r2, mem in sorted(rects, key=lambda r: (r[0], r[2], r[1])):
            if merged and merged[-1][0] == c1 and merged[-1][2] == c2 and r1 == merged[-1][3] + 1:
                merged[-1][3] = r2
                merged[-1][4] = merged[-1][4] + mem
            else:
                merged.append([c1, r1, c2, r2, mem])
        out = []
        for c1, r1, c2, r2, mem in merged:
            a1, a2 = f"{get_column_letter(c1)}{r1}", f"{get_column_letter(c2)}{r2}"
            out.append((a1 if a1 == a2 else f"{a1}:{a2}", mem))
        for a in plain:
            out.append((a, [a]))
        return out

    def clear_many(self, addrs):
        """병합 범위 단위로 알아낸 뒤, 위아래로 이어진 덩어리마다 한 번에 비운다. 안 되는 덩어리만 예전처럼 칸마다 비우고, 어느 덩어리가 왜 안 됐는지 시간 줄에 남긴다."""
        if not addrs:
            return
        for block, members in self._blocks(self._areas(addrs)):
            t = _time.monotonic()
            try:
                self.ws.Range(block).ClearContents()
                _tick('· 칸 비우기', t)
            except Exception as e:
                why = re.sub(r'\s+', ' ', str(e))[-40:]
                k = f'· 덩어리 {block} 비우기 실패({why})'
                LAST_TIMING[k] = LAST_TIMING.get(k, 0.0) + (_time.monotonic() - t)
                for a in members:
                    self.clear(a, key='· 칸 비우기(칸마다)')

    def clear(self, addr, key='· 칸 비우기'):
        t = _time.monotonic()
        try:
            rg = self.ws.Range(addr)
            if rg.MergeCells:
                rg.MergeArea.ClearContents()
            else:
                rg.ClearContents()
        except Exception as e:
            raise JournalError(f"{addr} 칸을 비우지 못했습니다: {e}")
        finally:
            _tick(key, t)

    def format_many(self, addrs, number_format=None, align=None, indent=None, wrap=True, vcenter=True):
        """addrs 칸들에 같은 서식(글자/시간 서식·자동 줄 바꿈·가로 맞춤·세로 가운데·들여쓰기)을 한 번에 지정한다. 안 되면 그 칸들은 예전처럼 칸마다 지정한다."""
        for chunk in self._chunks([a for a in addrs if a]):
            t = _time.monotonic()
            try:
                rg = self.ws.Range(','.join(chunk))
                if number_format:
                    rg.NumberFormat = number_format
                if align:
                    if wrap:
                        rg.WrapText = True
                    rg.HorizontalAlignment = _XL_ALIGN[align]
                    if vcenter:
                        rg.VerticalAlignment = _XL_VCENTER
                    if indent is not None and align == 'left':
                        for _ in range(2):
                            rg.IndentLevel = int(indent)
                            if int(self.ws.Range(chunk[0]).IndentLevel) == int(indent):
                                break
                self.done.update(chunk)
            except Exception:
                pass
            _tick('· 서식 묶음', t)

    def _range(self, addr):
        t = _time.monotonic()
        rg = self.ws.Range(addr)
        if rg.MergeCells:
            area = rg.MergeArea
            if (area.Row, area.Column) != (rg.Row, rg.Column):
                raise JournalError(f"{addr} 칸은 병합된 칸({area.Address(False, False)})의 일부라 따로 쓸 수 없습니다. 병합 범위의 맨 왼쪽 위 칸에만 쓸 수 있습니다.")
        _tick('· 칸 찾기', t)
        return rg

    def set_indent(self, addr, indent, align='left'):
        """칸의 왼쪽 들여쓰기를 indent 로 맞춘다 (왼쪽 맞춤일 때만 지정할 수 있다). 지정한 값으로 바뀌지 않았으면 한 번 더 지정한다."""
        if addr in self.done:
            return
        try:
            rg = self._range(addr)
            if align != 'left':
                return
            t = _time.monotonic()
            rg.HorizontalAlignment = _XL_ALIGN['left']
            for _ in range(2):
                rg.IndentLevel = int(indent)
                if int(rg.IndentLevel) == int(indent):
                    break
            _tick('· 들여쓰기', t)
        except JournalError:
            raise
        except Exception as e:
            raise JournalError(f"{addr} 칸의 들여쓰기를 맞추지 못했습니다: {e}")

    def set_text(self, addr, text, align=None, indent=None):
        try:
            if addr in self.done:                                       # 서식은 이미 지정했으니 값만 넣는다
                t = _time.monotonic()
                self.ws.Range(addr).Value2 = text
                _tick('· 값 넣기', t)
                return
            rg = self._range(addr)
            t = _time.monotonic()
            rg.NumberFormat = '@'                                       # 글자 서식 먼저: 그래야 날짜·숫자처럼 보이는 글자가 값으로 바뀌지 않는다
            t = _tick('· 글자 서식', t)
            if align:
                rg.WrapText = True                                      # 입력한 줄바꿈이 보이도록 자동 줄 바꿈
                rg.HorizontalAlignment = _XL_ALIGN[align]               # 프로그램 입력 칸과 같은 가로 맞춤
                rg.VerticalAlignment = _XL_VCENTER                      # 세로는 가운데
                t = _tick('· 줄바꿈·맞춤', t)
                if indent is not None and align == 'left':
                    for _ in range(2):                                  # 왼쪽 들여쓰기: 칸에 걸려 있으면 그만큼 덜 들어가 줄이 한 번 더 바뀐다. 지정한 값으로 안 바뀌면 한 번 더 지정
                        rg.IndentLevel = int(indent)
                        if int(rg.IndentLevel) == int(indent):
                            break
                    t = _tick('· 들여쓰기', t)
            rg.Value2 = text
            _tick('· 값 넣기', t)
        except JournalError:
            raise
        except Exception as e:
            raise JournalError(f"{addr} 칸에 쓰지 못했습니다: {e}")

    def set_time(self, addr, hhmm, align='center'):
        """시간 칸: 시간 서식(hh:mm)을 먼저 지정하고 '하루 중 비율'(06:00 = 0.25)로 써서 진짜 시간 값이 되게 한다."""
        try:
            if addr in self.done:
                t = _time.monotonic()
                self.ws.Range(addr).Value2 = _minutes(hhmm) / 1440.0
                _tick('· 시간 칸', t)
                return
            rg = self._range(addr)
            t = _time.monotonic()
            rg.NumberFormat = cfg('JOURNAL_TIME_FORMAT')
            rg.HorizontalAlignment = _XL_ALIGN[align]
            rg.VerticalAlignment = _XL_VCENTER
            rg.Value2 = _minutes(hhmm) / 1440.0
            _tick('· 시간 칸', t)
        except JournalError:
            raise
        except Exception as e:
            raise JournalError(f"{addr} 칸에 쓰지 못했습니다: {e}")


def verify_file(path, plan, f):
    """저장된 파일을 다시 읽어 확인. 맞으면 None, 틀리면 문구"""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        cache = {}                                                      # 시트를 한 번만 읽어 둔다. 읽기 전용 시트는 칸을 하나씩 꺼낼 때마다 처음부터 훑어 느리다
        for row_ in ws.iter_rows():
            for c_ in row_:
                v_ = getattr(c_, 'value', None)
                if v_ is not None:
                    cache[c_.coordinate.upper()] = v_
        def get(addr):
            return _to_text(cache.get(addr.upper()))
        if get(cfg('JOURNAL_DATE_CELL')) != plan['date_text']:
            return f"{cfg('JOURNAL_DATE_CELL')} 칸이 '{get(cfg('JOURNAL_DATE_CELL'))}' 입니다. (기록하려던 값 '{plan['date_text']}')"
        if get(cfg('JOURNAL_CAR_CELL')) != plan['car_cell']:
            return f"{cfg('JOURNAL_CAR_CELL')} 칸(차량번호)이 '{one_line(get(cfg('JOURNAL_CAR_CELL')))}' 입니다."
        if get(cfg('JOURNAL_RIDER_CELL')) != plan['rider']:
            return f"{cfg('JOURNAL_RIDER_CELL')} 칸(승차자)이 '{one_line(get(cfg('JOURNAL_RIDER_CELL')))}' 입니다."
        if plan.get('driver') is not None and get(cfg('JOURNAL_DRIVER_CELL')) != plan['driver']:
            return f"{cfg('JOURNAL_DRIVER_CELL')} 칸(운전원)이 '{one_line(get(cfg('JOURNAL_DRIVER_CELL')))}' 입니다."
        first = int(cfg('JOURNAL_FIRST_ROW'))
        for i, (p, t) in enumerate(f['rows']):
            for col, want in ((cfg('JOURNAL_PURPOSE_COL'), p), (cfg('JOURNAL_DEST_COL'), t)):
                got = get(f"{col}{first + i}")
                if got != want:
                    return f"{col}{first + i} 칸이 '{one_line(got)}' 입니다. (기록하려던 값 '{one_line(want)}')"
        time_cells = set()
        for addr, hhmm, kind in f['time_cells']:
            time_cells.add(addr.upper())
            got = _cell_minutes(cache.get(addr.upper()))
            if got != _minutes(hhmm):
                return f"{addr} 칸({'출발' if kind == 'dep' else '도착'} 시간)이 '{_fmt_minutes(got) or get(addr)}' 입니다. (기록하려던 값 '{hhmm}')"
        written = {cfg('JOURNAL_DATE_CELL').upper(), cfg('JOURNAL_CAR_CELL').upper(), cfg('JOURNAL_RIDER_CELL').upper(), cfg('JOURNAL_DRIVER_CELL').upper()} | time_cells
        for addr in clear_addresses():                                  # 용무·목적지 열은 위에서 값까지 확인했으므로 나머지 비울 칸만 본다 (시간 칸은 쓴 칸만 제외)
            if addr.upper() in written or _split_addr(addr)[0] in (cfg('JOURNAL_PURPOSE_COL').upper(), cfg('JOURNAL_DEST_COL').upper()):
                continue
            if get(addr):
                return f"{addr} 칸이 비워지지 않았습니다. ('{get(addr)}')"
        for addr in cfg('JOURNAL_CLEAR_CELLS'):
            if get(addr):
                return f"{addr} 칸이 비워지지 않았습니다. ('{get(addr)}')"
        return None
    finally:
        wb.close()


def saved_dest_indent(path):
    """저장한 일지 파일의 첫 목적지 칸(예: C17)의 왼쪽 들여쓰기 칸 수. 읽지 못하면 None.
    저장 직후 안내 창에 보여 줘서, 엑셀이 실제로 어떤 값으로 저장했는지 바로 확인할 수 있게 한다."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path)
        try:
            c = wb.worksheets[0][f"{cfg('JOURNAL_DEST_COL')}{int(cfg('JOURNAL_FIRST_ROW'))}"]
            return int(c.alignment.indent or 0)
        finally:
            wb.close()
    except Exception:
        return None


def _inside(path, base):
    p, b = os.path.normcase(os.path.abspath(path)), os.path.normcase(os.path.abspath(base))
    return p == b or p.startswith(b.rstrip('\\/') + os.sep)


def backup_existing(target):
    """덮어쓰기 전에 옛 파일을 백업 폴더(운행거리 파일과 같은 폴더 안)에 복사한다. 그 폴더가 일지 폴더 안이면 계산 대상에 끼므로 쓰지 않고 오류."""
    folder = os.path.join(os.path.dirname(os.path.abspath(settings.FILES['mileage_file'])), cfg('JOURNAL_BACKUP_DIRNAME'))
    if _inside(folder, settings.TARGET_BASE_DIR):
        raise JournalError(f"백업 폴더({folder})가 일지 폴더 안이라 덮어쓸 수 없습니다. 옛 파일을 직접 옮기거나 지운 뒤 다시 시도하세요.")
    os.makedirs(folder, exist_ok=True)
    stem = os.path.splitext(os.path.basename(target))[0]
    car = os.path.basename(os.path.dirname(target))
    dst = os.path.join(folder, f"{car}_{stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    n = 1
    while os.path.exists(dst):
        dst = os.path.join(folder, f"{car}_{stem}_{datetime.now():%Y%m%d_%H%M%S}_{n}.xlsx")
        n += 1
    shutil.copy2(target, dst)
    return dst


LAST_TIMING = {}                                                    # 마지막 저장의 단계별 걸린 시간(초). 안내 창에 보여 줘서 어느 단계가 느린지 알 수 있게 한다


def _tick(key, t0):
    LAST_TIMING[key] = LAST_TIMING.get(key, 0.0) + (_time.monotonic() - t0)
    return _time.monotonic()


def create_journal(plan, holder=None):
    """새 일지 파일(들)을 만든다 -> (저장한 경로 목록, 덮어쓰기 전 백업 경로 목록). holder(fillup_io.ExcelHolder)를 주면 그 엑셀을 재사용해 더 빠르다.
    파일마다 임시 파일(~작성중_...)에서 완성·확인하고, 모두 성공한 뒤에야 최종 이름으로 바꾼다. 하나라도 실패하면 임시 파일을 모두 지우고 아무것도 바꾸지 않는다."""
    if plan['errors']:
        raise JournalError("\n".join(plan['errors']))
    src = plan['source_path']
    if not os.path.exists(src):
        raise JournalError(f"기준 일지를 찾을 수 없습니다: {src}")
    if not os.path.isdir(plan['target_dir']):
        raise JournalError(f"저장 폴더가 없습니다: {plan['target_dir']}")
    LAST_TIMING.clear()
    ComJournalSheet.area_cache = {}                                     # 이번 저장에서 같은 기준 일지를 복사한 파일들끼리만 병합 범위를 공유한다
    own = holder is None
    if own:
        holder = fillup_io.ExcelHolder()                                # 파일이 여러 개여도 엑셀은 한 번만 띄운다
    tmps = []
    try:
        t = _time.monotonic()
        was_alive = holder.alive
        holder.app                                                      # 엑셀을 (아직 안 띄웠다면) 여기서 띄운다: 걸린 시간을 따로 잰다
        t = _tick('엑셀 띄우기' if not was_alive else '엑셀 확인', t)
        for f in plan['files']:
            tmp = os.path.join(os.path.dirname(f['target_path']), '~작성중_' + f['filename'])
            if os.path.exists(tmp):
                os.remove(tmp)
            shutil.copy2(src, tmp)
            tmps.append((tmp, f))
            os.chmod(tmp, stat.S_IREAD | stat.S_IWRITE)                 # 기준 일지가 읽기 전용이어도 복사본은 쓸 수 있게
            t = _tick('임시 파일 복사', t)

            def work(wb, ws, f=f):
                app, old = None, {}
                try:                                                    # 쓰는 동안만 화면 갱신·계산·이벤트를 끈다 (칸을 바꿀 때마다 엑셀이 다시 계산·그리는 시간을 줄인다)
                    app = wb.Application
                    for name, val in (('ScreenUpdating', False), ('EnableEvents', False), ('Calculation', -4135)):
                        try:
                            old[name] = getattr(app, name)
                            setattr(app, name, val)
                        except Exception:
                            old.pop(name, None)
                    t1 = _time.monotonic()
                    fill_sheet(ComJournalSheet(ws.ws), plan, f)
                    t1 = _tick('칸 쓰기', t1)
                    wb.Save()
                    _tick('엑셀 저장', t1)
                finally:
                    for name, val in old.items():                       # 재사용하는 엑셀이므로 반드시 원래대로 돌려 놓는다
                        try:
                            setattr(app, name, val)
                        except Exception:
                            pass
            before = sum(LAST_TIMING.get(k, 0.0) for k in ('칸 쓰기', '엑셀 저장'))
            t_run = _time.monotonic()
            fillup_io._run_in_excel(tmp, False, work, holder)
            spent = _time.monotonic() - t_run
            inner = sum(LAST_TIMING.get(k, 0.0) for k in ('칸 쓰기', '엑셀 저장')) - before
            LAST_TIMING['파일 열기·닫기'] = LAST_TIMING.get('파일 열기·닫기', 0.0) + max(0.0, spent - inner)
            t = _time.monotonic()
            bad = verify_file(tmp, plan, f)
            t = _tick('저장 후 확인', t)
            if bad:
                raise JournalError(f"저장 후 확인에 실패했습니다 ({f['filename']}): {bad}")
        t = _time.monotonic()
        backups = [backup_existing(f['target_path']) for _t, f in tmps if os.path.exists(f['target_path'])]     # 덮어쓰기 전 백업은 이름을 바꾸기 전에 모두 끝낸다
        t = _tick('옛 파일 백업', t)
        for tmp, f in tmps:
            os.replace(tmp, f['target_path'])
        _tick('이름 바꾸기', t)
        return [f['target_path'] for _t, f in tmps], backups
    except BaseException:
        for tmp, _f in tmps:
            try:
                if os.path.exists(tmp):
                    os.remove(tmp)
            except OSError:
                pass
        raise
    finally:
        ComJournalSheet.area_cache = None
        if own:
            holder.close()
