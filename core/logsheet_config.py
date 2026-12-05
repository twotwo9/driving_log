# -*- coding: utf-8 -*-
"""logsheet_config.py - 통합 출력 설정값 한 곳

[역할] 통합 출력의 모든 설정값(경로, 읽기 시작, 옵션, 열 이름, 서식 상수)과 로그 출력 연결, 설정값을 바꾸는 함수를 둔다.
       다른 logsheet_*.py 와 화면은 이 모듈을 `import logsheet_config as C` 로 불러 C.이름 으로 읽고 쓴다. (값이 바뀌어도 항상 최신 값을 본다)
       사용자가 바꾸는 기본값은 settings.py 의 REPORT_* 에 있고, 여기는 그 값을 받아 시작값으로 쓴다.
[이 파일을 고치는 경우] 열 이름, 서식, 파일 이름 규칙 같은 내부 상수를 바꿀 때. (사용자 기본값은 settings.py)
[불러다 쓰는 파일] logsheet_util / read / out / run / console, ui_report*.py
[이 파일이 부르는 파일] settings.py
[참고] 통합 출력(차량운행일지 전체 시트 -> 결과 엑셀)의 백엔드이다. 화면(tkinter)은 전혀 모른다. 설정값은 logsheet_config 한 곳(C.이름)에 둔다.
"""
import os
import re
import settings
from openpyxl.styles import PatternFill, Alignment, Border, Side


# ============================================================
# 설정 (GUI에서 바꾸면 이 값들이 덮어써집니다. GUI 없이 쓸 때만 직접 수정)
# ============================================================
TARGET_PATH = ""      # 비워 두면 default_paths() 가 채운다 (설정 창을 열 때)
OUTPUT_PATH = ""      # 비워 두면 default_paths() 가 채운다 (설정 창을 열 때)

# ----- 출력 방식 -----  "fresh"(새로 쓰기) / "append"(이어쓰기)
OUTPUT_MODE = settings.REPORT_OUTPUT_MODE

# ----- 출력할 차량 / 날짜 구간 선택 -----
OUTPUT_VEHICLES = None        # None이면 전체. 예) ["4474", "1799"]
OUTPUT_DATE_FROM = None       # None이면 제한 없음. 예) "2026-11-01"
OUTPUT_DATE_TO = None
INTERACTIVE_SELECT = False    # 콘솔(--cli) 실행 때만 True (질문으로 고름). 설정 창에서는 항상 꺼짐

# ----- 읽기 시작 시점 -----
START_YEAR = settings.REPORT_START_YEAR
START_MONTH = settings.REPORT_START_MONTH
START_DAY = settings.REPORT_START_DAY              # None이면 해당 월 1일부터, 숫자면 그 날짜부터 (월이 있어야 함)

INCLUDE_NO_DATE = settings.REPORT_INCLUDE_NO_DATE        # 날짜를 끝내 알 수 없는 기록 포함 여부
DATE_A7_ONLY = settings.REPORT_DATE_A7_ONLY           # 날짜를 날짜 셀에서만 읽음
FALLBACK_FROM_FILENAME = settings.REPORT_FALLBACK_FROM_FILENAME # 날짜 셀이 비면 파일명의 날짜/차량번호 사용
MERGE_SAME_DAY = settings.REPORT_MERGE_SAME_DAY         # 같은 차량+같은 날짜 1건으로 합침
KEEP_DUPLICATES = settings.REPORT_KEEP_DUPLICATES        # 용무/목적지 중복 그대로 포함
INCLUDE_CONTINUATION_SHEETS = settings.REPORT_INCLUDE_CONTINUATION_SHEETS   # 라벨 없는 이어지는 장도 읽기
INHERIT_FROM_GROUP = settings.REPORT_INHERIT_FROM_GROUP     # 빈 날짜/차량번호를 같은 파일 묶음 값으로 채움
JOIN_SEP = settings.REPORT_JOIN_SEP               # 용무/목적지를 한 셀에 이어붙일 때 구분자

# ----- 일지 부족 구간 표시 -----
MARK_INCOMPLETE = settings.REPORT_MARK_INCOMPLETE        # False면 색 표시 안 함
INCOMPLETE_RGB = settings.REPORT_INCOMPLETE_RGB     # 표시 색 (RRGGBB). GUI에서 선택
INCOMPLETE_OVERRIDES_YELLOW = settings.REPORT_INCOMPLETE_OVERRIDES_YELLOW   # 노란색(이번 회차 표시) 줄과 겹칠 때 덮어쓸지 여부

# ----- 마지막 행 표시 -----  결과 엑셀 시트 맨 아래 데이터 줄 하나를 엷은 색으로 칠한다. (그 줄이 일지 부족 구간으로 표시되는 줄이면 일지 부족 색이 우선, 노란색 줄은 그대로 둔다)
# 기본값을 바꾸려면 settings.py 에 REPORT_MARK_LAST_ROW = True/False, REPORT_LAST_ROW_RGB = 'DDEBF7' 을 적는다. (없으면 아래 기본값)
MARK_LAST_ROW = bool(getattr(settings, "REPORT_MARK_LAST_ROW", True))
LAST_ROW_RGB = str(getattr(settings, "REPORT_LAST_ROW_RGB", "DDEBF7")).lstrip("#").upper()
if not re.fullmatch(r"[0-9A-F]{6}", LAST_ROW_RGB):
    LAST_ROW_RGB = "DDEBF7"
# 마지막 행 색 목록 (일지 부족 색 목록과 겹치지 않는 엷은 색. 이 색들은 다음 실행 때 옛 마지막 행에서 지워진다)
LAST_ROW_COLOR_PRESETS = [
    ("엷은 파랑 (기본)", "DDEBF7"),
    ("엷은 초록", "E2EFDA"),
    ("엷은 주황", "FCE4D6"),
    ("엷은 보라", "E4DFEC"),
    ("엷은 회색", "EDEDED"),
]

# GUI 색상 콤보박스 목록 (노란색 FFFF00은 이어쓰기 표시와 겹치므로 제외)
COLOR_PRESETS = [
    ("주황 (기본)", "FFA500"),
    ("빨강", "FF6B6B"),
    ("분홍", "FFB6C1"),
    ("연두", "90EE90"),
    ("하늘", "87CEEB"),
    ("보라", "DDA0DD"),
    ("회색", "D3D3D3"),
]
NO_MARK_LABEL = "표시 안 함"
CUSTOM_PICK_LABEL = "직접 선택…"
YELLOW_RGB = "FFFF00"

# GUI 구역 제목 배경색 (엷은 회색) / 글자색
TITLE_BG = "#E4E4E4"
TITLE_FG = "#1A1A1A"
DEFAULT_TITLE_STYLE = {"bg": TITLE_BG.lstrip("#"), "fg": TITLE_FG.lstrip("#"),
                       "size": None, "bold": True}
TITLE_SIZE_MIN, TITLE_SIZE_MAX = 6, 40
TITLE_COLOR_PRESETS = [
    ("엷은 회색 (배경 기본)", "E4E4E4"), ("흰색", "FFFFFF"), ("연한 파랑", "DCE9F7"),
    ("연한 초록", "DFF0D8"), ("연한 노랑", "FFF8DC"), ("연한 분홍", "FADADD"),
    ("거의 검정 (글씨 기본)", "1A1A1A"), ("검정", "000000"), ("진한 회색", "555555"),
    ("진한 파랑", "1F3A93"), ("진한 초록", "1B5E20"), ("진한 빨강", "B00020"),
]
# 설정 창 탭 구분용 배너 색 (탭마다 다른 색)
TAB_EXCEL_BANNER = "#2F5D8A"     # 열 너비(엑셀 결과) - 파랑
TAB_SCREEN_BANNER = "#2E7D32"    # 구역 제목 스타일(프로그램 화면) - 초록

DATE_CELL = settings.REPORT_DATE_CELL

FILENAME_PATTERNS = [
    r"^\d{1,2}\s*월\s*\d{1,2}\s*일",
    r"^\d{4}[-.]\d{1,2}[-.]\d{1,2}",
]
EXT_RE = re.compile(r"\.(?:xlsx|xlsm)(?:-\d+)?$", re.IGNORECASE)

REMOVE_INVALID_ROWS = False   # append 방식에서만 동작
INCLUDE_HIDDEN_SHEETS = settings.REPORT_INCLUDE_HIDDEN_SHEETS
DATE_SCAN_ROWS = 15

FALLBACK_HEADER_ROW = 15
FALLBACK_PURPOSE_COL = 2   # B열
FALLBACK_DEST_COL = 3      # C열

STOP_PREFIXES = ("비고", "결재", "확인", "서명", "담당", "팀장", "소장", "작성", "합계")

# ----- 출력 서식 -----
FONT_SIZE = 10
YELLOW_FILL = PatternFill(start_color=YELLOW_RGB, end_color=YELLOW_RGB, fill_type="solid")
INCOMPLETE_FILL = PatternFill(start_color=INCOMPLETE_RGB, end_color=INCOMPLETE_RGB, fill_type="solid")
LAST_ROW_FILL = PatternFill(start_color=LAST_ROW_RGB, end_color=LAST_ROW_RGB, fill_type="solid")
NO_FILL = PatternFill(fill_type=None)
HEADER_FILL = PatternFill(start_color="B2DFEE", end_color="B2DFEE", fill_type="solid")
CENTER = Alignment(horizontal="center", vertical="center")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
HEADER_HEIGHT = 30

THICK_SIDE = Side(border_style="medium", color="000000")
BASE_BORDER = Border()

SCROLL_CONTEXT_ROWS = 15

HEADERS = [
    "파일명", "시트명", "연번", "차량번호", "날짜",
    "금일누계(km)", "전일누계(km)", "운행계(km)", "전일잔량(L)",
    "급유량(L)", "소비량(L)", "잔량(L)",
    "용무", "목적지(개수)",
    "구간거리(km)", "운행일수",
    "목적지"
]

UPDATE_SKIP_HEADERS = {"파일명", "시트명", "연번", "구간거리(km)", "운행일수"}
HIDDEN_HEADERS = ["파일명", "시트명", "용무"]
GROUP_RANGE = ("전일누계(km)", "잔량(L)")
COMMA_HEADERS = ["금일누계(km)", "전일누계(km)", "운행계(km)", "구간거리(km)"]
DECIMAL_HEADERS = ["전일잔량(L)", "소비량(L)", "잔량(L)"]

FIXED_WIDTH_COLS = {
    "연번": 8, "차량번호": 11, "소비량(L)": 10, "잔량(L)": 10,
    "구간거리(km)": 8, "운행일수": 8,
    "목적지": 75,
}
DEFAULT_FIXED_WIDTH_COLS = dict(FIXED_WIDTH_COLS)
COL_WIDTH_MIN, COL_WIDTH_MAX = 3, 150

CENTER_RANGE = ("연번", "목적지(개수)")
FREEZE_AFTER = "차량번호"

VEHICLE_NUMBERS = list(settings.REPORT_VEHICLE_NUMBERS)      # 실행 때 창/콘솔이 운행거리 엑셀의 차량 목록으로 바꾼다
_VEHICLE_RE = re.compile(r"(?<!\d)(" + "|".join(VEHICLE_NUMBERS) + r")(?!\d)")

KNOWN_LABELS = {
    "차량번호", "금일누계", "전일누계", "운행계", "전일잔량", "급유량",
    "소비량", "잔량", "용무", "경유지및목적지", "경유지", "목적지"}

MERGE_NUM_HEADERS = ["금일누계(km)", "전일누계(km)", "운행계(km)",
                     "전일잔량(L)", "급유량(L)", "소비량(L)", "잔량(L)"]

# 이번 실행에서 확정된 출력 선택 (resolve_selection이 채움)
SELECTION = {"vehicles": None, "from": None, "to": None}

# GUI 진행률 표시용 (None이면 콘솔에 진행 막대 출력)
PROGRESS_HOOK = None

# 결과 파일이 열려 있어 저장하지 못했는지 (main이 채움, GUI가 확인)
LOCKED_OUTPUT = False

# 직접 입력 가능한 연도 범위
YEAR_MIN, YEAR_MAX = 1900, 2100



# ----- 결과 엑셀 항목: 구간마다 굵은 바깥 선 / 구간거리·운행일수·목적지(개수) 열을 쓸지 -----
ALL_HEADERS = list(HEADERS)                                       # 모든 열 (아래 USE_* 로 일부를 빼기 전의 전체 목록)
USE_PERIOD_BORDER = settings.REPORT_USE_PERIOD_BORDER             # 급유 구간마다 굵은 바깥 선
USE_PERIOD_DIST = settings.REPORT_USE_PERIOD_DIST                 # '구간거리(km)' 열
USE_PERIOD_DAYS = settings.REPORT_USE_PERIOD_DAYS                 # '운행일수' 열
USE_DEST_COUNT = settings.REPORT_USE_DEST_COUNT                   # '목적지(개수)' 열

# ----- 속도: 파일 이름·폴더로 범위 밖 일지를 열지 않고 건너뛰기 -----
PREFILTER_BY_PATH = settings.REPORT_PREFILTER_BY_PATH             # 날짜가 이름·폴더로 확실히 범위 밖이면 열지 않음
PREFILTER_VEHICLE_BY_PATH = settings.REPORT_PREFILTER_VEHICLE     # 선택하지 않은 차량의 폴더/파일명이면 열지 않음
PREFILTER_MARGIN_DAYS = settings.REPORT_PREFILTER_MARGIN_DAYS     # 범위 경계에서 이만큼(일) 여유를 두고 거른다 (이름과 일지 A7 이 조금 다른 경우 대비)


# 화면 문구 <-> 내부 값 (설정 창과 콘솔 실행이 같이 쓴다)
MODE_LABELS = {"fresh": "새로 쓰기 (매번 새 파일)", "append": "이어쓰기 (누적)"}
SEP_LABELS = {"; ": "세미콜론 ( ; )", ", ": "쉼표 ( , )", " / ": "슬래시 ( / )", " | ": "세로선 ( | )"}
BOOL_OPTIONS = [
    ("KEEP_DUPLICATES", "용무/목적지 중복도 그대로 포함"),
    ("MERGE_SAME_DAY", "같은 차량+같은 날짜는 한 행으로 합치기"),
    ("INCLUDE_CONTINUATION_SHEETS", "라벨 없는 이어지는 장도 읽기"),
    ("INHERIT_FROM_GROUP", "빈 날짜/차량번호를 같은 파일 묶음 값으로 채우기"),
    ("FALLBACK_FROM_FILENAME", "날짜 셀이 비면 파일명 날짜/차량번호 사용"),
    ("INCLUDE_NO_DATE", "날짜를 알 수 없는 기록도 포함"),
    ("INCLUDE_HIDDEN_SHEETS", "숨겨진 시트도 읽기"),
    ("PREFILTER_BY_PATH", "파일명·폴더로 날짜가 범위 밖임이 확실한 일지는 열지 않기 (빠름)"),
    ("PREFILTER_VEHICLE_BY_PATH", "선택하지 않은 차량의 폴더·파일명 일지는 열지 않기 (빠름)"),
]
# 결과 엑셀 항목 (설정 창의 [엑셀 결과 항목] 탭): 구간마다 굵은 바깥 선 / 구간거리 · 운행일수 · 목적지(개수) 열
EXCEL_OPTIONS = [
    ("USE_PERIOD_BORDER", "구간마다 굵은 바깥 선 (급유일부터 다음 급유일 전날까지를 굵은 선으로 묶음)"),
    ("USE_PERIOD_DIST", "구간거리(km) 열"),
    ("USE_PERIOD_DAYS", "운행일수 열"),
    ("USE_DEST_COUNT", "목적지(개수) 열"),
]

# 콘솔(--cli) 실행에서 차량/기간을 묻는 함수. logsheet_console 이 채운다. (None 이면 묻지 않음)
PROMPT = None


# ------------------------------------------------------------
# 로그 출력 (print 대신): 설정 창이 실행하면 그 창의 로그 칸으로, 콘솔이면 그냥 print
# ------------------------------------------------------------
_SINK = None


def set_log_sink(fn):
    """fn(text) 를 지정하면 로그가 그쪽으로 간다. None 이면 콘솔(print)로 되돌린다."""
    global _SINK
    _SINK = fn


def log(*args, sep=" ", end="\n", **_ignored):
    """print 와 같은 모양으로 쓰는 로그 출력 (이 백엔드는 print 를 직접 쓰지 않는다)"""
    text = sep.join(str(a) for a in args) + end
    if _SINK is not None:
        _SINK(text)
    else:
        print(text, end="")


class muted:
    """with muted(): 안에서 나온 로그를 버린다. (출력 파일 이름만 미리 계산할 때 등)"""

    def __enter__(self):
        global _SINK
        self._old = _SINK
        _SINK = lambda text: None
        return self

    def __exit__(self, *exc):
        global _SINK
        _SINK = self._old
        return False


def default_output_dir(top_dir):
    """결과 파일의 기본 폴더 = [경로 입력]의 '일지 최상위 폴더'보다 한 단계 위 폴더 아래의 '출력' 폴더.
    예) 일지 최상위 폴더 d:\\차량운행일지\\2026년\\  ->  d:\\차량운행일지\\출력
    그 폴더가 없으면 만든다. (만들지 못해도 경로는 그대로 돌려주고, 실제 저장할 때 다시 시도한다)
    일지 최상위 폴더가 비어 있으면 예전처럼 로그 폴더 아래 '통합출력'."""
    top = str(top_dir or "").strip()
    if top:
        top = os.path.normpath(top)                       # 끝의 \\ 를 없앤 뒤 한 단계 위로
        out_dir = os.path.join(os.path.dirname(top) or top, "출력")
    else:
        out_dir = os.path.join(os.path.dirname(settings.FILES['log_file']) or settings._app_dir(), "통합출력")
    try:
        os.makedirs(out_dir, exist_ok=True)
    except OSError:
        pass
    return out_dir


def default_paths():
    """(일지 폴더, 결과 파일) 기본 경로. 앱의 [경로 입력]에서 바꾼 '일지 최상위 폴더'를 따라간다.
    일지 폴더 = 일지 최상위 폴더 그대로. 결과 파일 = (일지 최상위 폴더의 한 단계 위)\\출력\\차량운행일지.xlsx"""
    target = settings.REPORT_TARGET_PATH or settings.TARGET_BASE_DIR
    out = settings.REPORT_OUTPUT_PATH
    if not out:
        out = os.path.join(default_output_dir(settings.TARGET_BASE_DIR), "차량운행일지.xlsx")
    return target, out


def reset_paths_to_default():
    """TARGET_PATH / OUTPUT_PATH 를 기본 경로로 채운다."""
    global TARGET_PATH, OUTPUT_PATH
    TARGET_PATH, OUTPUT_PATH = default_paths()


def apply_layout():
    """USE_PERIOD_DIST / USE_PERIOD_DAYS / USE_DEST_COUNT 설정에 맞춰 결과 엑셀의 열 구성(HEADERS)을 정한다."""
    global HEADERS
    off = set()
    if not USE_PERIOD_DIST:
        off.add("구간거리(km)")
    if not USE_PERIOD_DAYS:
        off.add("운행일수")
    if not USE_DEST_COUNT:
        off.add("목적지(개수)")
    HEADERS = [h for h in ALL_HEADERS if h not in off]


def set_vehicle_numbers(nums):
    """차량번호 목록을 바꾸고 인식용 정규식을 다시 만든다."""
    global VEHICLE_NUMBERS, _VEHICLE_RE
    VEHICLE_NUMBERS = list(nums)
    if VEHICLE_NUMBERS:
        _VEHICLE_RE = re.compile(
            r"(?<!\d)(" + "|".join(re.escape(v) for v in VEHICLE_NUMBERS) + r")(?!\d)")
    else:
        _VEHICLE_RE = re.compile(r"(?!x)x")


def set_incomplete_color(rgb):
    """일지 부족 구간 표시 색을 바꾼다. rgb: 'RRGGBB' ('#' 허용)"""
    global INCOMPLETE_RGB, INCOMPLETE_FILL
    rgb = str(rgb).lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", rgb):
        raise ValueError(f"색상 형식이 올바르지 않습니다: {rgb!r}")
    INCOMPLETE_RGB = rgb
    INCOMPLETE_FILL = PatternFill(start_color=rgb, end_color=rgb, fill_type="solid")


def set_last_row_color(rgb):
    """마지막 행 표시 색을 바꾼다. rgb: 'RRGGBB' ('#' 허용)"""
    global LAST_ROW_RGB, LAST_ROW_FILL
    rgb = str(rgb).lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", rgb):
        raise ValueError(f"색상 형식이 올바르지 않습니다: {rgb!r}")
    LAST_ROW_RGB = rgb
    LAST_ROW_FILL = PatternFill(start_color=rgb, end_color=rgb, fill_type="solid")


apply_layout()                                # 설정(USE_*)에 맞는 열 구성으로 시작
