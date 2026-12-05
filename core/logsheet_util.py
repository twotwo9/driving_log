# -*- coding: utf-8 -*-
"""logsheet_util.py - 통합 출력 도구 모음

[역할] 날짜·파일명·차량번호 해석, 결과 파일 열림 확인, 출력할 차량/기간 확정(resolve_selection), 출력 파일 이름 정하기, 날짜 입력 변환(build_date), 파일 이름·폴더로 날짜/차량 미리 알아내기(infer_path_info)와 범위 밖 일지 건너뛰기(prefilter_files).
[이 파일을 고치는 경우] 날짜·파일명·차량번호를 읽는 규칙, 출력 파일 이름 규칙, 선택(차량/기간) 규칙, 이름·폴더로 미리 거르는 규칙을 바꿀 때.
[불러다 쓰는 파일] logsheet_read / out / run / console, ui_report*.py
[이 파일이 부르는 파일] logsheet_config
[참고] 통합 출력(차량운행일지 전체 시트 -> 결과 엑셀)의 백엔드이다. 화면(tkinter)은 전혀 모른다. 설정값은 logsheet_config 한 곳(C.이름)에 둔다.
"""
import os
import re
import openpyxl
from datetime import datetime, date, timedelta
import logsheet_config as C


# ------------------------------------------------------------
# 기본 유틸
# ------------------------------------------------------------
def clean_label(v):
    if v is None:
        return ""
    s = re.sub(r"\([^)]*\)", "", str(v))
    return re.sub(r"[\s:：]+", "", s)


def is_blank(v):
    return v is None or str(v).strip() == ""


_NUM_RE = re.compile(r"^\s*(-?\d[\d,]*(?:\.\d+)?)\s*[A-Za-zℓ㎞㎏리터Ll]*\s*$")


def to_number(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str):
        m = _NUM_RE.match(v)
        if m:
            f = float(m.group(1).replace(",", ""))
            return int(f) if f.is_integer() else f
    return None


def parse_korean_date(text):
    m = re.search(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일", text)
    if m:
        try:
            return datetime(*map(int, m.groups())).date()
        except ValueError:
            return None
    return None


def parse_text_date(text):
    d = parse_korean_date(text)
    if d:
        return d
    m = re.search(r"(\d{4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})", text)
    if m:
        try:
            return datetime(*map(int, m.groups())).date()
        except ValueError:
            return None
    return None


def excel_serial_to_date(n):
    try:
        if n < 1000 or n > 80000:
            return None
        return (datetime(1899, 12, 30) + timedelta(days=float(n))).date()
    except (ValueError, OverflowError, TypeError):
        return None


def value_to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return excel_serial_to_date(v)
    if isinstance(v, str) and v.strip():
        text = v.strip()
        d = parse_text_date(text)
        if d:
            return d
        if text.replace(".", "", 1).isdigit():
            return excel_serial_to_date(float(text))
    return None


def has_valid_ext(name):
    return C.EXT_RE.search(name) is not None


def is_valid_name(name):
    if name.startswith("~$"):
        return False
    if not has_valid_ext(name):
        return False
    return any(re.match(p, name) for p in C.FILENAME_PATTERNS)


def parse_filename_info(name):
    """파일명에서 (날짜, 차량번호) 추출. 날짜는 '2026-11-19' 형식만 해석."""
    d = None
    m = re.match(r"^(\d{4})[-.](\d{1,2})[-.](\d{1,2})", name)
    if m:
        try:
            d = datetime(*map(int, m.groups())).date()
        except ValueError:
            d = None
    veh = None
    mv = re.search(r"\((\d{3,5})\)", name)
    if mv:
        veh = normalize_vehicle(mv.group(1))
    return d, veh


def file_group_key(rel_name):
    """'11월18일.xlsx', '11월18일.xlsx-1', '11월18일.xlsx-2' 를 같은 묶음으로 본다."""
    folder, name = os.path.split(rel_name)
    base = re.sub(r"(\.(?:xlsx|xlsm))(?:-\d+)?$", "", name, flags=re.IGNORECASE)
    return (folder.lower(), base.lower())


def natural_key(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def normalize_vehicle(v):
    if v is None:
        return None
    m = C._VEHICLE_RE.search(str(v))
    return m.group(1) if m else str(v).strip()


def to_float(v):
    if v is None:
        return 0.0
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        return 0.0


def vehicle_key(v):
    if v is None:
        return None
    s = str(v).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s or None


def dedup(seq):
    out = []
    for x in seq:
        if x not in out:
            out.append(x)
    return out


# ------------------------------------------------------------
# 결과 파일이 열려 있는지 확인
# ------------------------------------------------------------
def output_lock_status(path):
    """결과 파일 상태를 확인한다.
    반환: 'locked'  - 파일이 있고 다른 프로그램(엑셀 등)이 사용 중이라 쓸 수 없음
          'maybe'   - 파일은 쓸 수 있지만 엑셀의 임시 잠금 파일(~$...)이 남아 있음
          None      - 파일이 없거나 문제 없음"""
    if not path or not os.path.exists(path):
        return None
    try:
        with open(path, "ab"):      # 내용은 바꾸지 않고 쓰기 가능 여부만 확인
            pass
    except OSError:
        return "locked"
    folder, name = os.path.split(path)
    for lock_name in ("~$" + name, "~$" + name[2:]):
        if os.path.exists(os.path.join(folder, lock_name)):
            return "maybe"
    return None


def locked_message(path):
    return (f"결과 파일이 열려 있어 저장할 수 없습니다.\n\n{path}\n\n"
            f"엑셀(또는 다른 프로그램)에서 이 파일을 닫은 뒤 다시 실행하세요.")


# ------------------------------------------------------------
# 출력할 차량 / 날짜 구간 선택
# ------------------------------------------------------------
def selection_active():
    return (bool(C.SELECTION["vehicles"]) or C.SELECTION["from"] is not None
            or C.SELECTION["to"] is not None)


def parse_user_date(text, default_year=None):
    """'2026-11-01', '20261101', '2026.11.1', '11-01' 등을 date로 변환. 실패하면 None."""
    if text is None:
        return None
    if isinstance(text, datetime):
        return text.date()
    if isinstance(text, date):
        return text
    t = str(text).strip()
    if not t:
        return None
    nums = re.findall(r"\d+", t)
    try:
        if len(nums) == 1 and len(nums[0]) == 8:
            n = nums[0]
            return date(int(n[:4]), int(n[4:6]), int(n[6:]))
        if len(nums) >= 3:
            return date(int(nums[0]), int(nums[1]), int(nums[2]))
        if len(nums) == 2:
            return date(default_year or date.today().year, int(nums[0]), int(nums[1]))
    except ValueError:
        return None
    return None


def describe_selection():
    veh = ("차량 " + ", ".join(C.SELECTION["vehicles"])) if C.SELECTION["vehicles"] else "차량 전체"
    f, t = C.SELECTION["from"], C.SELECTION["to"]
    if f or t:
        per = f"기간 {f.isoformat() if f else '처음'} ~ {t.isoformat() if t else '끝'}"
    else:
        per = "기간 전체"
    return f"{veh} / {per}"


def read_start_date():
    """읽기 시작 날짜. START_YEAR가 None이면 None(전체)."""
    if C.START_YEAR is None:
        return None
    return date(C.START_YEAR, C.START_MONTH or 1, (C.START_DAY or 1) if C.START_MONTH else 1)


def resolve_selection():
    """설정값(+콘솔 실행 시 입력)으로 출력할 차량/날짜 구간을 확정한다."""
    default_year = C.START_YEAR or date.today().year

    vehicles = None
    if C.OUTPUT_VEHICLES:
        vehicles = dedup([vehicle_key(v) for v in C.OUTPUT_VEHICLES if vehicle_key(v)])
    d_from = parse_user_date(C.OUTPUT_DATE_FROM, default_year) if C.OUTPUT_DATE_FROM else None
    d_to = parse_user_date(C.OUTPUT_DATE_TO, default_year) if C.OUTPUT_DATE_TO else None

    if C.INTERACTIVE_SELECT:
        C.SELECTION.update({"vehicles": vehicles, "from": d_from, "to": d_to})
        if C.PROMPT is not None:       # 콘솔(--cli) 실행에서만 logsheet_console.prompt_selection 이 채워진다
            vehicles, d_from, d_to = C.PROMPT(vehicles, d_from, d_to, default_year)

    if d_from and d_to and d_from > d_to:
        C.log(f"  [안내] 시작일이 종료일보다 늦어 서로 바꿨습니다: {d_to} ~ {d_from}")
        d_from, d_to = d_to, d_from

    C.SELECTION.update({"vehicles": vehicles, "from": d_from, "to": d_to})

    start = read_start_date()
    if d_from and start is not None and d_from < start:
        C.log(f"  [안내] 시작일({d_from})이 읽기 시작 시점({start})보다 빨라 "
              f"읽기 시작 시점을 앞당깁니다.")
        C.START_YEAR, C.START_MONTH = d_from.year, d_from.month
        C.START_DAY = d_from.day if C.START_DAY is not None else None


def apply_selection(records):
    """선택한 차량/날짜 구간에 해당하는 기록만 남긴다. 반환: (남긴 기록, 제외 건수)"""
    vs = set(C.SELECTION["vehicles"] or [])
    f, t = C.SELECTION["from"], C.SELECTION["to"]
    kept, dropped = [], 0
    for r in records:
        if vs and vehicle_key(r["차량번호"]) not in vs:
            dropped += 1
            continue
        if f or t:
            d = r["날짜"]
            if d is None or (f and d < f) or (t and d > t):
                dropped += 1
                continue
        kept.append(r)
    return kept, dropped


# ------------------------------------------------------------
# 출력 방식 / 출력 파일명
# ------------------------------------------------------------
def is_fresh_mode():
    mode = str(C.OUTPUT_MODE).strip().lower()
    if mode not in ("append", "fresh"):
        raise ValueError(f'OUTPUT_MODE는 "append" 또는 "fresh"여야 합니다: {C.OUTPUT_MODE!r}')
    return mode == "fresh" or selection_active()


def describe_range():
    if C.START_YEAR is None:
        return "전체 기간"
    if C.START_MONTH is None:
        return f"{C.START_YEAR}년 1월 1일부터"
    if C.START_DAY is None:
        return f"{C.START_YEAR}년 {C.START_MONTH}월부터 (1일부터)"
    return f"{C.START_YEAR}년 {C.START_MONTH}월 {C.START_DAY}일부터"


def get_output_path():
    if not is_fresh_mode():
        return C.OUTPUT_PATH
    root, ext = os.path.splitext(C.OUTPUT_PATH)
    if selection_active():
        parts = []
        if C.SELECTION["vehicles"]:
            parts.append("+".join(C.SELECTION["vehicles"]))
        if C.SELECTION["from"] or C.SELECTION["to"]:
            f = C.SELECTION["from"].strftime("%Y%m%d") if C.SELECTION["from"] else "처음"
            t = C.SELECTION["to"].strftime("%Y%m%d") if C.SELECTION["to"] else "끝"
            parts.append(f"{f}~{t}")
        return f"{root}_선택({'_'.join(parts)}){ext}"
    if C.START_YEAR is None:
        tag = "전체"
    else:
        tag = (f"{C.START_YEAR}년" + (f"{C.START_MONTH:02d}월" if C.START_MONTH else "")
               + (f"{C.START_DAY:02d}일" if (C.START_MONTH and C.START_DAY) else "") + "부터")
    return f"{root}_구간({tag}){ext}"


def is_in_range(rel_path):
    """파일 단위 필터는 하지 않는다. (기간 판단은 날짜 확정 후 기록 단위로 수행)"""
    return True


def date_in_range(d):
    start = read_start_date()
    if start is None:
        return True
    if d is None:
        return C.INCLUDE_NO_DATE
    return d >= start


def _cell_rc(addr):
    m = re.match(r"^([A-Za-z]+)(\d+)$", addr.strip())
    col = openpyxl.utils.column_index_from_string(m.group(1).upper())
    return int(m.group(2)), col


def build_date(y, m, d, end):
    """연/월/일 문자열(직접 입력 또는 목록 선택)로 날짜를 만든다. 모두 비면 None.
    일이 비면 시작일은 1일, 종료일은 말일 / 월도 비면 시작일 1월 1일, 종료일 12월 31일."""
    y, m, d = (y or "").strip(), (m or "").strip(), (d or "").strip()
    if not (y or m or d):
        return None
    if not y:
        raise ValueError("연도를 입력하거나 선택하세요.")
    if not y.isdigit() or not (C.YEAR_MIN <= int(y) <= C.YEAR_MAX):
        raise ValueError(f"연도는 {C.YEAR_MIN}~{C.YEAR_MAX} 사이 숫자로 입력하세요.")
    y = int(y)
    if not m:
        if d:
            raise ValueError("월을 입력하거나 선택하세요.")
        return date(y, 12, 31) if end else date(y, 1, 1)
    if not m.isdigit() or not (1 <= int(m) <= 12):
        raise ValueError("월은 1~12 사이 숫자로 입력하세요.")
    m = int(m)
    if not d:
        if end:
            nxt = date(y + (m == 12), m % 12 + 1, 1)
            return nxt - timedelta(days=1)
        return date(y, m, 1)
    if not d.isdigit() or not (1 <= int(d) <= 31):
        raise ValueError("일은 1~31 사이 숫자로 입력하세요.")
    try:
        return date(y, m, int(d))
    except ValueError:
        raise ValueError(f"{y}년 {m}월 {int(d)}일은 존재하지 않는 날짜입니다.")


# ------------------------------------------------------------
# 파일 이름·폴더 이름으로 날짜/차량을 미리 알아내기 (파일을 열지 않고)
#   - 연도 : 파일 가까운 폴더부터 일지 폴더(base) 자신의 이름까지 거슬러 올라가며 '2026년', '2026년도-4474', '2026년 1799', '26년' 을 찾는다.
#   - 날짜 : 파일 이름이 'N월N일'(연도는 폴더에서) 이거나 '2026-11-26(4474)' (이름에 연도 포함) 형태.
#   - 차량 : 이름의 '(4474)' 우선, 없으면 폴더 이름에 든 차량번호가 한 대일 때.
#   연도를 알 수 없으면 날짜는 None -> 그 파일은 항상 열어서 일지의 A7 로 판단한다.
# ------------------------------------------------------------
_YEAR_DIR_RE4 = re.compile(r"(?<!\d)(20\d{2})\s*년")
_YEAR_DIR_RE2 = re.compile(r"(?<!\d)(\d{2})\s*년")
_NAME_FULL_RE = re.compile(r"^(\d{4})[-._](\d{1,2})[-._](\d{1,2})(?!\d)")
_NAME_MD_RE = re.compile(r"^(\d{1,2})\s*월\s*(\d{1,2})\s*일")
_NAME_CAR_RE = re.compile(r"\((\d{3,5})\)")


def _safe_date(y, m, d):
    try:
        return date(int(y), int(m), int(d))
    except ValueError:
        return None


def _year_from_dirs(dir_names):
    for name in dir_names:                                  # 파일에 가까운 폴더부터
        m = _YEAR_DIR_RE4.search(name)
        if m:
            return int(m.group(1))
        m = _YEAR_DIR_RE2.search(name)
        if m:
            return 2000 + int(m.group(1))
    return None


def infer_path_info(file_path, base):
    """파일을 열지 않고 (날짜 또는 None, 차량번호 또는 None) 을 알아낸다. base: 일지 폴더(루트)"""
    try:
        rel = os.path.relpath(file_path, base)
    except ValueError:
        return None, None
    parts = [p for p in rel.split(os.sep) if p and p != "."]
    if not parts:
        return None, None
    dirs = list(reversed(parts[:-1])) + [os.path.basename(os.path.normpath(base))]    # 가까운 폴더 -> 일지 폴더 자신
    stem = C.EXT_RE.sub("", parts[-1])
    stem = re.sub(r"-\d+$", "", stem)                                               # '11월06일-1' 같은 이어지는 장
    when = None
    m = _NAME_FULL_RE.match(stem)
    if m:
        when = _safe_date(*m.groups())
    else:
        m = _NAME_MD_RE.match(stem)
        if m:
            year = _year_from_dirs(dirs)
            if year is not None:
                when = _safe_date(year, m.group(1), m.group(2))
    veh = None
    m = _NAME_CAR_RE.search(stem)
    if m:
        veh = m.group(1)
    else:
        found = {v for v in C.VEHICLE_NUMBERS if any(re.search(r"(?<!\d)" + re.escape(v) + r"(?!\d)", d) for d in dirs)}
        if len(found) == 1:
            veh = next(iter(found))
    return when, veh


def prefilter_files(files, base):
    """읽을 파일 목록에서, 이름·폴더만으로 '확실히 범위 밖'인 파일을 뺀다. 반환: (남은 파일, {'date': [...], 'vehicle': [...]})
    - 날짜: 읽기 시작 / 출력 기간(시작·종료)에서 PREFILTER_MARGIN_DAYS 일 이상 벗어난 날짜일 때만 뺀다.
    - 차량: 출력 차량을 골랐고, 이름·폴더에서 알아낸 차량이 그 안에 없을 때만 뺀다.
    - 날짜나 차량을 알 수 없는 파일은 항상 남긴다. (열어서 일지 안의 값으로 판단)"""
    start = read_start_date() if C.PREFILTER_BY_PATH else None
    sel = C.SELECTION
    f_from, f_to = (sel.get("from"), sel.get("to")) if C.PREFILTER_BY_PATH else (None, None)
    vs = set(sel.get("vehicles") or []) if C.PREFILTER_VEHICLE_BY_PATH else set()
    margin = timedelta(days=max(int(C.PREFILTER_MARGIN_DAYS or 0), 0))
    kept, skipped = [], {"date": [], "vehicle": []}
    for fp in files:
        when, veh = infer_path_info(fp, base)
        if when is not None and ((start and when < start - margin) or (f_from and when < f_from - margin) or (f_to and when > f_to + margin)):
            skipped["date"].append(fp)
            continue
        if vs and veh is not None and veh not in vs:
            skipped["vehicle"].append(fp)
            continue
        kept.append(fp)
    return kept, skipped
