# -*- coding: utf-8 -*-
"""engine.py - 백엔드: 거리·연료 계산과 구간 처리 (화면이 없는 코드)

[역할] - 운행거리 파일 읽기(parse_mileage_data), 거리표 읽기, 시작 전 점검과 읽기(load_all)
       - 일지 목적지 해석, 날짜별 거리 배분(최대 잔여법), 연료 소비량·잔량 계산, 검증
       - update_existing_logs : 주유 구간 1개 처리  /  run : 모든 차량·구간을 차례로 처리
       - 처리 결과 집계(_RUN_REPORT), 거리표 데이터(STANDARD_DISTANCES)
[이 파일을 고치는 경우] 계산 규칙, 구간 처리 순서, 경고 기준, 처리 로그 문구를 바꿀 때.
[불러다 쓰는 파일] 화면 파일들(ui_*.py), main.py
[이 파일이 부르는 파일] settings.py, specs.py, storage.py   (화면은 전혀 모른다)
[참고] 엑셀은 직접 열지 않고, run()/update_existing_logs() 가 받은 xl(excel_io.ExcelSession) 로만 다룬다.
"""
import os
import re
import json
import zlib
import random
import pandas as pd
import settings
from specs import _valid_date
from storage import save_log_atomic


STANDARD_DISTANCES = {}    # main() 에서 (정규식 항목 + 엑셀 항목)으로 채운다


def load_standard_distances_from_excel(file_path):
    """목적지_거리표.xlsx -> {키워드키: 거리정보} 딕셔너리. (정의는 이 한 곳뿐)
    - 컬럼명에 줄바꿈/공백이 섞여 있어도 정규화해서 읽는다.
    - 키워드_그룹2가 있으면 (그룹1, 그룹2) AND 구조, 없으면 그룹1만(OR) 구조."""
    df = pd.read_excel(file_path, dtype=str).fillna("")
    df.columns = [str(c).replace('\n', '').replace('\r', '').strip() for c in df.columns]

    result = {}
    for _, row in df.iterrows():
        g1_raw = str(row.get("키워드_그룹1", "")).strip()
        if not g1_raw:
            continue
        group1 = tuple(k.strip() for k in g1_raw.split(",") if k.strip())

        g2_raw = str(row.get("키워드_그룹2(AND,선택)", "")).strip()
        if g2_raw:
            group2 = tuple(k.strip() for k in g2_raw.split(",") if k.strip())
            key = (group1, group2)
        else:
            key = group1

        info = {"distance": float(row["distance"])}
        for col, name in [("fixed_range_km(우선배정)", "fixed_range_km"),
                          ("max_distance(선택)", "max_distance"),
                          ("jitter_km(일반목적지)", "jitter_km")]:
            val = str(row.get(col, "")).strip()
            if val:
                info[name] = float(val)
        result[key] = info
    return result


# =====================================================================
# 5. 목적지 매칭 / 거리 뽑기
# =====================================================================
def _kw_matches(kw, cell_text):
    """키워드 1개 검사. 정규식이면 search, 문자열이면 공백/탭/줄바꿈을 무시한 부분 포함 검사."""
    if isinstance(kw, re.Pattern):
        return bool(kw.search(cell_text))
    return re.sub(r'\s+', '', str(kw)) in re.sub(r'\s+', '', str(cell_text))


def matches_destination(keywords, cell_text):
    """keywords 가 전부 문자열/정규식 -> 하나라도 맞으면 매치(OR).
    튜플이 섞여 있으면 -> 각 원소 그룹을 모두 만족해야 매치(AND), 그룹 안은 OR."""
    if all(isinstance(k, (str, re.Pattern)) for k in keywords):
        return any(_kw_matches(kw, cell_text) for kw in keywords)
    for group in keywords:
        group_tuple = (group,) if isinstance(group, (str, re.Pattern)) else group
        if not any(_kw_matches(kw, cell_text) for kw in group_tuple):
            return False
    return True


def match_single_destination_with_key(text, extra_table=None):
    """text 에 맞는 (거리정보 복사본, 매치된 키)를 반환. 없으면 (None, None)."""
    for keywords, info in STANDARD_DISTANCES.items():
        if info.get('equal_distribution', False):
            continue
        if matches_destination(keywords, text):
            return dict(info), keywords
    if extra_table:
        for keywords, info in extra_table.items():
            if matches_destination(keywords, text):
                return dict(info), keywords
    return None, None


def _is_dong_group_key(keywords):
    """매치 키가 '행정동' 성격인지 판별 (하천 계열이면 False)."""
    if keywords is None:
        return False
    for kw in keywords:
        name = kw.pattern if isinstance(kw, re.Pattern) else str(kw)
        if any(river in name for river in settings.DONG_HALF_RULE_EXCLUDE):
            return False
    return True


def is_bitjikimi_work(cell_text):
    """빗지킴이(준설토/수거/배출/상하차/N개조) 업무 여부."""
    if settings.BITJIKIMI_WORK_PATTERN.search(cell_text):
        return True
    return any(lit in cell_text for lit in settings.BITJIKIMI_EXTRA_LITERALS)


def get_bitjikimi_crew_count(cell_text):
    """'N개조'의 N 추출. 없으면 기준 개조 수."""
    m = settings.BITJIKIMI_COUNT_PATTERN.search(cell_text)
    return int(m.group(1)) if m else settings.BITJIKIMI_BASE_COUNT


def get_random_distance(info, rng):
    """거리정보 -> 그날 쓸 랜덤 거리(km). 우선순위: fixed_range_km > jitter_km > 기본 배율."""
    base = info['distance']
    if 'fixed_range_km' in info:
        v = info['fixed_range_km']
        return rng.uniform(base - v, base + v)
    if 'jitter_km' in info:
        v = info['jitter_km']
        return rng.uniform(base - v, base + v)
    return base * rng.uniform(settings.RANDOM_WEIGHT_MIN, settings.RANDOM_WEIGHT_MAX)


# =====================================================================
# 6. 파일명/폴더명 날짜 파싱 (차량번호 오인 방지)
# =====================================================================
def _strip_car_no(text, car_no):
    """파일/폴더명에서 차량번호를 지워서, 4474-09-28 같은 이름이 날짜로 오인되지 않게 한다."""
    return text.replace(str(car_no), ' ') if car_no else text


def extract_date_from_filename(filename, default_year, car_no=None):
    """파일명에서 'YYYY-MM-DD' 추출. (확장자 제외, 차량번호 제거 후 검사)
    1) 20xx-xx-xx / 20xxxxxx  2) N월 N일  3) MM-DD (연도는 폴더에서 온 default_year 사용)"""
    name = _strip_car_no(os.path.splitext(filename)[0], car_no)

    m = re.search(r'(?<!\d)(20\d{2})[-_.]?(\d{2})[-_.]?(\d{2})(?!\d)', name)
    if m:
        d = _valid_date(*m.groups())
        if d:
            return d

    m = re.search(r'(\d{1,2})\s*월\s*(\d{1,2})\s*일', name)
    if m:
        d = _valid_date(default_year, m.group(1), m.group(2))
        if d:
            return d

    m = re.search(r'(?<!\d)(\d{1,2})[-_.](\d{1,2})(?!\d)', name)
    if m:
        return _valid_date(default_year, m.group(1), m.group(2))
    return None


def get_year_from_path(rel_path, default_year, car_no=None):
    """폴더 경로에서 연도 추출 (2026 / 2026년-5555 / 26년-5555 / 26년도-5555). 차량번호 제거 후 검사."""
    text = _strip_car_no(rel_path, car_no)
    m = re.search(r'(?<!\d)(20\d{2})(?!\d)', text)
    if m:
        return m.group(1)
    m = re.search(r'(?<!\d)(\d{2})\s*년(?:도)?', text)
    if m:
        return f"20{m.group(1)}"
    return default_year


# ---- A7 날짜 읽기 시작 -------------------------------------------------------------------------
# 일지 날짜는 파일 이름이나 폴더 이름이 아니라 일지 안의 날짜 칸(기본 A7)에서 읽는다. (엑셀을 띄우지 않음)
#  - 읽는 방법: 먼저 xlsx(zip) 안에서 그 칸만 바로 읽고(약 1ms), 그 방법으로 읽을 수 없는 파일은 openpyxl read_only 로 읽는다(약 15ms).
#  - 한 번 읽은 값은 수정 시각·크기와 함께 기억한다. 이번 실행 중에는 메모리에, 다음 실행을 위해 로그 폴더의 '차량운행일지_날짜캐시.json' 에 저장한다.
#    그래서 처음 한 번만 오래 걸리고, 그 뒤에는 바뀐 파일만 다시 읽는다. (파일을 고치면 수정 시각이 바뀌어 자동으로 다시 읽는다)
#  - 날짜 칸을 못 읽거나(파일이 깨졌거나 칸이 비어 있음) 날짜로 해석되지 않으면 예전 방식(파일 이름 + 폴더 연도)으로 대신한다.
#  - settings.py 에 LOG_DATE_CELL = 'A7' (읽을 칸), LOG_DATE_FROM_CELL = False (끄고 예전 방식만 사용),
#    LOG_DATE_FAST_READ = False (zip 바로 읽기를 끄고 항상 openpyxl 로 읽음), LOG_DATE_DISK_CACHE = False (파일 캐시를 쓰지 않음) 를 적으면 바꿀 수 있다.
_CELL_RAW_CACHE = {}              # (경로, 수정시각, 크기, 칸) -> 칸의 원래 값 (이번 실행 중)
_DATE_CACHE_NAME = '차량운행일지_날짜캐시.json'
_DISK = {'path': None, 'items': None, 'dirty': False}     # 파일 캐시: {경로: [수정시각, 크기, 칸, 값]}


def _log_date_cell():
    return str(getattr(settings, 'LOG_DATE_CELL', 'A7')).strip().upper() or 'A7'


def _date_from_cell_value(v, default_year=None):
    """날짜 칸의 값 -> 'YYYY-MM-DD' 또는 None.
    인식: 엑셀 날짜 값 / 엑셀 날짜 번호(46325) / '2026년 10월 30일' / '2026-10-30' / '2026.10.30' / '20261030' / '10월 30일'(연도는 default_year)"""
    from datetime import date as _d, datetime as _dt, timedelta as _td
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, _dt):
        return v.strftime('%Y-%m-%d')
    if isinstance(v, _d):
        return v.strftime('%Y-%m-%d')
    if isinstance(v, (int, float)):
        if 36526 <= v < 73051:                                     # 2000-01-01 ~ 2099-12-31 의 엑셀 날짜 번호
            return (_dt(1899, 12, 30) + _td(days=int(v))).strftime('%Y-%m-%d')
        return None
    text = str(v).strip()
    m = re.search(r'(?<!\d)(20\d{2})\s*[년\-_./]\s*(\d{1,2})\s*[월\-_./]\s*(\d{1,2})(?!\d)', text)
    if m:
        return _valid_date(*m.groups())
    m = re.fullmatch(r'(20\d{2})(\d{2})(\d{2})', text)
    if m:
        return _valid_date(*m.groups())
    m = re.search(r'(?<!\d)(\d{1,2})\s*월\s*(\d{1,2})\s*일', text)
    if m and default_year:
        return _valid_date(default_year, m.group(1), m.group(2))
    return None


_NS_M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
_NS_R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def _si_text(si):
    """공유 문자열(<si>) 하나의 글자: <t> 와 서식 조각(<r><t>)을 이어 붙인다 (읽는 법 표기(rPh)는 제외)."""
    parts = []
    for ch in si:
        if ch.tag == _NS_M + 't':
            parts.append(ch.text or '')
        elif ch.tag == _NS_M + 'r':
            parts.extend((t.text or '') for t in ch if t.tag == _NS_M + 't')
    return ''.join(parts)


def _quick_cell_raw(path, cell):
    """xlsx(zip) 안에서 첫 시트의 한 칸 값을 바로 읽는다. 반환 (True, 값) / 이 방법으로는 확실히 읽을 수 없으면 (False, None) -> 호출한 쪽이 openpyxl 로 읽는다."""
    try:
        import zipfile
        from xml.etree import ElementTree as ET
        m = re.fullmatch(r'([A-Z]+)(\d+)', cell)
        if not m:
            return False, None
        want_row = int(m.group(2))
        with zipfile.ZipFile(path) as z:
            names = set(z.namelist())
            sheet_path = None
            wbx = ET.fromstring(z.read('xl/workbook.xml'))
            sheets = wbx.find(_NS_M + 'sheets')
            first = sheets[0] if sheets is not None and len(sheets) else None
            rid = first.get(_NS_R + 'id') if first is not None else None
            if rid and 'xl/_rels/workbook.xml.rels' in names:
                for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels')):
                    if r.get('Id') == rid:
                        tgt = r.get('Target') or ''
                        sheet_path = tgt.lstrip('/') if tgt.startswith('/') else 'xl/' + tgt
                        break
            if not sheet_path or sheet_path not in names:
                return False, None
            found, saw_ns = None, False
            with z.open(sheet_path) as fh:
                for _ev, el in ET.iterparse(fh, events=('end',)):
                    if not el.tag.startswith(_NS_M):
                        continue
                    saw_ns = True
                    if el.tag == _NS_M + 'c':
                        if el.get('r') == cell:
                            found = el
                            break
                    elif el.tag == _NS_M + 'row':
                        rr = el.get('r')
                        if rr is None:
                            return False, None
                        if int(rr) >= want_row:
                            break
                        el.clear()
            if found is None:
                return (True, None) if saw_ns else (False, None)           # 칸이 없으면 빈 칸 (이 파일이 예상한 형식일 때만)
            t = found.get('t')
            v = found.find(_NS_M + 'v')
            vt = v.text if v is not None else None
            if t == 'inlineStr':
                is_ = found.find(_NS_M + 'is')
                return True, (_si_text(is_) if is_ is not None else None)
            if vt is None:
                return True, None
            if t == 's':
                if 'xl/sharedStrings.xml' not in names:
                    return False, None
                idx, k = int(vt), -1
                with z.open('xl/sharedStrings.xml') as fh:
                    for _ev, el in ET.iterparse(fh, events=('end',)):
                        if el.tag == _NS_M + 'si':
                            k += 1
                            if k == idx:
                                return True, _si_text(el)
                            el.clear()
                return False, None
            if t in ('str', 'd'):
                return True, vt
            if t == 'b':
                return True, vt == '1'
            if t == 'e':
                return True, None
            f = float(vt)                                                  # 숫자(엑셀 날짜 번호 포함)
            return True, (int(f) if f == int(f) else f)
    except Exception:
        return False, None


def _read_cell_raw(path, cell):
    """일지 첫 시트의 한 칸 값. zip 바로 읽기를 먼저 시도하고, 안 되면 openpyxl read_only 로 읽는다. 읽지 못하면 예외."""
    if getattr(settings, 'LOG_DATE_FAST_READ', True):
        ok, raw = _quick_cell_raw(path, cell)
        if ok:
            return raw
    import openpyxl
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
    col_letter, row = coordinate_from_string(cell)
    col = column_index_from_string(col_letter)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        first = next(ws.iter_rows(min_row=row, max_row=row, min_col=col, max_col=col, values_only=True), (None,))
        return first[0]
    finally:
        wb.close()


def _raw_to_json(v):
    from datetime import date as _d, datetime as _dt
    if v is None:
        return ['z']
    if isinstance(v, _dt):
        return ['d', v.strftime('%Y-%m-%d')]
    if isinstance(v, _d):
        return ['d', v.strftime('%Y-%m-%d')]
    if isinstance(v, bool):
        return ['b', v]
    if isinstance(v, (int, float)):
        return ['n', v]
    return ['s', str(v)]


def _raw_from_json(x):
    kind = x[0]
    if kind == 'z':
        return None
    if kind == 'd':
        y, mo, dd = (int(p) for p in x[1].split('-'))
        from datetime import date as _d
        return _d(y, mo, dd)
    return x[1]


def _disk_cache_file():
    return os.path.join(os.path.dirname(settings.FILES['log_file']), _DATE_CACHE_NAME)


def _disk_load():
    """파일 캐시를 메모리로 읽는다 (캐시 파일 위치가 바뀌었을 때만 다시 읽음). 없거나 깨졌으면 빈 캐시."""
    if not getattr(settings, 'LOG_DATE_DISK_CACHE', True):
        _DISK.update(path=None, items={}, dirty=False)
        return
    path = _disk_cache_file()
    if _DISK['path'] == path and _DISK['items'] is not None:
        return
    items = {}
    try:
        with open(path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        if isinstance(data, dict) and data.get('v') == 1 and isinstance(data.get('items'), dict):
            items = data['items']
    except (OSError, ValueError):
        pass
    _DISK.update(path=path, items=items, dirty=False)


def _disk_save():
    """새로 읽은 값이 있으면 파일 캐시에 저장한다 (없어진 파일의 기록은 정리). 저장하지 못해도 그냥 넘어간다."""
    if not _DISK['dirty'] or not _DISK['path'] or not getattr(settings, 'LOG_DATE_DISK_CACHE', True):
        return
    try:
        items = _DISK['items']
        for p in [p for p in items if not os.path.exists(p)]:
            del items[p]
        save_log_atomic(_DISK['path'], {'v': 1, 'items': items})
        _DISK['dirty'] = False
    except Exception:
        pass


def read_log_date(path, default_year=None):
    """일지 파일의 날짜 칸(A7)에서 날짜 'YYYY-MM-DD' 를 읽는다. 읽지 못하거나 날짜가 아니면 None."""
    cell = _log_date_cell()
    try:
        st = os.stat(path)
    except OSError:
        return None
    key = (path, st.st_mtime_ns, st.st_size, cell)
    if key in _CELL_RAW_CACHE:
        raw = _CELL_RAW_CACHE[key]
    else:
        _disk_load()
        ent = (_DISK['items'] or {}).get(path)
        raw, hit = None, False
        if ent and len(ent) == 4 and ent[0] == st.st_mtime_ns and ent[1] == st.st_size and ent[2] == cell:
            try:
                raw, hit = _raw_from_json(ent[3]), True
            except Exception:
                hit = False
        if not hit:
            try:
                raw = _read_cell_raw(path, cell)
            except Exception:
                return None                                        # 일시적인 실패일 수 있으니 기억해 두지 않는다
            if _DISK['items'] is not None and _DISK['path']:
                _DISK['items'][path] = [st.st_mtime_ns, st.st_size, cell, _raw_to_json(raw)]
                _DISK['dirty'] = True
        _CELL_RAW_CACHE[key] = raw
    return _date_from_cell_value(raw, default_year)
# ---- A7 날짜 읽기 끝 ---------------------------------------------------------------------------


def collect_log_files(car_folder, car_no, default_year):
    """차량 폴더 아래 모든 일지 xlsx -> [{'filename','date','path','date_from'}...] (날짜순).
    날짜 = 일지의 A7 칸 (못 읽으면 파일 이름·폴더 연도로 추정, date_from 에 'A7' 또는 'filename' 으로 표시).
    일지 존재 확인 / 대상 파일 수집 / 이전 잔량 조회가 모두 이 결과를 재사용한다(폴더 탐색 1회)."""
    items = []
    use_cell = bool(getattr(settings, 'LOG_DATE_FROM_CELL', True))
    for root, _dirs, files in os.walk(car_folder):
        rel = os.path.relpath(root, car_folder)
        folder_year = get_year_from_path(rel, default_year, car_no)
        for fn in files:
            if not fn.lower().endswith('.xlsx') or fn.startswith('~'):
                continue
            path = os.path.abspath(os.path.join(root, fn))
            d, src = (read_log_date(path, folder_year) if use_cell else None), 'A7'
            if not d:
                d, src = extract_date_from_filename(fn, folder_year, car_no), 'filename'
            if d:
                items.append({'filename': fn, 'date': d, 'path': path, 'date_from': src})
            else:
                print(f"   [날짜미인식] {os.path.join(rel, fn)}")      # A7 과 파일 이름 모두에서 날짜를 못 찾음
    if use_cell:
        _disk_save()                                                     # 새로 읽은 날짜가 있으면 다음 실행을 위해 파일 캐시에 저장
    items.sort(key=lambda x: (x['date'], x['path']))
    _mark_pages(items)                                                   # 같은 날짜 일지가 여러 장이면 첫 장(page 0)과 추가 장(page 1, 2 ...)을 구분해 둔다
    return items


def _page_numbers(filenames):
    """같은 날짜 일지들의 장 번호 -> {파일 이름: 0(첫 장), 1, 2 ...}. (journal_io 와 같은 규칙)
    가장 짧은 이름을 첫 장(0)으로 보고, 그 이름 뒤에 '-숫자' 가 붙은 이름은 그 숫자를 장 번호로 쓴다. 그렇지 않으면 이름 끝의 '-숫자', 그것도 없으면 0."""
    stems = {n: re.sub(r'\.xlsx$', '', n, flags=re.I) for n in filenames}
    if not stems:
        return {}
    base = min(stems.values(), key=len)
    nums = {}
    for n, st in stems.items():
        m = re.fullmatch(r'-(\d+)', st[len(base):]) if st.startswith(base) and st != base else None
        if st == base:
            nums[n] = 0
        elif m:
            nums[n] = int(m.group(1))
        else:
            m2 = re.search(r'-(\d+)$', st)
            nums[n] = int(m2.group(1)) if m2 else 0
    return nums


def _mark_pages(items):
    """items 의 각 항목에 'page' (0 = 첫 장) 를 넣는다. 같은 폴더·같은 날짜 안에서만 장을 구분한다."""
    groups = {}
    for it in items:
        groups.setdefault((os.path.dirname(it['path']), it['date']), []).append(it)
    for grp in groups.values():
        nums = _page_numbers([os.path.basename(g['path']) for g in grp])
        for g in grp:
            g['page'] = nums.get(os.path.basename(g['path']), 0)


# =====================================================================
# 8. 정수 배분 도구 (합계를 정확히 맞추는 "최대 잔여법")
# =====================================================================
def largest_remainder(exact_values, target_total):
    """실수 목록 -> 합이 정확히 target_total(정수)인 정수 목록.
    내림한 뒤 부족분은 소수점 잔여가 큰 항목부터 +1, 넘치면 잔여가 작은 항목부터 -1."""
    floors = [int(v) for v in exact_values]
    rems = [v - f for v, f in zip(exact_values, floors)]
    diff = int(target_total) - sum(floors)
    n = len(floors)
    if n == 0:
        return []
    order_up = sorted(range(n), key=lambda i: (-rems[i], i))
    order_dn = sorted(range(n), key=lambda i: (rems[i], i))
    k = 0
    while diff > 0:
        floors[order_up[k % n]] += 1
        diff -= 1
        k += 1
    k = 0
    while diff < 0:
        i = order_dn[k % n]
        if floors[i] > 0:
            floors[i] -= 1
            diff += 1
        k += 1
        if k > n * 1000:            # 이론상 도달 불가(무한루프 방지)
            break
    return floors


# =====================================================================
# 9. 하루 목적지 분석
# =====================================================================
def parse_destination_cell(cell_text, car_no, row, rng):
    """목적지 한 줄 -> 거리정보 dict 리스트.
    처리 순서: 청소차고(고정) -> 흡입준설(1799) -> 빗지킴이 -> '~' 다중 목적지 -> 단일 목적지."""
    # 1) 청소차고는 빗지킴이 단어가 있어도 항상 고정 표준거리
    if any(kw in cell_text for kw in settings.CLEANING_GARAGE_KEYWORDS):
        return [dict(settings.CLEANING_GARAGE_INFO)]

    # 1-2) 흡입차량 전용: '행정동 지번' + '흡입준설' -> 행정동 표준거리 + 3km (고정, 랜덤 없음)
    #      '~' 예외(20~28km)보다 먼저 검사한다. 숫자가 필요한 정규식 표의 행정동만 대상이고 하천은 제외한다.
    if str(car_no) in settings.SUCTION_CARS and settings.SUCTION_KEYWORD in re.sub(r'\s+', '', cell_text):
        for keywords, info in settings.STANDARD_DISTANCES_REGEX.items():
            if _is_dong_group_key(keywords) and matches_destination(keywords, cell_text):
                fixed = info['distance'] + settings.SUCTION_EXTRA_KM
                print(f"   [흡입준설][{car_no}] '{cell_text}' -> {info['distance']} + {settings.SUCTION_EXTRA_KM} = {fixed}km 고정")
                # fixed_range_km=0 이면 우선배정(고정 확보)으로 취급되고, 값은 흔들리지 않는다.
                return [{'distance': float(fixed), 'fixed_range_km': 0, 'is_suction': True}]

    # 2) 빗지킴이: BASE_DISTANCE x (N/BASE_COUNT) 를 ±JITTER 로 흔든 값
    if is_bitjikimi_work(cell_text):
        crew = get_bitjikimi_crew_count(cell_text)
        base = settings.BITJIKIMI_BASE_DISTANCE * crew / settings.BITJIKIMI_BASE_COUNT
        dist = rng.uniform(base - settings.BITJIKIMI_JITTER_KM, base + settings.BITJIKIMI_JITTER_KM)
        return [{'distance': round(max(settings.BITJIKIMI_MIN_KM, dist), 1),
                 'is_bitjikimi': True, 'crew_count': crew}]

    # 3) '~' 포함: 구간별로 나눠 합산 (흡입차량은 고정 랜덤 한 값)
    if '~' in cell_text:
        if str(car_no) in settings.TILDE_EXCEPTION_CAR_NUMBERS:
            return [{'distance': round(rng.uniform(*settings.TILDE_EXCEPTION_RANGE_KM), 1), 'fixed_range_km': 0, 'is_flex': True}]
        infos = []
        for seg in (s.strip() for s in cell_text.split('~') if s.strip()):
            info, key = match_single_destination_with_key(seg, extra_table=settings.DONG_NAME_ONLY_DISTANCES)
            if info is not None:
                if _is_dong_group_key(key):
                    info['_dong_key'] = key
                infos.append(info)
        if settings.TILDE_MAX_SEGMENTS is not None and len(infos) > settings.TILDE_MAX_SEGMENTS:
            print(f"   -> [알림] '{cell_text}' 의 '~' 목적지 {len(infos)}개 중 상위 {settings.TILDE_MAX_SEGMENTS}개만 합산")
            infos = sorted(infos, key=lambda d: d['distance'], reverse=True)[:settings.TILDE_MAX_SEGMENTS]
        for info in infos:
            info['_tilde_group'] = row          # 같은 줄 조각은 하나의 "단위"로 합쳐 센다
        return infos if infos else [{'distance': settings.DEFAULT_DISTANCE}]

    # 4) 단일 목적지
    info, key = match_single_destination_with_key(cell_text)
    if info is None:
        return [{'distance': settings.DEFAULT_DISTANCE}]
    if _is_dong_group_key(key):
        info['_dong_key'] = key
    return [info]


def analyze_day(tf, destinations, car_no, rng):
    """그날의 목적지 리스트 -> tf 에 배분용 값 저장.
    1799 '~' 날짜(is_flex)는 고정몫이 아니라 "남는 거리를 균등하게 나눠 받는 날"로 표시한다."""
    apply_half = str(car_no) in settings.DONG_HALF_RULE_CARS

    dong_groups = {}
    if apply_half:
        for fi in destinations:
            k = fi.get('_dong_key')
            if k is not None and not fi.get('is_bitjikimi'):
                dong_groups.setdefault(k, []).append(fi)
    dong_first_rand = {}

    priority_sum = 0.0
    bitjikimi_sum = 0.0
    flex_sum = 0.0
    has_flex = False
    day_crew = None
    standard_list = []                       # (거리, info)

    for fi in destinations:
        if fi.get('is_bitjikimi'):
            bitjikimi_sum += fi['distance']
            day_crew = fi['crew_count'] if day_crew is None else max(day_crew, fi['crew_count'])
            continue

        key = fi.get('_dong_key') if apply_half else None
        if key is not None and len(dong_groups.get(key, [])) >= 2:
            if key not in dong_first_rand:           # 첫 번째 = 대표(전체 거리)
                dong_first_rand[key] = get_random_distance(fi, rng)
                dist = dong_first_rand[key]
                print(f"   [행정동중복][{car_no}] 같은 행정동 {len(dong_groups[key])}개 -> "
                      f"대표 {round(dist, 1)}km, 나머지는 절반 {round(dist / 2, 1)}km")
            else:                                     # 나머지 = 대표의 절반
                dist = round(dong_first_rand[key] / 2, 1)
        else:
            dist = get_random_distance(fi, rng)

        if fi.get('is_flex'):                         # 1799 '~' 날짜: 고정몫이 아님(나머지를 균등 분배받는 날)
            flex_sum += dist
            has_flex = True
        elif 'fixed_range_km' in fi:                  # 우선배정(검사소/정비소/흡입준설 고정 등): 무조건 확보
            priority_sum += dist
        else:
            standard_list.append((dist, fi))

    grouped, ungrouped = {}, []
    for dist, info in standard_list:
        g = info.get('_tilde_group')
        if g is None:
            ungrouped.append(dist)
        else:
            grouped[g] = grouped.get(g, 0.0) + dist
    units = ungrouped + list(grouped.values())

    if len(units) > settings.STANDARD_MAX_COUNT_PER_DAY:
        print(f" -> [알림] {tf['filename']} 목적지 단위 {len(units)}개 -> 상위 {settings.STANDARD_MAX_COUNT_PER_DAY}개만 합산")
        units = sorted(units, reverse=True)[:settings.STANDARD_MAX_COUNT_PER_DAY]

    tf['standard_unit_count'] = len(units)
    tf['longest_standard_dist'] = max(units) if units else 0.0
    tf['priority_dist'] = priority_sum
    tf['bitjikimi_dist'] = bitjikimi_sum
    tf['is_flex'] = has_flex
    tf['flex_hint'] = flex_sum
    tf['is_priority'] = priority_sum > 0 or any(
        ('fixed_range_km' in d) and not d.get('is_flex') for d in destinations)
    tf['is_bitjikimi'] = bool(bitjikimi_sum > 0)
    tf['crew_count'] = day_crew if day_crew is not None else settings.BITJIKIMI_BASE_COUNT
    tf['destinations_count'] = len(destinations)

    # 흡입준설 고정거리만으로 이루어진 날 (SUCTION_KEEP_FIXED 일 때 남는 거리를 받지 않음)
    tf['strict_fixed'] = bool(destinations) and all(d.get('is_suction') for d in destinations)
    # 거리표의 우선배정/빗지킴이가 있는 날: 남는 거리를 받지 않음 ('~'(is_flex)와 흡입준설은 제외)
    tf['hard_fixed'] = bool(tf['is_bitjikimi']) or any(
        ('fixed_range_km' in d) and not d.get('is_flex') and not d.get('is_suction')
        for d in destinations)

    if units:
        tf['base_dist'] = sum(units)
    elif tf['is_priority'] or tf['is_bitjikimi'] or tf['is_flex']:
        tf['base_dist'] = 0.0                         # 고정/'~' 날짜는 일반 pool 에서 제외
    else:
        tf['base_dist'] = float(settings.DEFAULT_DISTANCE)


# =====================================================================
# 10. 거리 배분 (v3 규칙 실제 적용)
# =====================================================================
def allocate_pool(pool, pool_total, leftover_out=None):
    """일반 목적지 날짜들(pool)에 pool_total(km)을 실수로 배분하고 tf['exact_dist']에 저장.
    반환: (성공여부, 경고목록)

    규칙(v3):
      - 모든 날은 최소 base_dist 를 먼저 받는다.
      - 남는 잉여(surplus)는 '목적지 3개 이상'인 날만 받는다.
        가중치 = 목적지 개수 x 최장거리,  상한 = base_dist x MAX_INFLATION_RATIO
      - 목적지 2개 이하인 날은 base_dist 에 고정(잉여 0).
      - 상한에 걸린 날은 상한으로 확정하고 남은 잉여를 나머지 날에 다시 배분(반복).
      - 그래도 남는 잉여(전부 상한/가중치 0)는 '조용히 버리지 않고' 경고 후 base_dist 비례로 분산.
        (STRICT_CAP=True 이면 실패 처리)"""
    warnings = []
    floor_sum = sum(tf['base_dist'] for tf in pool)

    # 기준거리 합이 가용 거리보다 크면 base_dist 비율로 비례 축소
    if floor_sum >= pool_total:
        if floor_sum > pool_total:
            warnings.append(f"일반 목적지 기준거리 합({floor_sum:.1f}km) > 배분 가능 거리({pool_total:.1f}km): 비례 축소")
        for tf in pool:
            tf['exact_dist'] = pool_total * tf['base_dist'] / floor_sum
        return True, warnings

    # 날짜별 가중치/상한 설정 (v3 규칙)
    for tf in pool:
        tf['exact_dist'] = tf['base_dist']
        if tf['standard_unit_count'] <= 2:
            tf['surplus_weight'] = 0.0
            tf['room'] = 0.0                                   # 잉여 흡수 불가
        else:
            tf['surplus_weight'] = tf['standard_unit_count'] * tf['longest_standard_dist']
            tf['room'] = (tf['base_dist'] * (settings.MAX_INFLATION_RATIO - 1.0)
                          if settings.MAX_INFLATION_RATIO is not None else float('inf'))
        print(f"   [배분설정] {tf['filename']}: base={tf['base_dist']:.1f}, 목적지수={tf['standard_unit_count']}, "
              f"최장={tf['longest_standard_dist']:.1f}, weight={tf['surplus_weight']:.1f}, "
              f"흡수가능={'무제한' if tf['room'] == float('inf') else round(tf['room'], 1)}")

    surplus = pool_total - floor_sum
    active = [tf for tf in pool if tf['surplus_weight'] > 0 and tf['room'] > 0]

    while surplus > 1e-9 and active:
        wsum = sum(tf['surplus_weight'] for tf in active)
        capped = [tf for tf in active if surplus * tf['surplus_weight'] / wsum > tf['room'] + 1e-9]
        if not capped:                                          # 아무도 상한에 안 걸리면 한 번에 배분 끝
            for tf in active:
                tf['exact_dist'] += surplus * tf['surplus_weight'] / wsum
            surplus = 0.0
            break
        for tf in capped:                                       # 상한에 걸린 날은 상한까지만 확정
            tf['exact_dist'] += tf['room']
            surplus -= tf['room']
            tf['room'] = 0.0
        active = [tf for tf in active if tf not in capped]

    if surplus > 1e-9:                                          # 흡수처가 없는데 거리가 남은 경우
        msg = f"상한/규칙상 흡수 가능한 날이 없어 잉여 {surplus:.1f}km 가 남음"
        if settings.STRICT_CAP:
            warnings.append(msg + " -> STRICT_CAP 이므로 실패 처리")
            return False, warnings
        if settings.SURPLUS_SCOPE == 'ALL_DAYS' and leftover_out is not None:
            warnings.append(msg + " -> 고정일을 포함한 모든 날짜에 일 거리 비율로 분산")
            leftover_out.append(surplus)                        # 실제 분산은 distribute_distance 에서 처리
        else:
            warnings.append(msg + " -> 상한을 넘겨 base_dist 비례로 분산")
            for tf in pool:
                tf['exact_dist'] += surplus * tf['base_dist'] / floor_sum
    return True, warnings


def split_flex_total(flex_total, n, rng):
    """'~' 날짜 n일에 flex_total(km)을 나눈다. 균등값을 기준으로 날짜마다 ±FLEX_JITTER_KM 흔들되
    합계는 정확히 flex_total 로 유지한다. (정수 km 배분은 최대 잔여법)"""
    if n <= 0:
        return []
    base = flex_total / n
    if n == 1 or settings.FLEX_JITTER_KM <= 0 or flex_total <= 0:
        return largest_remainder([base] * n, flex_total)

    # 평균이 작으면 하한(FLEX_MIN_KM) 밑으로 내려가지 않도록 흔드는 폭을 줄인다.
    amp = min(float(settings.FLEX_JITTER_KM), max(base - settings.FLEX_MIN_KM, 0.0))
    if amp <= 0:
        return largest_remainder([base] * n, flex_total)

    offsets = [rng.uniform(-amp, amp) for _ in range(n)]
    mean = sum(offsets) / n
    offsets = [o - mean for o in offsets]            # 합이 0 이 되도록 -> 총합 유지
    peak = max(abs(o) for o in offsets)
    if peak > amp:                                    # 평균을 뺀 뒤 폭을 넘으면 비율로 줄인다(합 0 유지)
        offsets = [o * amp / peak for o in offsets]
    return largest_remainder([base + o for o in offsets], flex_total)


def distribute_distance(target_files, total_distance, rng=None, pinned_dates=None):
    """고정일(pinned_dates: {'YYYY-MM-DD': km})은 지정값 그대로 두고,
    나머지 날짜에만 [총거리 - 고정값 합계]를 기존 규칙으로 배분한다."""
    pinned_dates = pinned_dates or {}
    fixed = [tf for tf in target_files if tf['date'] in pinned_dates]
    free = [tf for tf in target_files if tf['date'] not in pinned_dates]
    if not fixed:
        return _distribute_core(target_files, total_distance, rng)

    total_int = int(round(total_distance))
    pin_sum = sum(int(pinned_dates[tf['date']]) for tf in fixed)
    remain = total_int - pin_sum
    print(f"   [고정값] {len(fixed)}일 고정 합계 {pin_sum}km -> 나머지 {len(free)}일에 {remain}km 배분")
    for tf in fixed:
        v = int(pinned_dates[tf['date']])
        tf['고정몫'] = 0
        tf['빗지킴이몫'] = 0
        tf['운행거리'] = v
        print(f"   [고정값] {tf['filename']} -> {v}km (사용자 지정)")
    if remain < 0:
        print(f"   -> [오류] 고정값 합계({pin_sum}km) > 구간 총거리({total_int}km)")
        return False
    if not free:
        if remain != 0:
            print(f"   -> [오류] 모든 날이 고정일인데 합계({pin_sum}km) != 구간 총거리({total_int}km)")
            return False
        return True
    if remain == 0:
        print("   -> [경고] 고정값만으로 총거리를 모두 사용해 나머지 날짜는 0km 가 됩니다.")
        for tf in free:
            tf['고정몫'] = 0
            tf['빗지킴이몫'] = 0
            tf['운행거리'] = 0
        return True
    if not _distribute_core(free, remain, rng):
        return False
    return sum(tf['운행거리'] for tf in target_files) == total_int


def _distribute_core(target_files, total_distance, rng=None):
    """구간 총거리를 날짜별 정수 km 로 배분해 tf['운행거리']에 저장.
    순서: (1) 고정업무 확보 -> (2) 일반 날짜 배분 -> (2-1) '~' 날짜 균등 분배
          -> (2-2) 흡수 못 한 잉여 분산 -> (3) 고정업무 합산 -> 합계 검증.
    반환: 성공여부(True/False). 모든 경로에서 반드시 bool 을 반환한다."""
    if rng is None:
        rng = random.Random()
    total_int = int(round(total_distance))
    for tf in target_files:
        tf['고정몫'] = 0
        tf['빗지킴이몫'] = 0
        tf['운행거리'] = 0

    # (1) 고정업무 확보: 우선배정 + 빗지킴이 (각각 반올림)
    for tf in target_files:
        if tf['is_priority']:
            tf['고정몫'] = int(round(tf['priority_dist']))
        if tf['is_bitjikimi']:
            tf['빗지킴이몫'] = int(round(tf['bitjikimi_dist']))
            print(f"   [빗지킴이확인] {tf['filename']} {tf['crew_count']}개조 -> {tf['빗지킴이몫']}km")

    reserved = sum(tf['고정몫'] + tf['빗지킴이몫'] for tf in target_files)

    if reserved > total_int:
        print(f"   -> [경고] 고정업무 합({reserved}km) > 총거리({total_int}km): 비례 축소")
        items = [(tf, '고정몫') for tf in target_files if tf['고정몫']] + \
                [(tf, '빗지킴이몫') for tf in target_files if tf['빗지킴이몫']]
        scaled = largest_remainder([tf[k] * total_int / reserved for tf, k in items], total_int)
        for (tf, k), v in zip(items, scaled):
            tf[k] = v
        reserved = total_int

    pool_total = total_int - reserved
    flex_days = [tf for tf in target_files if tf.get('is_flex')]                    # 1799 '~' 날짜
    pool = [tf for tf in target_files if tf['base_dist'] > 0 and not tf.get('is_flex')]   # 일반 목적지 날짜
    print(f"   [예약합계] 고정={reserved}km, 남는 거리={pool_total}km, 일반 날짜={len(pool)}, '~' 날짜={len(flex_days)}")

    # '~' 날짜가 있으면 일반 날짜는 기준거리(base_dist)까지만 받고, 나머지는 '~' 날짜가 균등하게 받는다.
    general_floor = sum(tf['base_dist'] for tf in pool)
    general_total = min(pool_total, int(round(general_floor))) if flex_days else pool_total

    # (2) 일반 목적지 배분
    leftover_int = 0                       # 일반 날짜가 흡수하지 못해 "모든 날짜"에 나눌 거리
    if pool:
        leftover_out = []
        ok, warns = allocate_pool(pool, float(general_total), leftover_out)
        for w in warns:
            print(f"   -> [경고] {w}")
        if not ok:
            print("   -> [오류] 일반 목적지 거리 배분에 실패했습니다.")
            return False
        leftover_int = int(round(sum(leftover_out)))
        ints = largest_remainder([tf['exact_dist'] for tf in pool], general_total - leftover_int)
        for tf, v in zip(pool, ints):
            tf['운행거리'] = v
    elif pool_total > 0 and not flex_days:
        msg = f"일반 목적지 날짜가 없는데 {pool_total}km 가 남음"
        if settings.STRICT_CAP:
            print(f"   -> [오류] {msg}: STRICT_CAP 이므로 실패 처리")
            return False
        if settings.SURPLUS_SCOPE == 'ALL_DAYS':
            print(f"   -> [경고] {msg}: 모든 날짜에 일 거리 비율로 분산")
            leftover_int = pool_total
        else:
            print(f"   -> [경고] {msg}: 모든 날짜에 균등 분산")
            n = len(target_files)
            for tf, v in zip(target_files, largest_remainder([pool_total / n] * n, pool_total)):
                tf['운행거리'] = v

    # (2-1) '~' 날짜 균등 분배: (남는 거리 - 일반 날짜 몫)을 '~' 날짜 수로 똑같이 나눔 (차이는 최대 1km)
    if flex_days:
        flex_total = pool_total - sum(tf['운행거리'] for tf in pool)
        if flex_total <= 0:
            print("   -> [경고] 고정/일반 날짜만으로 총거리를 모두 사용해 '~' 날짜에 나눌 거리가 없습니다.")
            flex_total = max(flex_total, 0)
        n = len(flex_days)
        shares = split_flex_total(flex_total, n, rng)
        for tf, v in zip(flex_days, shares):
            tf['운행거리'] = v
        print(f"   [~분배] '~' 날짜 {n}일에 {flex_total}km 를 분배 (평균 {flex_total / n:.1f}km, 흔들기 ±{settings.FLEX_JITTER_KM}km): {shares}")

    # (2-2) 일반 날짜가 흡수하지 못한 잉여(주로 '~' 날짜가 없는 차량): 고정 업무일을 제외하고 비율 분산
    if leftover_int > 0:
        receivers = [tf for tf in target_files
                     if not tf.get('hard_fixed')
                     and not (settings.SUCTION_KEEP_FIXED and tf.get('strict_fixed'))]
        if not receivers:
            print("   -> [경고] 모든 날이 고정 업무일이라 제외할 수 없어 전체 날짜에 분산합니다.")
            receivers = list(target_files)
        else:
            skipped_names = [tf['filename'] for tf in target_files if tf not in receivers]
            if skipped_names:
                print(f"   [잉여제외] 고정 업무일은 남는 거리를 받지 않습니다: {skipped_names}")
        weights = [tf['고정몫'] + tf['빗지킴이몫'] + tf['운행거리'] for tf in receivers]
        wsum = sum(weights)
        if wsum <= 0:
            weights, wsum = [1] * len(receivers), len(receivers)
        extras = largest_remainder([leftover_int * w / wsum for w in weights], leftover_int)
        for tf, e in zip(receivers, extras):
            tf['운행거리'] += e
        print(f"   [잉여분산] 남는 {leftover_int}km 를 {len(receivers)}개 날짜에 비율 분산")

    # (3) 고정업무를 최종 거리에 합산
    for tf in target_files:
        tf['운행거리'] += tf['고정몫'] + tf['빗지킴이몫']

    allocated = sum(tf['운행거리'] for tf in target_files)
    if allocated != total_int:
        print(f"   -> [오류] 배분 합계({allocated}km) != ODO 차이({total_int}km)")
        return False
    return True                                   # 이 줄이 빠지면 None 이 반환되어 조용히 실패한다


# =====================================================================
# 11. 소비량 / 잔량 계산 + 검증
# =====================================================================
def distribute_fuel(target_files, fuel_target_total):
    """총 소비 목표(L)를 날짜별 운행거리에 비례해 0.1L 단위로 정확히 배분."""
    weight_sum = sum(tf['운행거리'] for tf in target_files)
    if weight_sum <= 0:
        return False
    units_total = int(round(fuel_target_total * 10))
    exact_units = [units_total * tf['운행거리'] / weight_sum for tf in target_files]
    for tf, u in zip(target_files, largest_remainder(exact_units, units_total)):
        tf['소비량'] = u / 10.0
    return True


def build_daily_values(target_files, start_odo, start_fuel, refuel_amount, is_initial):
    """날짜 순서대로 누계/전일잔량/급유량/잔량을 계산."""
    odo = int(start_odo)
    fuel = round(start_fuel, 1)
    for i, tf in enumerate(target_files):
        tf['전일누계'] = odo
        tf['금일누계'] = tf['운행거리']
        tf['운행계'] = odo + tf['운행거리']
        odo = tf['운행계']

        tf['전일잔량'] = round(fuel, 1)
        tf['급유량'] = round(float(refuel_amount), 1) if (i == 0 and not is_initial) else ""
        added = tf['급유량'] if tf['급유량'] != "" else 0.0
        tf['잔량'] = round(tf['전일잔량'] + added - tf['소비량'], 1)
        fuel = tf['잔량']


def validate_fuel(target_files, car_no):
    """일별 잔량 검증: 음수는 항상 오류, 탱크용량(설정한 차량만) 초과도 오류."""
    cap = settings.TANK_CAPACITY.get(str(car_no))
    ok = True
    for tf in target_files:
        if tf['잔량'] < -0.05:
            print(f"   -> [오류] {tf['filename']} 잔량 음수: {tf['잔량']}L")
            ok = False
        if cap is not None and tf['잔량'] + tf['소비량'] > cap + 0.05:
            print(f"   -> [오류] {tf['filename']} 주유 직후 연료({tf['잔량'] + tf['소비량']:.1f}L)가 탱크용량({cap}L) 초과")
            ok = False
    return ok


# =====================================================================
# 12. 구간 1개 처리
# =====================================================================
def find_car_folder(car_no):
    """TARGET_BASE_DIR(자기 이름 포함) 아래에서 차량번호가 이름에 들어간 가장 얕은 폴더를 찾는다."""
    car_folder, best_depth = None, None
    if str(car_no) in os.path.basename(settings.TARGET_BASE_DIR.rstrip("\\/")):
        car_folder, best_depth = settings.TARGET_BASE_DIR, 0
    for root, dirs, _files in os.walk(settings.TARGET_BASE_DIR):
        rel = os.path.relpath(root, settings.TARGET_BASE_DIR)
        depth = 0 if rel == "." else rel.count(os.sep) + 1
        for d in dirs:
            if str(car_no) in d and (best_depth is None or depth + 1 < best_depth):
                best_depth, car_folder = depth + 1, os.path.join(root, d)
    return car_folder


def period_rng(car_no, start_date, end_date):
    """구간별 난수 생성기. BASE_SEED 가 있으면 (시드+차량+구간)으로 고정 -> 재현 가능."""
    if settings.BASE_SEED is None:
        return random.Random()
    return random.Random(zlib.crc32(f"{settings.BASE_SEED}|{car_no}|{start_date}|{end_date}".encode('utf-8')))


_DAY_KEYS = ('standard_unit_count', 'longest_standard_dist', 'priority_dist', 'bitjikimi_dist', 'is_flex', 'flex_hint',
             'is_priority', 'is_bitjikimi', 'crew_count', 'destinations_count', 'strict_fixed', 'hard_fixed', 'base_dist')


def _merge_day_parts(tf, parts):
    """같은 날짜 여러 장의 분석 결과(parts: analyze_day 가 채운 dict 목록, 첫 장이 맨 앞)를 하루 하나로 합쳐 첫 장(tf)에 넣는다.
    장마다 따로 계산한 기준거리를 더한다. 목적지가 하나도 없는 장은 합산에서 뺀다(없는 장이 기본거리를 더하지 않게). 한 장이면 그대로 복사."""
    use = [p for p in parts if p.get('destinations_count', 0) > 0] or parts[:1]
    out = {
        'standard_unit_count': sum(p['standard_unit_count'] for p in use),
        'longest_standard_dist': max(p['longest_standard_dist'] for p in use),
        'priority_dist': sum(p['priority_dist'] for p in use),
        'bitjikimi_dist': sum(p['bitjikimi_dist'] for p in use),
        'is_flex': any(p['is_flex'] for p in use),
        'flex_hint': sum(p['flex_hint'] for p in use),
        'is_priority': any(p['is_priority'] for p in use),
        'is_bitjikimi': any(p['is_bitjikimi'] for p in use),
        'crew_count': max(p['crew_count'] for p in use),
        'destinations_count': sum(p['destinations_count'] for p in use),
        'strict_fixed': all(p['strict_fixed'] for p in use) and any(p['destinations_count'] > 0 for p in use),
        'hard_fixed': any(p['hard_fixed'] for p in use),
        'base_dist': sum(p['base_dist'] for p in use),
    }
    tf.update(out)


def update_existing_logs(xl, car_no, start_date, end_date, start_odo, end_odo, refuel_amount,
                         is_initial=False, assumed_eff=None, period_info=None, pinned_dates=None):
    """한 주유 구간 처리.
    period_info 딕셔너리가 전달되면 대상 일지 개수(log_count)를 기록한다."""
    car_folder = find_car_folder(car_no)
    if not car_folder:
        print(f"    -> [경고] {car_no} 차량 폴더를 찾지 못했습니다.")
        return 'fail'
    print(f"    -> [확인] {car_no} 차량 폴더: {car_folder}")

    start_year = start_date[:4]
    all_logs = collect_log_files(car_folder, car_no, start_year)       # 폴더 탐색은 1번만

    # ---- 구간 양끝(주유일) 일지가 모두 있어야 계산 ----
    log_dates = {x['date'] for x in all_logs}
    missing = []
    if settings.REQUIRE_START_LOG and start_date not in log_dates:
        missing.append(f"시작일({start_date})")
    if settings.REQUIRE_END_LOG and end_date not in log_dates:
        missing.append(f"종료일({end_date})")
    if missing:
        print(f"    -> [알림] {' / '.join(missing)} 일지가 없어 {start_date}~{end_date} 구간은 계산하지 않습니다.")
        return 'nodata'

    # 규칙: 시작일 포함 / 종료일(주유일) 제외
    period_files = [dict(x) for x in all_logs if start_date <= x['date'] < end_date]
    # 같은 날짜 일지가 여러 장이면 거리·연비는 '첫 장 하나'에만 기록한다. 추가 장(-1, -2 ...)은 목적지만 읽어 첫 장의 하루 거리에 더하고, 추가 장의 계산 칸은 비운다.
    target_files = sorted((x for x in period_files if x.get('page', 0) == 0), key=lambda x: (x['date'], x['path']))
    extras = [x for x in period_files if x.get('page', 0) != 0]
    for tf in target_files:
        tf['extra_sheets'] = sorted((x for x in extras if x['date'] == tf['date'] and os.path.dirname(x['path']) == os.path.dirname(tf['path'])),
                                    key=lambda x: (x.get('page', 0), x['path']))
    if period_info is not None:
        period_info['log_count'] = len(target_files)

    if not target_files:
        print(f"    -> [알림] {start_date}~{end_date} 구간에 처리할 일지가 없습니다.")
        return 'nodata'
    
    total_distance = end_odo - start_odo
    if total_distance < 0:
        print(f"    -> [오류] {start_date}~{end_date} ODO 가 감소했습니다. 입력을 확인하세요.")
        return 'fail'

    avg_km = total_distance / len(target_files)
    if avg_km > settings.WARN_KM_PER_LOG:
        print(f"    -> [경고] 일지 {len(target_files)}개에 총 {total_distance:.0f}km 배분: 일지당 평균 {avg_km:.0f}km "
              f"(구간 중간 일지 누락 여부를 확인하세요)")

    rng = period_rng(car_no, start_date, end_date)

    # (1) 목적지 읽기 + 하루 분석
    for tf in target_files:
        sheets = [tf] + tf.get('extra_sheets', [])
        parts = []
        for sh in sheets:                                       # 장마다 목적지를 읽고 각각 계산한 뒤 아래에서 합산한다
            try:
                rows = xl.read_destinations(sh['path'], settings.CELL_MAPPING['목적지_열'])
            except Exception as e:
                print(f"    -> [오류] {sh['filename']} 목적지 읽기 실패: {e}")
                return 'fail'
            destinations = []
            for row, text in rows:
                infos = parse_destination_cell(text, car_no, row, rng)
                destinations.extend(infos)
                print(f"   [목적지] {sh['filename']} / 행 {row}: '{text}' -> {[i.get('distance') for i in infos]}km")
            part = {'filename': sh['filename'], 'date': sh['date']}
            analyze_day(part, destinations, car_no, rng)
            parts.append(part)
        _merge_day_parts(tf, parts)
        if len(sheets) > 1:
            print(f"   [장 합산] {tf['date']}: {len(sheets)}장 -> 거리·연비는 첫 장({tf['filename']})에만 기록 (장별 기준거리 합 {tf['base_dist']:.1f}km)")

    # (1-2) 고정일 점검: 이 구간 일지에 없는 날짜는 경고
    pinned_dates = dict(pinned_dates or {})
    if pinned_dates:
        have = {tf['date'] for tf in target_files}
        for d in list(pinned_dates):
            if d not in have:
                print(f"    -> [경고] 고정 날짜 {d} 의 일지가 이 구간에 없어 무시합니다.")
                del pinned_dates[d]
        if pinned_dates and sum(pinned_dates.values()) > total_distance:
            print(f"    -> [오류] 고정값 합계({sum(pinned_dates.values())}km) > 구간 총거리({total_distance:.0f}km)")
            return 'fail'

    # (2) 거리 배분
    if not distribute_distance(target_files, total_distance, rng, pinned_dates):
        print("    -> [오류] 거리 배분 단계에서 실패했습니다(위의 [오류]/[경고] 줄을 확인하세요).")
        return 'fail'

    # (3) 소비량 배분: 시작 시 전일잔량 + 급유량 = 구간 총 소비 목표 -> 마지막 날 잔량 0.0
    if is_initial:
        # 운행시작 직후: 이전 기록이 없으므로 추정 연비로 소비량을 정하고, 시작 연료는 총소비로 역산
        if not assumed_eff or assumed_eff <= 0:
            print("    -> [오류] 운행시작 구간의 추정 연비가 올바르지 않습니다.")
            return 'fail'
        for tf in target_files:
            tf['소비량'] = round(tf['운행거리'] / assumed_eff, 1)
        start_fuel = round(sum(tf['소비량'] for tf in target_files), 1)
    else:
        prev = None
        prev_logs = [x for x in all_logs if x['date'] < start_date and x.get('page', 0) == 0]     # 가장 최근 이전 일지 (같은 날짜 여러 장이면 계산값이 있는 첫 장)
        if prev_logs:
            try:
                prev = xl.read_cell(prev_logs[-1]['path'], settings.CELL_MAPPING['잔량'])
                prev = float(prev) if prev is not None else None
            except Exception as e:
                print(f"    -> [경고] 이전 잔량 읽기 실패({prev_logs[-1]['filename']}): {e}")
        if prev is None:
            print(f"    -> [알림] {start_date} 이전 잔량을 못 찾아 0.0L 로 가정합니다.")
        start_fuel = prev if prev is not None else 0.0
        if not distribute_fuel(target_files, start_fuel + float(refuel_amount)):
            print("    -> [오류] 운행거리 합이 0km 라 소비량을 계산할 수 없습니다.")
            return 'fail'

    build_daily_values(target_files, start_odo, start_fuel, refuel_amount, is_initial)

    # (4) 검증 후에만 저장 (검증 실패 시 엑셀을 건드리지 않는다)
    if not validate_fuel(target_files, car_no):
        return 'fail'

    for tf in target_files:
        print(f"        [디버그] {tf['filename']} -> 운행:{tf['운행거리']}km / 소비:{tf['소비량']}L / 잔량:{tf['잔량']}L / "
              f"우선:{tf['is_priority']}(고정 {tf['고정몫']}km) / "
              f"빗지킴이:{tf['is_bitjikimi']}"
              + (f"({tf['crew_count']}개조, {tf['빗지킴이몫']}km)" if tf['is_bitjikimi'] else ""))

    if settings.DRY_RUN:
        print("    -> [DRY_RUN] 엑셀 저장/로그 기록 없이 계산만 수행했습니다.")
        return 'dry'

    all_saved = True
    for tf in target_files:
        try:
            xl.write_log(tf)
            print(f"      - {tf['filename']} 업데이트 완료")
        except Exception as e:
            all_saved = False
            print(f"      - [오류] {tf['filename']} 저장 실패: {e}")
            continue
        for ex in tf.get('extra_sheets', []):                    # 추가 장: 계산 칸을 비운다 (예전에 들어간 값 포함)
            try:
                cleared = xl.clear_log(ex)
                print(f"      - {ex['filename']} 추가 장: " + ("계산 칸을 비움" if cleared else "계산 칸이 이미 비어 있음"))
            except Exception as e:
                all_saved = False
                print(f"      - [오류] {ex['filename']} 계산 칸 비우기 실패: {e}")
    return 'ok' if all_saved else 'fail'


# =====================================================================
# 13. 운행거리 파일 파싱
# =====================================================================
def parse_mileage_data(file_path):
    """운행거리.xlsx -> {차량번호: {'info': {...}, 'records': [{'date','odo','is_start_marker'}...]}}
    레이아웃: 0열=날짜, (1,2)=1번 차량 [ODO, 비고], (3,4)=2번 차량 ... / 0행=이름, 2행=차량번호+연료량."""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"운행거리 파일을 찾을 수 없습니다: {file_path}")

    df = pd.read_excel(file_path, header=None)
    vehicles = []
    for col in range(1, len(df.columns), 2):
        if col + 1 >= len(df.columns):
            continue
        car = df.iloc[2, col]
        if pd.notna(car) and str(car).strip() != '차량번호':
            try:
                vehicles.append({'name': df.iloc[0, col], 'car_number': str(car).strip(),
                                 'fuel_cap': float(df.iloc[2, col + 1]),     # = 1회 급유량(L)
                                 'col_idx': col})
            except (TypeError, ValueError):
                print(f"[경고] 차량번호 {car}의 연료량 값을 읽지 못해 건너뜁니다.")

    history = {}
    dates = df.iloc[4:, 0]
    for v in vehicles:
        tmp = pd.DataFrame({'Date': dates, 'Total_ODO': df.iloc[4:, v['col_idx']],
                            'Note': df.iloc[4:, v['col_idx'] + 1]}).dropna(subset=['Total_ODO', 'Date'])
        records = []
        for _, r in tmp.iterrows():
            try:
                note = str(r['Note']) if pd.notna(r['Note']) else ""
                records.append({'date': pd.to_datetime(r['Date']).strftime('%Y-%m-%d'),
                                'odo': float(r['Total_ODO']),
                                'is_start_marker': '운행시작' in note})
            except Exception as e:
                print(f"[경고] {v['car_number']} 운행거리 행 하나를 읽지 못해 건너뜁니다: {e}")
        history[v['car_number']] = {'info': v, 'records': sorted(records, key=lambda x: x['date'])}
    return history


# =====================================================================
# 15. 실행 제어 (진행률 및 총거리/일지수/6일 미만 경고 표시)
# =====================================================================
_RUN_REPORT = {'refreshed': []}      # 이미 처리돼 있었는데 다시 계산한 구간들의 결과: [(차량, 구간, 상태, 이유), ...]


def run(xl, mileage, processed, pinned=None):
    """엑셀 세션(xl)을 받아 모든 차량/구간을 순차 처리.
    구간 헤더에 총거리(km)와 포함된 일지 수(일수)를 표시하며,
    6일 미만인 경우 [경고: 일지수 부족]을 눈에 띄게 표시한다."""
    pinned = {c: v for c, v in (pinned or {}).items() if v}
    pin_mode = bool(pinned)        # 고정값을 입력했으면: 입력한 차량의 '고정 날짜가 속한 구간'만 계산한다. (로그에 기록이 없는 다른 구간·다른 차량은 건드리지 않는다)
    done_cnt = skipped = 0
    refreshed = _RUN_REPORT['refreshed'] = []        # 다시 계산한 구간의 결과 (아래에서 구간마다 추가)
    force_on = bool(settings.FORCE_PERIOD_DATE) and bool(settings.ONLY_CARS) and len(settings.ONLY_CARS) == 1     # 강제 실행 날짜는 차량 1대 선택 시에만 사용
    if settings.FORCE_PERIOD_DATE and not force_on:
        print(f"  [경고] 강제 실행 날짜({settings.FORCE_PERIOD_DATE})는 처리 차량(ONLY_CARS)을 한 대만 지정했을 때만 사용합니다. 무시합니다.")

    target_cars = {
        c: d for c, d in mileage.items()
        if (settings.ONLY_CARS is None or c in settings.ONLY_CARS) and (not pin_mode or c in pinned)
    }

    def _pin_hits(c, recs_):                         # 차량 c 의 고정 날짜가 속한 구간 번호들 (주유일 포함 ~ 다음 주유일 제외)
        return {j for j in range(1, len(recs_)) for d in pinned.get(c, {}) if recs_[j - 1]['date'] <= d < recs_[j]['date']}
    if pin_mode:
        total_periods = sum(len(_pin_hits(c, d['records'])) for c, d in target_cars.items())
        print("  [고정값 계산] 고정값을 입력한 구간만 계산합니다. 로그에 기록이 없는 다른 구간·차량은 계산하지 않습니다.")
    else:
        total_periods = sum(max(0, len(d['records']) - 1) for d in target_cars.values())
    current_period_idx = 0

    print(f"\n{'='*75}")
    print(f" [작업 시작] 총 처리 대상 차량: {len(target_cars)}대 | 총 주유 구간: {total_periods}건")
    print(f"{'='*75}")

    for car_no, data in target_cars.items():
        recs = data['records']
        processed.setdefault(car_no, [])
        car_name = data['info']['name']

        print(f"\n▶ [{car_name} - {car_no}] 차량 작업 진입 (구간 {max(0, len(recs)-1)}건)")

        car_folder = find_car_folder(car_no)
        if not car_folder:
            skipped_periods = max(0, len(recs) - 1)
            current_period_idx += skipped_periods
            pct = (current_period_idx / total_periods * 100) if total_periods > 0 else 100.0
            print(f"  - [건너뜀] {car_no} 차량 일지 폴더가 '{settings.TARGET_BASE_DIR}' 아래에 없습니다. (진행률: {pct:.1f}%)")
            continue

        if len(recs) < 2:
            print("  - [알림] ODO 기록이 2건 미만이라 처리할 주유 주기가 없습니다.")
            continue

        # 차량 폴더 내 모든 일지 날짜 목록 미리 수집 (헤더에서 일지 개수 즉시 계산용)
        start_year = recs[0]['date'][:4]
        car_all_logs = collect_log_files(car_folder, car_no, start_year)
        car_log_dates = {x['date'] for x in car_all_logs}

        # "날짜 마지막 구간 갱신": 이 차량에서 다시 계산할 "마지막 구간"을 정한다.
        #  - 마지막 주유 구간에 일지가 있으면 그 구간
        #  - 마지막 주유 구간에 일지가 없으면(시작일/종료일 일지 또는 구간 안의 일지가 없음) 바로 전 구간,
        #    그 구간도 일지가 없으면 그 전 구간 ... 순서로 일지가 있는 가장 가까운 앞 구간
        reproc_i = None
        if settings.REPROCESS_LAST_PERIOD and not pin_mode:      # 고정값 계산 때는 '마지막 구간 재갱신'을 쓰지 않는다
            def _has_logs(j):                                   # update_existing_logs 와 같은 기준으로 일지 유무 확인
                sd, ed = recs[j - 1]['date'], recs[j]['date']
                if settings.REQUIRE_START_LOG and sd not in car_log_dates:
                    return False
                if settings.REQUIRE_END_LOG and ed not in car_log_dates:
                    return False
                return any(sd <= d < ed for d in car_log_dates)
            _last_j = len(recs) - 1
            reproc_i = next((j for j in range(_last_j, 0, -1) if _has_logs(j)), None)
            if reproc_i is None:
                print("  - [재갱신] 이 차량은 일지가 있는 구간이 없어 다시 계산할 구간이 없습니다.")
            elif reproc_i == _last_j:
                print(f"  - [재갱신] 대상 구간: {recs[reproc_i - 1]['date']}_to_{recs[reproc_i]['date']} (마지막 구간)")
            else:
                print(f"  - [재갱신] 마지막 구간({recs[_last_j - 1]['date']}_to_{recs[_last_j]['date']})에 일지가 없어, "
                      f"일지가 있는 바로 전 구간 {recs[reproc_i - 1]['date']}_to_{recs[reproc_i]['date']} 을(를) 대신 다시 계산합니다.")
        reproc_seen = False

        if force_on and not any(recs[j - 1]['date'] <= settings.FORCE_PERIOD_DATE < recs[j]['date'] for j in range(1, len(recs))):
            print(f"  - [경고] 강제 실행 날짜 {settings.FORCE_PERIOD_DATE} 는 {car_no} 의 어떤 주유 구간에도 속하지 않습니다(주유일 당일은 다음 구간).")
        # 고정 날짜가 어느 구간에도 속하지 않으면 미리 알림
        for d in sorted(pinned.get(car_no, {})):
            in_period = any(recs[j - 1]['date'] <= d < recs[j]['date'] for j in range(1, len(recs)))
            if not in_period and d >= recs[-1]['date']:
                print(f"  - [경고] 고정 날짜 {d} 는 {car_no} 의 마지막 주유일({recs[-1]['date']}) 이후라 아직 닫히지 않은 구간입니다. "
                      f"이 날짜는 아직 닫히지 않은 구간이라 계산할 수 없습니다. 다음 ODO를 기록한 뒤 다시 하세요.")
            elif not in_period:
                print(f"  - [경고] 고정 날짜 {d} 는 {car_no} 의 첫 주유 기록({recs[0]['date']}) 이전이라 속한 구간이 없습니다.")
            elif d not in car_log_dates:
                print(f"  - [경고] 고정 날짜 {d} 의 일지 파일이 없습니다.")

        for i in range(1, len(recs)):
            prev, curr = recs[i - 1], recs[i]
            period_pinned = {d: v for d, v in pinned.get(car_no, {}).items()
                             if prev['date'] <= d < curr['date']}
            if pin_mode and not period_pinned:       # 고정값 계산: 고정 날짜가 없는 구간은 로그 기록이 있든 없든 건드리지 않는다
                continue
            current_period_idx += 1
            progress_pct = (current_period_idx / total_periods * 100) if total_periods > 0 else 100.0
            key = f"{prev['date']}_to_{curr['date']}"
            period_dist = int(round(curr['odo'] - prev['odo']))

            # 해당 구간에 포함된 실제 일지 파일 개수 계산 (start_date <= date < end_date)
            period_log_count = sum(1 for d in car_log_dates if prev['date'] <= d < curr['date'])

            # 설정한 일수(WARN_LOG_DAYS_THRESHOLD) 이하인 경우 경고 문구 생성 (0 < 일지수 <= 설정값)
            warn_tag = ""
            if 0 < period_log_count <= settings.WARN_LOG_DAYS_THRESHOLD:
                warn_tag = f" ⚠️ [경고: {settings.WARN_LOG_DAYS_THRESHOLD}일 이하]"
            elif period_log_count == 0:
                warn_tag = " (일지 없음)"

            # --- 헤더 출력 ---
            print(f"\n{'-'*75}")
            print(f" [{progress_pct:5.1f}%] ({current_period_idx}/{total_periods}) [{car_name} - {car_no}] 구간: {key}")
            print(f"       -> 거리={period_dist}km, {period_log_count}일{warn_tag} (성공 누적: {done_cnt}건 | 스킵: {skipped}건)")
            print(f"{'-'*75}")

            refresh_reason = None                    # 이미 처리된 구간을 다시 계산하는 경우에만 이유가 들어간다
            if key in processed[car_no]:
                if period_pinned:
                    refresh_reason = '고정값 적용'
                    print(f"  - {key} 은(는) 이미 처리됐지만 고정값 {period_pinned} 이 있어 다시 계산합니다.")
                elif force_on and prev['date'] <= settings.FORCE_PERIOD_DATE < curr['date']:
                    refresh_reason = '실행구간 날짜'
                    print(f"  - [강제실행] {key} 은(는) 이미 처리됐지만 지정한 날짜({settings.FORCE_PERIOD_DATE})가 속한 구간이라 다시 계산합니다.")
                elif settings.REPROCESS_LAST_PERIOD and i == reproc_i:
                    reproc_seen = True
                    refresh_reason = '마지막 구간 갱신'
                    print(f"  - [재갱신] {key} 은(는) 이미 처리됐지만 '마지막 구간'이라 다시 계산해 일지를 덮어씁니다.")
                else:
                    print(f"  - {key} 스킵 (이미 처리됨)")
                    skipped += 1
                    continue

            is_initial = prev['is_start_marker']
            eff = None
            if is_initial:
                if i + settings.MIN_FILLUPS_AFTER_INITIAL >= len(recs):
                    print(f"  => {key} '운행시작' 감지, 이후 주유가 {max(0, len(recs) - i - 1)}번뿐이라 보류")
                    if pin_mode:
                        continue
                    break
                fuel = data['info']['fuel_cap']
                if fuel <= 0:
                    print("  => [오류] 연료량이 0 이하라 초기 연비를 계산할 수 없습니다.")
                    if pin_mode:
                        continue
                    break
                effs = [(recs[j + 1]['odo'] - recs[j]['odo']) / fuel
                        for j in range(i, i + settings.MIN_FILLUPS_AFTER_INITIAL)]
                eff = sum(effs) / len(effs)
                print(f"  => {key} 이후 주유 {settings.MIN_FILLUPS_AFTER_INITIAL}건으로 연비 {eff:.2f}km/L 역산")

            print(f"  => {key} 처리 중...")
            status = update_existing_logs(xl, car_no, prev['date'], curr['date'], prev['odo'], curr['odo'],
                                          data['info']['fuel_cap'], is_initial, eff,
                                          pinned_dates=period_pinned)
            if refresh_reason:                       # 다시 계산한 구간은 결과를 따로 모아 둔다
                refreshed.append((car_no, key, status, refresh_reason))

            if status == 'ok':
                if key not in processed[car_no]:
                    processed[car_no].append(key)
                done_cnt += 1
                save_log_atomic(settings.FILES['log_file'], processed)
            elif status == 'dry':
                continue
            elif status == 'nodata' and settings.SKIP_PERIOD_WITHOUT_LOGS:
                print(f"  => [건너뜀] {key}: 일지 없음/부족 -> 로그에 기록하지 않고 다음 구간 계속")
                continue
            else:
                if pin_mode:                         # 고정값 계산: 이 구간이 실패해도 같은 차량의 다른 고정값 구간은 계속 계산한다
                    print(f"  => [실패] {key} 상태={status}: 이 구간은 계산하지 못했습니다. 위의 [오류]/[알림]을 확인하세요. (로그에 기록하지 않음)")
                    continue
                print(f"  => [중단] {key} 상태={status}: {car_no} 차량의 이후 구간은 다음 실행으로 넘깁니다.")
                if settings.REPROCESS_LAST_PERIOD and reproc_i is not None and not reproc_seen:
                    print(f"  - [재갱신] 앞 구간에서 중단되어 재갱신 대상 구간({recs[reproc_i - 1]['date']}_to_{recs[reproc_i]['date']})까지 가지 못했습니다. 위의 [오류]/[알림]을 먼저 해결하세요.")
                break

    return done_cnt, skipped


def load_all():
    """경로 점검 + 거리표/로그/운행거리 읽기.
    성공: (processed, mileage, None) / 실패: (None, None, 오류 문구)"""
    global STANDARD_DISTANCES

    for label, p in (("일지 폴더", settings.TARGET_BASE_DIR), ("운행거리 파일", settings.FILES['mileage_file']),
                     ("목적지 거리표", settings.FILES['distance_table'])):
        if not os.path.exists(p):
            return None, None, f"{label}을(를) 찾을 수 없습니다: {p}"

    try:
        STANDARD_DISTANCES = {**settings.STANDARD_DISTANCES_REGEX,
                              **load_standard_distances_from_excel(settings.FILES['distance_table'])}
    except Exception as e:
        return None, None, f"목적지 거리표 분석 실패: {e}"

    try:
        os.makedirs(os.path.dirname(settings.FILES['log_file']), exist_ok=True)
    except OSError as e:
        return None, None, f"로그 폴더를 만들 수 없습니다: {e}"

    processed = {}
    if os.path.exists(settings.FILES['log_file']):
        try:
            with open(settings.FILES['log_file'], 'r', encoding='utf-8') as f:
                processed = json.load(f)
        except (json.JSONDecodeError, OSError) as e:
            print(f"[경고] 로그를 읽지 못해 빈 기록으로 시작합니다: {e}")

    try:
        mileage = parse_mileage_data(settings.FILES['mileage_file'])
    except Exception as e:
        return None, None, f"운행거리 파일 분석 실패: {e}"
    if not mileage:
        return None, None, "처리할 차량 데이터가 없습니다."
    return processed, mileage, None
