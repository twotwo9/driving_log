# -*- coding: utf-8 -*-
"""logsheet_read.py - 일지 파일 읽기와 기록 만들기

[역할] 일지 xlsx 의 시트에서 차량번호·날짜·누계·급유량·용무·목적지를 읽어 기록(사전)으로 만들고(SheetReader, extract_records), 빈 값 채우기·같은 날 합치기·용무/목적지 확정, 읽을 파일 수집(collect_target_files)을 한다.
[이 파일을 고치는 경우] 일지 양식(라벨)을 읽는 규칙, 같은 날 합치는 규칙, 읽을 파일 이름 규칙을 바꿀 때.
[불러다 쓰는 파일] logsheet_run
[이 파일이 부르는 파일] logsheet_config, logsheet_util
[참고] 통합 출력(차량운행일지 전체 시트 -> 결과 엑셀)의 백엔드이다. 화면(tkinter)은 전혀 모른다. 설정값은 logsheet_config 한 곳(C.이름)에 둔다.
"""
import io
import os
import openpyxl
from datetime import datetime, date
import logsheet_config as C
from report_control import checkpoint
from logsheet_util import (
    _cell_rc,
    clean_label,
    dedup,
    file_group_key,
    get_output_path,
    has_valid_ext,
    is_in_range,
    is_valid_name,
    natural_key,
    normalize_vehicle,
    parse_filename_info,
    to_float,
    to_number,
    value_to_date,
    vehicle_key,
)


# ------------------------------------------------------------
# 시트 리더
# ------------------------------------------------------------
class SheetReader:
    def __init__(self, ws):
        self.ws = ws
        self.max_row = ws.max_row
        self.max_col = ws.max_column

        self.merge_map = {}
        for rng in ws.merged_cells.ranges:
            checkpoint()
            origin = (rng.min_row, rng.min_col)
            for r in range(rng.min_row, rng.max_row + 1):
                checkpoint()
                for c in range(rng.min_col, rng.max_col + 1):
                    checkpoint()
                    self.merge_map[(r, c)] = origin

        self.labels = []
        for row in ws.iter_rows():
            checkpoint()
            for cell in row:
                checkpoint()
                if isinstance(cell.value, str):
                    t = clean_label(cell.value)
                    if t:
                        self.labels.append((cell.row, cell.column, t))

    def get(self, r, c):
        o = self.merge_map.get((r, c), (r, c))
        return self.ws.cell(row=o[0], column=o[1]).value, o[0], o[1]

    def find_all(self, keywords):
        exact = [(r, c) for r, c, t in self.labels if t in keywords]
        if exact:
            return exact
        return [(r, c) for r, c, t in self.labels
                if t not in C.KNOWN_LABELS and any(k in t for k in keywords)]

    def value_right(self, keywords, numeric_only=True):
        cells = self.find_all(keywords)
        if not cells:
            return None, False
        for r, c in cells:
            checkpoint()
            origin = self.merge_map.get((r, c), (r, c))
            for cc in range(c + 1, self.max_col + 1):
                checkpoint()
                v, orow, ocol = self.get(r, cc)
                if (orow, ocol) == origin:
                    continue
                if v is None or (isinstance(v, str) and not v.strip()):
                    continue
                if clean_label(v) in C.KNOWN_LABELS:
                    break
                if numeric_only:
                    n = to_number(v)
                    if n is None:
                        continue
                    return n, True
                return str(v).strip(), True
        return None, True

    def read_date(self):
        v, _, _ = self.get(*_cell_rc(C.DATE_CELL))
        d = value_to_date(v)
        if d or C.DATE_A7_ONLY:
            return d
        for row in self.ws.iter_rows(min_row=1, max_row=min(C.DATE_SCAN_ROWS, self.max_row)):
            checkpoint()
            for cell in row:
                checkpoint()
                if isinstance(cell.value, (datetime, date, str)):
                    d = value_to_date(cell.value)
                    if d and d.year >= 2000:
                        return d
        return None

    def column_items(self, header_rc):
        hr, hc = header_rc
        items = []
        for rr in range(hr + 1, self.max_row + 1):
            checkpoint()
            v, orow, _ = self.get(rr, hc)
            if v is None or orow <= hr:
                continue
            text = str(v).strip()
            if not text:
                continue
            t = clean_label(text)
            if t.startswith(C.STOP_PREFIXES) or t in C.KNOWN_LABELS:
                break
            items.append(text)
        return items

    def trip_info(self, notes, sheet_label):
        """반환: (용무 목록, 목적지 목록) - 중복 제거 없이 시트에 적힌 그대로"""
        p_cells = self.find_all(["용무"])
        d_cells = self.find_all(["경유지및목적지", "경유지", "목적지"])

        if p_cells:
            p_rc = p_cells[0]
        else:
            p_rc = (C.FALLBACK_HEADER_ROW, C.FALLBACK_PURPOSE_COL)
            notes.append(f"{sheet_label}: '용무' 라벨 없음 → B15 기준으로 대체")
        if d_cells:
            d_rc = d_cells[0]
        else:
            d_rc = (C.FALLBACK_HEADER_ROW, C.FALLBACK_DEST_COL)
            notes.append(f"{sheet_label}: '목적지' 라벨 없음 → C15 기준으로 대체")

        return self.column_items(p_rc), self.column_items(d_rc)


# ------------------------------------------------------------
# 용무/목적지 확정, 날짜·차량 채우기, 같은 날 합치기
# ------------------------------------------------------------
def finalize_trip(rec):
    p = list(rec["_purposes"])
    d = list(rec["_dests_raw"])
    if not C.KEEP_DUPLICATES:
        p, d = dedup(p), dedup(d)
    rec["용무"] = C.JOIN_SEP.join(p)
    rec["목적지"] = C.JOIN_SEP.join(d)
    rec["목적지(개수)"] = len(d)


def inherit_missing(records, notes):
    """날짜/차량번호가 빈 기록을 같은 파일 묶음의 값으로 채운다 (값이 정확히 하나일 때만)."""
    filled = 0
    groups = {}
    for r in records:
        checkpoint()
        groups.setdefault(file_group_key(r["파일명"]), []).append(r)
    for recs in groups.values():
        checkpoint()
        dates = {r["날짜"] for r in recs if r["날짜"]}
        vehs = {vehicle_key(r["차량번호"]) for r in recs if vehicle_key(r["차량번호"])}
        for r in recs:
            checkpoint()
            label = f"{r['파일명']}[{r['시트명']}]"
            if r["날짜"] is None and len(dates) == 1:
                r["날짜"] = next(iter(dates))
                notes.append(f"{label}: 날짜 없음 → 같은 파일 묶음의 날짜 {r['날짜']} 사용")
                filled += 1
            if vehicle_key(r["차량번호"]) is None and len(vehs) == 1:
                r["차량번호"] = next(iter(vehs))
                notes.append(f"{label}: 차량번호 없음 → 같은 파일 묶음의 차량 {r['차량번호']} 사용")
                filled += 1
    return filled


def merge_same_day(records, notes):
    """같은 차량 + 같은 날짜 기록을 1건으로 합친다. 반환: (합쳐진 records, 줄어든 건수)"""
    out, index = [], {}
    merged_away = 0
    for rec in records:
        checkpoint()
        veh = vehicle_key(rec["차량번호"])
        key = (veh, rec["날짜"]) if (veh and rec["날짜"]) else None
        if key is None or key not in index:
            rec["_sources"] = [f"{rec['파일명']}[{rec['시트명']}]"]
            out.append(rec)
            if key is not None:
                index[key] = rec
            continue

        base = index[key]
        merged_away += 1
        src = f"{rec['파일명']}[{rec['시트명']}]"
        base["_sources"].append(src)

        base["_purposes"].extend(rec["_purposes"])
        base["_dests_raw"].extend(rec["_dests_raw"])

        for h in C.MERGE_NUM_HEADERS:
            checkpoint()
            bv, rv = base[h], rec[h]
            if h == "급유량(L)":
                if to_float(bv) == 0 and to_float(rv) > 0:
                    base[h] = rv
                elif to_float(bv) > 0 and to_float(rv) > 0 and to_float(bv) != to_float(rv):
                    notes.append(f"{src}: 같은 날({key[1]}, 차량 {key[0]}) 급유량 불일치 "
                                 f"{bv} ≠ {rv} → 먼저 읽은 값 사용")
                continue
            if bv is None and rv is not None:
                base[h] = rv
            elif bv is not None and rv is not None and to_float(bv) != to_float(rv):
                notes.append(f"{src}: 같은 날({key[1]}, 차량 {key[0]}) {h} 불일치 "
                             f"{bv} ≠ {rv} → 먼저 읽은 값 사용")
    return out, merged_away


# ------------------------------------------------------------
# 추출
# ------------------------------------------------------------
def load_workbook_any(file_path):
    """확장자가 '.xlsx-1'처럼 특이해도 읽을 수 있도록 메모리로 읽어서 연다."""
    with open(file_path, "rb") as f:
        data = io.BytesIO(f.read())
    return openpyxl.load_workbook(data, data_only=True)


def extract_records(file_path, rel_name, notes, stats):
    records, sheet_errors, empty_sheets = [], [], []
    fn_date, fn_veh = parse_filename_info(os.path.basename(file_path))
    wb = load_workbook_any(file_path)
    try:
        for ws in wb.worksheets:
            checkpoint()
            sheet_name = ws.title
            label = f"{rel_name}[{sheet_name}]"
            if ws.sheet_state != "visible" and not C.INCLUDE_HIDDEN_SHEETS:
                continue
            try:
                sr = SheetReader(ws)

                is_form = bool(sr.find_all(["차량번호"])) and bool(
                    sr.find_all(["금일누계"]) or sr.find_all(["운행계"]))
                has_trip_label = bool(sr.find_all(["용무"]) or
                                      sr.find_all(["경유지및목적지", "경유지", "목적지"]))
                cont = False
                if not is_form:
                    if C.INCLUDE_CONTINUATION_SHEETS and has_trip_label:
                        cont = True
                    else:
                        empty_sheets.append(label + " (일지 양식 아님)")
                        continue

                vehicle, _ = sr.value_right(["차량번호"], numeric_only=False)
                raw_vehicle = vehicle
                vehicle = normalize_vehicle(vehicle)
                if vehicle is None and C.FALLBACK_FROM_FILENAME and fn_veh:
                    vehicle = fn_veh
                    notes.append(f"{label}: 시트에 차량번호 없음 → 파일명 '{fn_veh}' 사용")
                if vehicle is not None and vehicle not in C.VEHICLE_NUMBERS:
                    notes.append(f"{label}: 차량번호 '{raw_vehicle}' → 지정 번호 없음(원본 유지)")

                the_date = sr.read_date()
                if the_date is None and C.FALLBACK_FROM_FILENAME and fn_date:
                    the_date = fn_date
                    notes.append(f"{label}: {C.DATE_CELL} 날짜 없음 → 파일명 날짜 {fn_date} 사용")

                purposes, dests_raw = sr.trip_info(notes, label)

                if vehicle is None and the_date is None and not (purposes or dests_raw):
                    empty_sheets.append(label)
                    continue
                if cont and not (purposes or dests_raw):
                    empty_sheets.append(label + " (이어지는 장인데 내용 없음)")
                    continue
                if cont:
                    notes.append(f"{label}: 차량번호/누계 라벨 없음 → 이어지는 장으로 보고 "
                                 f"용무·목적지만 읽음 (같은 날 기록에 합침)")

                fuel, fuel_found = sr.value_right(["급유량"])
                if not fuel_found and not cont:
                    notes.append(f"{label}: '급유량' 라벨 없음 → 0 처리")

                records.append({
                    "파일명": rel_name,
                    "시트명": sheet_name,
                    "연번": None,
                    "차량번호": vehicle,
                    "날짜": the_date,
                    "금일누계(km)": sr.value_right(["금일누계"])[0],
                    "전일누계(km)": sr.value_right(["전일누계"])[0],
                    "운행계(km)": sr.value_right(["운행계"])[0],
                    "전일잔량(L)": sr.value_right(["전일잔량"])[0],
                    "급유량(L)": fuel if fuel is not None else 0,
                    "소비량(L)": sr.value_right(["소비량"])[0],
                    "잔량(L)": sr.value_right(["잔량"])[0],
                    "용무": "",
                    "목적지(개수)": 0,
                    "구간거리(km)": None,
                    "운행일수": None,
                    "목적지": "",
                    "_purposes": list(purposes),
                    "_dests_raw": list(dests_raw),
                    "_cont": cont,
                })
            except Exception as e:
                sheet_errors.append((label, str(e)))
    finally:
        wb.close()
    return records, sheet_errors, empty_sheets


def collect_target_files(path):
    """반환: (읽을 파일, 패턴 제외, .xls 미지원, 기간 제외(파일 단위, 항상 빈 목록))"""
    out_abs = {os.path.abspath(C.OUTPUT_PATH), os.path.abspath(get_output_path())}
    if os.path.isfile(path):
        if has_valid_ext(path):
            return [path], [], [], []
        raise ValueError(f"xlsx/xlsm 파일이 아닙니다: {path}")
    if not os.path.isdir(path):
        raise ValueError(f"유효한 파일 또는 폴더가 아닙니다: {path}")

    valid, skipped, unsupported, out_of_range = [], [], [], []
    for root, _, names in os.walk(path):
        checkpoint()
        for n in names:
            checkpoint()
            fp = os.path.join(root, n)
            low = n.lower()
            if n.startswith("~$"):
                continue
            if os.path.abspath(fp) in out_abs or low.endswith(".bak.xlsx"):
                continue
            if low.endswith(".xls"):
                unsupported.append(fp)
            elif has_valid_ext(n):
                if not is_valid_name(n):
                    skipped.append(fp)
                elif is_in_range(os.path.relpath(fp, path)):
                    valid.append(fp)
                else:
                    out_of_range.append(fp)
    return (sorted(valid, key=natural_key), sorted(skipped, key=natural_key),
            sorted(unsupported, key=natural_key), sorted(out_of_range, key=natural_key))
