# -*- coding: utf-8 -*-
"""logsheet_out.py - 결과 엑셀 쓰기

[역할] 읽은 기록을 결과 엑셀에 쓴다: 새로 쓰기/이어쓰기, 서식·테두리, 구간마다 굵은 선과 구간거리·운행일수·목적지(개수) 열(사용 여부는 설정), 일지 부족 구간 색 표시, 마지막 행 색 표시, 구간 요약, 임시 파일로 저장(save_atomic), 이어쓰기 열 구성 확인(check_layout), 진행 표시와 목록 출력.
[이 파일을 고치는 경우] 결과 엑셀의 열, 서식, 색 표시, 요약 규칙을 바꿀 때.
[불러다 쓰는 파일] logsheet_run
[이 파일이 부르는 파일] logsheet_config, logsheet_util
[참고] 통합 출력(차량운행일지 전체 시트 -> 결과 엑셀)의 백엔드이다. 화면(tkinter)은 전혀 모른다. 설정값은 logsheet_config 한 곳(C.이름)에 둔다.
"""
import os
import re
import shutil
import sys
import openpyxl
from datetime import datetime, date
from openpyxl.styles import Font, Border
from openpyxl.utils import get_column_letter
import logsheet_config as C
from report_control import checkpoint, stage, commit
from logsheet_util import is_blank, is_valid_name, normalize_vehicle, to_float, vehicle_key


# ------------------------------------------------------------
# 결과 파일 처리
# ------------------------------------------------------------
def save_atomic(wb, path):
    """임시 파일에 저장한 뒤 교체한다. 실패하면 임시 파일을 지우고 예외를 다시 던진다."""
    tmp = path + ".tmp"
    try:
        stage("결과를 임시 파일에 저장하는 중... (취소 요청은 저장 후 확인)")
        wb.save(tmp)
        checkpoint()
        commit(lambda: os.replace(tmp, path))
    except BaseException:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except OSError:
            pass
        raise


def remove_invalid_rows(output_path):
    if not os.path.exists(output_path):
        C.log("결과 파일이 아직 없어 정리할 행이 없습니다.")
        return
    backup = output_path[:-5] + ".bak.xlsx"
    shutil.copy2(output_path, backup)
    C.log(f"[백업] {backup}")

    wb = openpyxl.load_workbook(output_path)
    ws = wb.active
    bad = []
    for r in range(ws.max_row, 1, -1):
        checkpoint()
        v = ws.cell(r, 1).value
        if v is not None and not is_valid_name(os.path.basename(str(v))):
            bad.append(r)
    for r in bad:
        checkpoint()
        ws.delete_rows(r)
    save_atomic(wb, output_path)
    C.log(f"[정리] 잘못 들어간 행 {len(bad)}개 삭제: {sorted(bad)}\n")


def format_header_text(text):
    if text is None:
        return text
    return re.sub(r"\s*\(", "\n(", str(text))


def to_date_obj(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    return None


def reset_borders(ws, top_r, bot_r, left_c, right_c, base_border):
    for r in range(top_r, bot_r + 1):
        checkpoint()
        for c in range(left_c, right_c + 1):
            checkpoint()
            ws.cell(r, c).border = base_border


def is_fill_color(cell, rgb_suffix):
    f = cell.fill
    return (f is not None and f.fill_type == "solid"
            and str(f.start_color.rgb or "").upper().endswith(rgb_suffix))


def clear_incomplete_marks(ws, top_r, bot_r, left_c, right_c):
    """이전 실행에서 칠한 '일지 부족' 색(현재 색 + 선택 가능한 모든 기본 색)만 지운다.
    노란색 등 다른 색은 유지한다."""
    colors = {h for _, h in C.COLOR_PRESETS} | {C.INCOMPLETE_RGB}
    colors.discard(C.YELLOW_RGB)
    for r in range(top_r, bot_r + 1):
        checkpoint()
        for c in range(left_c, right_c + 1):
            checkpoint()
            cell = ws.cell(r, c)
            f = cell.fill
            if f is not None and f.fill_type == "solid":
                rgb = str(f.start_color.rgb or "").upper()[-6:]
                if rgb in colors:
                    cell.fill = C.NO_FILL


def mark_row_incomplete(ws, row, left_c, right_c):
    """해당 행(left_c~right_c)을 일지 부족 색으로 칠한다. 노란색 셀은 설정에 따라 유지/덮어씀."""
    for c in range(left_c, right_c + 1):
        checkpoint()
        cell = ws.cell(row, c)
        if is_fill_color(cell, C.YELLOW_RGB) and not C.INCOMPLETE_OVERRIDES_YELLOW:
            continue
        cell.fill = C.INCOMPLETE_FILL


def clear_last_row_marks(ws, top_r, bot_r, left_c, right_c):
    """이전 실행에서 칠한 '마지막 행' 색(현재 색 + 선택 가능한 기본 색)만 지운다. 노란색·일지 부족 색 등 다른 색은 유지한다."""
    colors = {h for _, h in C.LAST_ROW_COLOR_PRESETS} | {C.LAST_ROW_RGB}
    colors.discard(C.YELLOW_RGB)
    colors -= {h for _, h in C.COLOR_PRESETS} | {C.INCOMPLETE_RGB}          # 일지 부족 색과 같은 색이면 건드리지 않는다
    for r in range(top_r, bot_r + 1):
        checkpoint()
        for c in range(left_c, right_c + 1):
            checkpoint()
            cell = ws.cell(r, c)
            f = cell.fill
            if f is not None and f.fill_type == "solid":
                rgb = str(f.start_color.rgb or "").upper()[-6:]
                if rgb in colors:
                    cell.fill = C.NO_FILL


def find_last_data_row(ws, max_r, ncol):
    """결과 시트 맨 아래 데이터 줄(값이 하나라도 있는 마지막 줄). 없으면 None."""
    for r in range(max_r, 1, -1):
        checkpoint()
        if any(ws.cell(r, c).value is not None for c in range(1, ncol + 1)):
            return r
    return None


def mark_row_last(ws, row, left_c, right_c):
    """해당 행(left_c~right_c)을 마지막 행 색으로 칠한다. 노란색(이번 회차 표시) 셀은 그대로 둔다."""
    for c in range(left_c, right_c + 1):
        checkpoint()
        cell = ws.cell(row, c)
        if is_fill_color(cell, C.YELLOW_RGB):
            continue
        cell.fill = C.LAST_ROW_FILL


def apply_thick_outer_border(ws, top_r, bot_r, left_c, right_c, thick_style):
    for r in range(top_r, bot_r + 1):
        checkpoint()
        for c in range(left_c, right_c + 1):
            checkpoint()
            cell = ws.cell(r, c)
            curr = cell.border
            top = thick_style if r == top_r else (curr.top if curr else None)
            bottom = thick_style if r == bot_r else (curr.bottom if curr else None)
            left = thick_style if c == left_c else (curr.left if curr else None)
            right = thick_style if c == right_c else (curr.right if curr else None)
            cell.border = Border(top=top, bottom=bottom, left=left, right=right)


def find_last_yellow_row(ws, last_row):
    for r in range(last_row, 1, -1):
        checkpoint()
        if is_fill_color(ws.cell(r, 1), C.YELLOW_RGB):
            return r
    return None


def focus_on_row(ws, target_row, first_col_letter, context_rows):
    top_row = max(2, target_row - context_rows)
    view = ws.sheet_view
    uniq = {}
    for sel in view.selection:
        checkpoint()
        uniq[sel.pane] = sel
    view.selection = list(uniq.values())
    if view.pane is not None:
        view.pane.topLeftCell = f"{first_col_letter}{top_row}"
        for sel in view.selection:
            checkpoint()
            if sel.pane == "bottomRight":
                sel.activeCell = f"{first_col_letter}{target_row}"
                sel.sqref = f"{first_col_letter}{target_row}"
    else:
        view.topLeftCell = f"A{top_row}"
        for sel in view.selection:
            checkpoint()
            sel.activeCell = f"A{target_row}"
            sel.sqref = f"A{target_row}"


def apply_period_summary_and_merge(ws, col_map, max_r):
    """
    차량별 급유 구간의 구간거리·운행일수 계산, 굵은 바깥 테두리, 일지 부족 구간 색 표시.
    - 차량번호가 없는 빈 행은 구간에서 제외한다.
    - 차량번호는 문자열로 통일해 비교한다.
    반환: [(행번호, 차량번호, 날짜, 사유), ...]
    """
    incomplete = []
    if max_r < 2:
        return incomplete

    c_veh = col_map["차량번호"]
    c_fuel = col_map["급유량(L)"]
    c_today = col_map["금일누계(km)"]
    c_date = col_map["날짜"]
    c_pdist = col_map.get("구간거리(km)")        # 열을 쓰지 않으면 None
    c_pcount = col_map.get("운행일수")
    ncol = len(C.HEADERS)

    merge_ranges_to_remove = []
    for rng in ws.merged_cells.ranges:
        checkpoint()
        if (c_pdist and rng.min_col <= c_pdist <= rng.max_col) or (c_pcount and rng.min_col <= c_pcount <= rng.max_col):
            if rng.min_row > 1:
                merge_ranges_to_remove.append(rng)
    for rng in merge_ranges_to_remove:
        checkpoint()
        ws.merged_cells.remove(rng)

    reset_borders(ws, 2, max_r, 1, ncol, C.BASE_BORDER)
    clear_incomplete_marks(ws, 2, max_r, 1, ncol)
    clear_last_row_marks(ws, 2, max_r, 1, ncol)                     # 옛 '마지막 행' 색을 지우고 아래에서 새로 칠한다
    marked_incomplete = set()                                      # 이번에 일지 부족 색을 칠한 줄 (마지막 행 색보다 우선)

    r = 2
    while r <= max_r:
        checkpoint()
        veh = vehicle_key(ws.cell(r, c_veh).value)
        if veh is None:
            r += 1
            continue

        seg_start = r
        curr = r + 1
        while curr <= max_r:
            checkpoint()
            next_veh = vehicle_key(ws.cell(curr, c_veh).value)
            next_fuel_val = to_float(ws.cell(curr, c_fuel).value)
            if next_veh != veh or next_fuel_val > 0:
                break
            curr += 1

        seg_end = curr - 1

        start_ok = to_float(ws.cell(seg_start, c_fuel).value) > 0
        end_ok = (curr <= max_r
                  and vehicle_key(ws.cell(curr, c_veh).value) == veh
                  and to_float(ws.cell(curr, c_fuel).value) > 0)
        if not (start_ok and end_ok):
            if not start_ok and not end_ok:
                reason = "시작(급유일)·끝(다음 급유일) 모두 없음"
            elif not start_ok:
                reason = "시작(급유일) 없음"
            else:
                reason = "끝(다음 급유일) 없음"
            incomplete.append((seg_start, veh, ws.cell(seg_start, c_date).value, reason))
            if C.MARK_INCOMPLETE:
                mark_row_incomplete(ws, seg_start, 1, ncol)
                marked_incomplete.add(seg_start)

        valid_rows = []
        dist_sum = 0.0
        for row_i in range(seg_start, seg_end + 1):
            checkpoint()
            t_val = ws.cell(row_i, c_today).value
            if t_val is not None and str(t_val).strip() != "":
                try:
                    num = float(str(t_val).replace(",", ""))
                    dist_sum += num
                    valid_rows.append(row_i)
                except ValueError:
                    pass

        cnt = len(valid_rows)
        top_dist = int(dist_sum) if dist_sum.is_integer() else round(dist_sum, 1)

        for row_i in range(seg_start, seg_end + 1):
            checkpoint()
            if c_pdist:
                ws.cell(row_i, c_pdist).value = None
            if c_pcount:
                ws.cell(row_i, c_pcount).value = None

        if valid_rows:
            first_r = valid_rows[0]
            last_r = valid_rows[-1]

            if c_pdist:
                ws.cell(first_r, c_pdist).value = top_dist
            if c_pcount:
                ws.cell(first_r, c_pcount).value = cnt

            if C.USE_PERIOD_BORDER:                                 # 구간마다 굵은 바깥 선 (설정 [엑셀 결과 항목]에서 끌 수 있음)
                apply_thick_outer_border(ws, top_r=first_r, bot_r=last_r,
                                         left_c=1, right_c=ncol, thick_style=C.THICK_SIDE)

        r = curr

    if C.MARK_LAST_ROW:                                            # 결과 시트 맨 아래 데이터 줄: 일지 부족으로 표시된 줄이면 일지 부족 색이 우선
        last_data = find_last_data_row(ws, max_r, ncol)
        if last_data is not None and last_data not in marked_incomplete:
            mark_row_last(ws, last_data, 1, ncol)

    return incomplete


def append_to_excel(records, output_path, fresh=False):
    """records를 output_path에 기록한다.
    반환: (추가 건수, 건너뜀 건수, 마지막 추가 행, 건너뜀 목록, 갱신 목록, 노란색 행, 일지 부족 구간 목록)"""
    ncol = len(C.HEADERS)
    col = {h: i + 1 for i, h in enumerate(C.HEADERS)}

    out_dir = os.path.dirname(output_path)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    created = fresh or not os.path.exists(output_path)
    if created:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "운행기록"
    else:
        wb = openpyxl.load_workbook(output_path)
        ws = wb.active
        check_layout(ws, C.HEADERS)                         # 열 구성이 다른 파일에 이어쓰면 파일이 깨지므로 먼저 확인

    if ws.cell(1, 1).value is None or ws.max_column < ncol:
        for h, c in col.items():
            checkpoint()
            ws.cell(1, c, h)

    last_row = 1
    for r in range(ws.max_row, 1, -1):
        checkpoint()
        if any(ws.cell(r, c).value is not None for c in range(1, ncol + 1)):
            last_row = r
            break

    file_keys, legacy_keys = set(), set()
    empty_by_fk, empty_by_lk = {}, {}
    for r in range(2, last_row + 1):
        checkpoint()
        a = str(ws.cell(r, 1).value)
        b = str(ws.cell(r, 2).value)
        blank_today = is_blank(ws.cell(r, col["금일누계(km)"]).value)
        file_keys.add((a, b))
        if blank_today:
            empty_by_fk[(a, b)] = r
        if os.sep not in a and "/" not in a:
            d = to_date_obj(ws.cell(r, col["날짜"]).value)
            v = normalize_vehicle(ws.cell(r, col["차량번호"]).value)
            lk0 = (a, b, d, v if v else None)
            legacy_keys.add(lk0)
            if blank_today:
                empty_by_lk[lk0] = r

    last_seq = 0
    for r in range(last_row, 1, -1):
        checkpoint()
        v = ws.cell(r, col["연번"]).value
        if v is not None:
            try:
                last_seq = int(v)
                break
            except ValueError:
                pass

    added, skipped_list, updated_list = 0, [], []
    row_no = last_row
    for rec in records:
        checkpoint()
        fk = (rec["파일명"], rec["시트명"])
        veh = str(rec["차량번호"]).strip() if rec["차량번호"] else None
        lk = (os.path.basename(rec["파일명"]), rec["시트명"], rec["날짜"], veh)
        if fk in file_keys or lk in legacy_keys:
            target = empty_by_fk.get(fk) or empty_by_lk.get(lk)
            if target and not is_blank(rec["금일누계(km)"]):
                for h, c in col.items():
                    checkpoint()
                    if h in C.UPDATE_SKIP_HEADERS:
                        continue
                    ws.cell(target, c).value = rec[h]
                empty_by_fk.pop(fk, None)
                empty_by_lk.pop(lk, None)
                updated_list.append(f"{rec['파일명']}[{rec['시트명']}] → {target}행")
            else:
                skipped_list.append(f"{rec['파일명']}[{rec['시트명']}]")
            continue
        row_no += 1
        added += 1
        last_seq += 1
        rec["연번"] = last_seq

        file_keys.add(fk)
        for h, c in col.items():
            checkpoint()
            ws.cell(row_no, c).value = rec[h]

    final_row = max(row_no, last_row)

    if added > 0 or created or updated_list:
        comma_cols = {col[h] for h in C.COMMA_HEADERS if h in col}
        decimal_cols = {col[h] for h in C.DECIMAL_HEADERS if h in col}

        for r in range(1, final_row + 1):
            checkpoint()
            for c in range(1, ncol + 1):
                checkpoint()
                cell = ws.cell(r, c)
                cell.font = Font(size=C.FONT_SIZE, bold=(r == 1))
                if r == 1:
                    cell.value = format_header_text(cell.value)
                    cell.fill = C.HEADER_FILL
                    cell.alignment = C.HEADER_ALIGN
                    continue
                if isinstance(cell.value, (datetime, date)):
                    cell.number_format = "yyyy-mm-dd"
                if c in comma_cols:
                    cell.number_format = "#,##0"
                if c in decimal_cols:
                    cell.number_format = "#,##0.0"
                if c == col["연번"]:
                    cell.number_format = "0"
                    cell.alignment = C.CENTER
                if c == col["차량번호"]:
                    if isinstance(cell.value, str) and cell.value.strip().isdigit():
                        cell.value = int(cell.value.strip())
                    cell.number_format = "0"
                    cell.alignment = C.CENTER
                if col[C.CENTER_RANGE[0]] <= c <= col.get(C.CENTER_RANGE[1], col["용무"]):
                    cell.alignment = C.CENTER
                if c in (col.get("구간거리(km)"), col.get("운행일수")):
                    cell.alignment = C.CENTER

        ws.row_dimensions[1].height = C.HEADER_HEIGHT

        if added > 0 and not fresh:
            for c in range(1, ncol + 1):
                checkpoint()
                ws.cell(row_no, c).fill = C.YELLOW_FILL

        for c in range(1, ncol + 1):
            checkpoint()
            longest = 0
            for r in range(1, final_row + 1):
                checkpoint()
                text = str(ws.cell(r, c).value or "")
                longest = max(longest, max((len(x) for x in text.split("\n")), default=0))
            ws.column_dimensions[get_column_letter(c)].width = min(max(longest + 2, 8), 50)

    incomplete = apply_period_summary_and_merge(ws, col, final_row)

    for c in range(col[C.GROUP_RANGE[0]], col[C.GROUP_RANGE[1]] + 1):
        checkpoint()
        ws.column_dimensions[get_column_letter(c)].outline_level = 1
    ws.sheet_properties.outlinePr.summaryRight = False

    for h, width in C.FIXED_WIDTH_COLS.items():
        checkpoint()
        if h in col:
            ws.column_dimensions[get_column_letter(col[h])].width = width

    for h in C.HIDDEN_HEADERS:
        checkpoint()
        ws.column_dimensions[get_column_letter(col[h])].hidden = True

    first_scroll_col = get_column_letter(col[C.FREEZE_AFTER] + 1)
    ws.freeze_panes = f"{first_scroll_col}2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ncol)}{final_row}"

    yellow_row = None
    if not fresh:
        yellow_row = find_last_yellow_row(ws, final_row)
        focus_on_row(ws, yellow_row or final_row, first_scroll_col, C.SCROLL_CONTEXT_ROWS)
        wb.active = wb.worksheets.index(ws)

    save_atomic(wb, output_path)
    return (added, len(skipped_list), (row_no if added else None),
            skipped_list, updated_list, yellow_row, incomplete)


# ------------------------------------------------------------
# 진행 표시 / 목록 출력
# ------------------------------------------------------------
def print_progress(current, total, filename):
    if C.PROGRESS_HOOK is not None:
        C.PROGRESS_HOOK(current, total, filename)
        return
    percent = int(current / total * 100) if total else 100
    filled = int(30 * current / total) if total else 30
    bar = "█" * filled + "-" * (30 - filled)
    sys.stdout.write(f"\r[{bar}] {current}/{total} ({percent}%) 처리 중: {filename[:30]:<30}")
    sys.stdout.flush()
    if current == total:
        sys.stdout.write("\n")


def show_list(title, items, limit=50):
    if not items:
        return
    C.log(f"\n{title} ({len(items)}건)")
    for x in items[:limit]:
        checkpoint()
        C.log(f"  - {x}")
    if len(items) > limit:
        C.log(f"  ... 외 {len(items) - limit}건")


def format_incomplete(items):
    out = []
    for row, veh, d, reason in items:
        checkpoint()
        ds = d.strftime("%Y-%m-%d") if isinstance(d, (datetime, date)) else str(d)
        out.append(f"{row}행 / 차량 {veh} / {ds} → {reason}")
    return out


# ------------------------------------------------------------
# 이어쓰기: 기존 결과 파일의 열 구성이 지금 설정(열 사용 여부)과 같은지 확인
# ------------------------------------------------------------
class LayoutMismatch(Exception):
    """이어쓰려는 결과 파일의 머리글(열 구성)이 지금 설정과 다를 때"""


def _norm_header(v):
    return re.sub(r"\s+", "", str(v if v is not None else ""))


def check_layout(ws, headers):
    """기존 결과 파일(이어쓰기)의 1행 머리글이 headers 와 같은 순서·구성인지 본다. 다르면 LayoutMismatch.
    (빈 파일이면 통과. 같은 설정으로 만든 파일이거나 원래 프로그램이 만든 파일이면 통과한다)"""
    if ws.cell(1, 1).value is None:
        return
    have = [_norm_header(ws.cell(1, c).value) for c in range(1, max(ws.max_column, len(headers)) + 1)]
    while have and have[-1] == "":
        checkpoint()
        have.pop()
    want = [_norm_header(h) for h in headers]
    if have != want:
        raise LayoutMismatch("이어쓰기: 기존 결과 파일의 열 구성이 지금 설정(구간거리·운행일수·목적지(개수) 열 사용 여부)과 달라서 이어쓰지 않았습니다. "
                             "[출력 방식]을 '새로 쓰기'로 하거나, 기존 파일을 만들 때와 같은 설정으로 다시 실행하세요.")
