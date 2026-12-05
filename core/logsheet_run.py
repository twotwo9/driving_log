# -*- coding: utf-8 -*-
"""logsheet_run.py - 통합 출력 실행 흐름

[역할] 통합 출력 1회를 처음부터 끝까지 한다(main = 파일 고르기 -> 읽기 -> 합치기 -> 선택 -> 결과 엑셀 쓰기 -> 요약 출력). 화면/콘솔이 넘겨준 설정(apply_options)을 검증해 반영하고, 저장된 설정 사전을 그 설정으로 바꾸는 함수(snapshot_to_options), 실제로 저장될 결과 파일 경로 미리 계산(preview_output_path)도 여기에 있다.
[이 파일을 고치는 경우] 실행 순서, 처리 결과 요약 문구, 설정값 검증 규칙을 바꿀 때.
[불러다 쓰는 파일] ui_report.py(설정 창), logsheet_console.py(--cli)
[이 파일이 부르는 파일] logsheet_config, logsheet_util, logsheet_read, logsheet_out
[참고] 통합 출력(차량운행일지 전체 시트 -> 결과 엑셀)의 백엔드이다. 화면(tkinter)은 전혀 모른다. 설정값은 logsheet_config 한 곳(C.이름)에 둔다.
"""
import os
import re
from datetime import date
import logsheet_config as C
from report_control import checkpoint, stage, execute
from logsheet_out import (
    LayoutMismatch,
    append_to_excel,
    format_incomplete,
    print_progress,
    remove_invalid_rows,
    show_list,
)
from logsheet_read import (
    collect_target_files,
    extract_records,
    finalize_trip,
    inherit_missing,
    merge_same_day,
)
from logsheet_util import (
    apply_selection,
    build_date,
    date_in_range,
    dedup,
    describe_range,
    describe_selection,
    get_output_path,
    infer_path_info,
    is_fresh_mode,
    locked_message,
    output_lock_status,
    prefilter_files,
    resolve_selection,
    selection_active,
    vehicle_key,
)


# ------------------------------------------------------------
# 메인 처리
# ------------------------------------------------------------
def main():
    C.LOCKED_OUTPUT = False
    resolve_selection()
    fresh = is_fresh_mode()
    out_path = get_output_path()

    # 결과 파일이 열려 있으면 오래 걸리는 처리를 시작하기 전에 중단
    status = output_lock_status(out_path)
    if status == "locked":
        C.LOCKED_OUTPUT = True
        C.log("[오류] " + locked_message(out_path).replace("\n\n", "\n  "))
        return
    if status == "maybe":
        C.log(f"[주의] 엑셀의 임시 잠금 파일(~$)이 있습니다. 결과 파일이 열려 있다면 닫아 주세요:\n  {out_path}")

    if C.REMOVE_INVALID_ROWS and not fresh:
        try:
            checkpoint()
            C.log("[안내] 취소 안전성을 위해 기존 파일의 사전 행 삭제는 생략합니다. 새로 쓰기를 사용하세요.")
        except PermissionError:
            C.LOCKED_OUTPUT = True
            C.log(f"[오류] 결과 엑셀 파일이 열려 있습니다. 닫고 다시 실행하세요:\n  {C.OUTPUT_PATH}")
            return

    stage("일지 파일 목록을 확인하는 중...")
    files, skipped_files, xls_files, range_files = collect_target_files(C.TARGET_PATH)
    base = C.TARGET_PATH if os.path.isdir(C.TARGET_PATH) else os.path.dirname(C.TARGET_PATH)
    pre_skipped = {"date": [], "vehicle": []}
    if C.PREFILTER_BY_PATH or C.PREFILTER_VEHICLE_BY_PATH:      # 파일을 열기 전에, 이름·폴더만으로 확실히 범위 밖인 일지는 건너뛴다 (빠르게)
        files, pre_skipped = prefilter_files(files, base)
    pre_n = len(pre_skipped["date"]) + len(pre_skipped["vehicle"])
    date_conflicts = []
    total = len(files)
    if selection_active():
        C.log("[선택 출력] 선택한 차량/기간만 별도 파일에 새로 기록합니다 (누적 파일은 건드리지 않음)")
        C.log(f"  선택 내용: {describe_selection()}")
    elif fresh:
        C.log("[새로 쓰기] 이번에 불러온 값만 별도 파일에 새로 기록합니다 (누적 없음)")
    else:
        C.log("[이어쓰기] 결과 파일 뒤에 새 기록을 이어서 씁니다 (누적)")
    C.log(f"  읽기 범위: {describe_range()}")
    C.log(f"  일지 부족 구간 표시: " + (f"#{C.INCOMPLETE_RGB}" if C.MARK_INCOMPLETE else "표시 안 함"))
    C.log(f"  마지막 행 색 표시: " + (f"#{C.LAST_ROW_RGB}" if C.MARK_LAST_ROW else "표시 안 함"))
    C.log(f"  출력 파일: {out_path}")
    C.log(f"처리 대상 {total}개 파일\n")
    if pre_n:
        C.log(f"  (파일 이름·폴더로 범위 밖임이 확실해 열지 않은 파일 {pre_n}개: 날짜 {len(pre_skipped['date'])}개 / 선택하지 않은 차량 {len(pre_skipped['vehicle'])}개)\n")

    all_records, notes = [], []
    file_errors, sheet_errors, empty_sheets = [], [], []
    stats = {"out_of_range_sheets": 0, "unselected": 0}
    ok_files = 0
    print_progress(0, total, "읽기 준비")
    for idx, f in enumerate(files, start=1):
        checkpoint()
        print_progress(idx - 1, total, os.path.basename(f))
        rel = os.path.relpath(f, base)
        try:
            recs, s_err, empties = extract_records(f, rel, notes, stats)
            all_records.extend(recs)
            pdate, _pveh = infer_path_info(f, base)
            if pdate is not None:                                # 일지 A7 날짜와 파일명(폴더)의 날짜가 다르면 알려 준다 (기록에는 A7 날짜가 쓰임)
                for r_ in recs:
                    checkpoint()
                    if r_["날짜"] is not None:
                        if r_["날짜"] != pdate:
                            date_conflicts.append(f"{rel} → 파일명·폴더 {pdate} / 일지 A7 {r_['날짜']}")
                        break
            sheet_errors.extend(s_err)
            empty_sheets.extend(empties)
            ok_files += 1
        except Exception as e:
            file_errors.append((rel, str(e)))
        print_progress(idx, total, os.path.basename(f))

    stage("읽기 완료 · 기록을 정리하는 중...")
    if C.INHERIT_FROM_GROUP and all_records:
        inherit_missing(all_records, notes)

    if C.START_YEAR is not None:
        kept = []
        for r in all_records:
            checkpoint()
            if date_in_range(r["날짜"]):
                kept.append(r)
            else:
                stats["out_of_range_sheets"] += 1
        all_records = kept

    merged_away = 0
    merged_info = []
    if C.MERGE_SAME_DAY and all_records:
        all_records, merged_away = merge_same_day(all_records, notes)
        for r in all_records:
            checkpoint()
            if len(r.get("_sources", [])) > 1:
                ds = r["날짜"].strftime("%Y-%m-%d") if r["날짜"] else "?"
                merged_info.append(f"{ds} / 차량 {r['차량번호']} ← {len(r['_sources'])}장 합침: "
                                   + ", ".join(r["_sources"]))

    if selection_active() and all_records:
        all_records, stats["unselected"] = apply_selection(all_records)

    for r in all_records:
        checkpoint()
        finalize_trip(r)

    unmerged = [f"{r['파일명']}[{r['시트명']}] → "
                + ", ".join(k for k, v in (("날짜", r["날짜"]), ("차량번호", vehicle_key(r["차량번호"])))
                            if v is None)
                for r in all_records
                if r["날짜"] is None or vehicle_key(r["차량번호"]) is None]

    all_records.sort(key=lambda r: (str(r["차량번호"] or ""),
                                    r["날짜"] is None,
                                    r["날짜"] or date.min))

    check_cols = ["차량번호", "날짜", "금일누계(km)", "운행계(km)", "잔량(L)"]
    missing = []
    for r in all_records:
        checkpoint()
        miss = [k for k in check_cols if r[k] is None]
        if miss:
            missing.append(f"{r['파일명']}[{r['시트명']}] → {', '.join(miss)}")

    added = skipped = 0
    last_added_row = None
    skipped_list, updated_list, incomplete = [], [], []
    yellow_row = None
    if all_records:
        stage("결과 엑셀을 작성하는 중...")
        try:
            (added, skipped, last_added_row, skipped_list,
             updated_list, yellow_row, incomplete) = append_to_excel(all_records, out_path, fresh=fresh)
        except PermissionError:
            C.LOCKED_OUTPUT = True
            C.log(f"[오류] 결과 엑셀 파일이 열려 있습니다. 닫고 다시 실행하세요:\n  {out_path}")
            return
        except LayoutMismatch as e:
            C.log(f"[오류] {e}\n  {out_path}")
            return
    else:
        C.log("\n출력할 기록이 없습니다. (선택한 차량/기간에 해당하는 일지가 없거나 읽은 기록이 없습니다)")

    C.log("\n" + "=" * 60)
    C.log(f"[누락 검증 요약] ({'선택 출력' if selection_active() else ('새로 쓰기' if fresh else '이어쓰기')}"
          f" / 읽기 범위: {describe_range()})")
    if selection_active():
        C.log(f"- 선택: {describe_selection()} (선택 제외 {stats['unselected']}건)")
    C.log(f"- 파일: 읽음 {total} (정상 처리 {ok_files} / 오류 {len(file_errors)}"
          f" / 패턴 제외 {len(skipped_files)} / .xls 미지원 {len(xls_files)})")
    if pre_n:
        C.log(f"- 열지 않고 건너뜀: {pre_n}개 (날짜 {len(pre_skipped['date'])} / 차량 {len(pre_skipped['vehicle'])}) - 파일 이름·폴더 기준, 여유 {C.PREFILTER_MARGIN_DAYS}일")
    C.log(f"- 시트: 기록 {len(all_records)}행 (같은 날 합침 {merged_away}장"
          f" / 기간 이전 제외 {stats['out_of_range_sheets']}"
          f" / 빈 양식 제외 {len(empty_sheets)} / 시트 오류 {len(sheet_errors)})")
    if fresh:
        C.log(f"- 기록: 새 파일에 {added}건 기록 (누적 없음)")
    else:
        C.log(f"- 기록: 새로 추가 {added}건 / 금일누계 보완 갱신 {len(updated_list)}건"
              f" / 이미 있어 건너뜀 {skipped}건")
    if all_records:
        C.log(f"- 일지 부족 구간: {len(incomplete)}건"
              + (f" (색 #{C.INCOMPLETE_RGB}로 표시)" if C.MARK_INCOMPLETE else " (색 표시 안 함)"))
    C.log("=" * 60)

    show_list("[제외] 파일명 패턴 불일치", [os.path.relpath(x, base) for x in skipped_files])
    show_list("[미지원] .xls 파일 (xlsx로 변환 필요)", [os.path.relpath(x, base) for x in xls_files])
    show_list("[오류] 파일 처리 실패", [f"{n}: {e}" for n, e in file_errors])
    show_list("[오류] 시트 처리 실패", [f"{n}: {e}" for n, e in sheet_errors])
    show_list("[제외] 읽지 않은 시트(빈 양식/일지 양식 아님)", empty_sheets)
    show_list("[주의] 날짜/차량번호가 없어 합치지 못한 기록", unmerged)
    show_list("[주의] 파일 이름·폴더의 날짜와 일지 A7 날짜가 다른 일지 (기록에는 A7 날짜가 쓰입니다. 일지의 A7을 확인하세요)", date_conflicts)
    show_list("[주의] 값이 비어 있는 항목", missing)
    show_list("[주의] 일지가 부족한 주유 구간 (첫 줄 색 표시)", format_incomplete(incomplete))
    show_list("[합침] 같은 날짜로 합쳐진 기록", merged_info)
    show_list("[참고] 대체/기본값/불일치", notes)
    show_list("[갱신] 금일누계가 새로 채워져 덮어쓴 항목", updated_list)
    show_list("[건너뜀] 이미 결과 파일에 있는 항목", skipped_list, limit=10)

    if all_records:
        fuel_days = sum(1 for r in all_records if (r["급유량(L)"] or 0) > 0)
        C.log(f"\n이번 추출 {len(all_records)}건 (급유량 있는 날: {fuel_days}건)")
        if not fresh and last_added_row:
            C.log(f"→ 이번 회차 마지막 행: {last_added_row}행 (노란색 표시)")
        if not fresh and yellow_row:
            C.log(f"→ 엑셀을 열면 {yellow_row}행(마지막 노란색)이 보이도록 저장됨")
        cnt = sum(r["목적지(개수)"] for r in all_records)
        C.log(f"목적지 총 {cnt}개, 행당 평균 {cnt / len(all_records):.2f}개")
        C.log(f"\n결과 저장 완료: {out_path}")


def run_report(control=None):
    """통합 출력 1회 실행 (main 과 같음). 결과 파일이 열려 있어 저장 못 했는지는 C.LOCKED_OUTPUT 로 알 수 있다."""
    return execute(main, control)


def preview_output_path():
    """apply_options() 이후, 실행하면 실제로 저장될 결과 파일 경로를 (설정을 바꾸지 않고) 계산한다.
    차량/기간을 선택하면 파일 이름에 선택 내용이 붙기 때문에 필요하다."""
    saved_sel = dict(C.SELECTION)
    saved_start = (C.START_YEAR, C.START_MONTH, C.START_DAY)
    try:
        with C.muted():
            resolve_selection()
        return get_output_path()
    finally:
        C.SELECTION.update(saved_sel)
        C.START_YEAR, C.START_MONTH, C.START_DAY = saved_start


def parse_vehicle_list(text):
    """'5555, 4614 4474' -> ['5555', '4614', '4474'] (숫자 3자리 이상만, 중복 제거, 입력 순서 유지)"""
    return dedup([t for t in re.split(r"[,\s]+", text or "") if t.isdigit() and len(t) >= 3])


def apply_options(opts):
    """화면(또는 저장된 설정)에서 모은 값 opts 를 검증해 logsheet_config 에 반영한다. 문제가 있으면 오류 문구, 없으면 None.
    opts 키: target, output, vehicles(전체 차량 목록 = 운행거리 엑셀의 차량), selected(출력할 차량), from / to (연, 월, 일 글자 3개씩),
             start (연, 월, 일 글자 3개), datecell, mode('fresh'|'append'), sep, col_widths(사전), bools(사전),
             excel(사전: 굵은 선/구간거리/운행일수/목적지(개수) 사용 여부), color('RRGGBB' 또는 None = 일지 부족 구간 색 표시 안 함),
             last_row('RRGGBB' 또는 None = 마지막 행 색 표시 안 함. 키가 없으면 현재 설정 그대로)"""
    g = vars(C)
    target = str(opts.get("target") or "").strip().strip('"')
    out = str(opts.get("output") or "").strip().strip('"')
    if not target or not (os.path.isdir(target) or os.path.isfile(target)):
        return "일지 폴더(또는 파일) 경로가 올바르지 않습니다."
    if not out.lower().endswith(".xlsx"):
        return "결과 파일은 .xlsx 로 끝나야 합니다."
    cell = str(opts.get("datecell") or "").strip().upper()
    if not re.match(r"^[A-Z]{1,3}\d{1,4}$", cell):
        return "날짜 셀 형식이 올바르지 않습니다. (예: A7)"

    vehicles = list(opts.get("vehicles") or [])
    if not vehicles:
        return "차량 목록이 비어 있습니다. (운행거리 엑셀에서 차량을 읽지 못했습니다. [경로 입력]에서 운행거리 파일을 확인하세요)"
    chosen = set(opts.get("selected") or [])
    selected = [v for v in vehicles if v in chosen]
    if not selected:
        return "출력할 차량을 하나 이상 체크하세요."

    try:
        d_from = build_date(*list(opts.get("from") or ("", "", "")), end=False)
        d_to = build_date(*list(opts.get("to") or ("", "", "")), end=True)
    except ValueError as e:
        return f"출력할 날짜 구간이 올바르지 않습니다. {e}"
    if d_from and d_to and d_from > d_to:
        return "시작일이 종료일보다 늦습니다."

    # 읽기 시작 (연 / 월 / 일): 모두 빈칸이면 모든 날짜를 읽음
    st = (list(opts.get("start") or []) + ["", "", ""])[:3]
    sy, sm, sd = ("" if str(x).strip() == "전체" else str(x).strip() for x in st)
    if sy and not (sy.isdigit() and C.YEAR_MIN <= int(sy) <= C.YEAR_MAX):
        return f"읽기 시작 연도는 {C.YEAR_MIN}~{C.YEAR_MAX} 사이 숫자로 입력하세요."
    if sm and not sy:
        return "읽기 시작의 월을 지정하려면 연도도 함께 입력하세요."
    start_year = int(sy) if sy else None
    start_month = int(sm) if (sm.isdigit() and start_year is not None) else None
    start_day = None
    if sd:
        if not (sd.isdigit() and 1 <= int(sd) <= 31):
            return "읽기 시작의 일은 1~31 사이 숫자로 입력하세요."
        if start_year is None or start_month is None:
            return "읽기 시작의 일을 지정하려면 연도와 월도 함께 선택하세요."
        try:
            date(start_year, start_month, int(sd))
        except ValueError:
            return f"읽기 시작 {start_year}년 {start_month}월 {int(sd)}일은 존재하지 않는 날짜입니다."
        start_day = int(sd)

    color = opts.get("color")
    if color == C.YELLOW_RGB:
        return "노란색은 이어쓰기의 '이번 회차 표시'와 겹치므로 다른 색을 선택하세요."

    last_row = opts.get("last_row")
    if "last_row" in opts and last_row is not None:
        last_row = str(last_row).lstrip("#").upper()
        if last_row == C.YELLOW_RGB:
            return "노란색은 이어쓰기의 '이번 회차 표시'와 겹치므로 마지막 행 색으로 쓸 수 없습니다. 다른 색을 선택하세요."
        if not re.fullmatch(r"[0-9A-F]{6}", last_row):
            return "마지막 행 색 형식이 올바르지 않습니다. (RRGGBB)"

    C.set_vehicle_numbers(vehicles)
    g["TARGET_PATH"] = target
    g["OUTPUT_PATH"] = out
    g["OUTPUT_MODE"] = opts.get("mode") or "fresh"
    g["OUTPUT_VEHICLES"] = None if len(selected) == len(vehicles) else selected
    g["OUTPUT_DATE_FROM"] = d_from
    g["OUTPUT_DATE_TO"] = d_to
    g["INTERACTIVE_SELECT"] = False
    g["START_YEAR"] = start_year
    g["START_MONTH"] = start_month
    g["START_DAY"] = start_day
    g["DATE_CELL"] = cell
    g["JOIN_SEP"] = opts.get("sep") or "; "
    g["FIXED_WIDTH_COLS"] = dict(opts.get("col_widths") or C.FIXED_WIDTH_COLS)
    for name, val in (opts.get("bools") or {}).items():
        checkpoint()
        g[name] = bool(val)
    valid_excel = {n for n, _l in C.EXCEL_OPTIONS}
    for name, val in (opts.get("excel") or {}).items():       # 굵은 선 / 구간거리 / 운행일수 / 목적지(개수) 열 사용 여부
        checkpoint()
        if name in valid_excel:
            g[name] = bool(val)
    C.apply_layout()
    if color is None:
        g["MARK_INCOMPLETE"] = False
    else:
        g["MARK_INCOMPLETE"] = True
        C.set_incomplete_color(color)
    if "last_row" in opts:                                          # 마지막 행 색 (설정 > [엑셀 결과 항목]). None 이면 표시 안 함
        if last_row is None:
            g["MARK_LAST_ROW"] = False
        else:
            g["MARK_LAST_ROW"] = True
            C.set_last_row_color(last_row)
    return None


def color_from_label(label, custom_hex=None):
    """색 콤보박스 글자 -> 'RRGGBB' (예전 저장값 '표시 안 함'이면 None)"""
    if label == C.NO_MARK_LABEL:
        return None
    for lab, h in C.COLOR_PRESETS:
        checkpoint()
        if lab == label:
            return h
    m = re.search(r"#([0-9A-Fa-f]{6})", label or "")
    if m:
        return m.group(1).upper()
    if custom_hex and re.fullmatch(r"[0-9A-Fa-f]{6}", str(custom_hex)):
        return str(custom_hex).upper()
    return C.COLOR_PRESETS[0][1]


def snapshot_to_options(snap, vehicles=None):
    """저장된 설정 사전(앱 설정 파일의 _report 구역과 같은 모양)을 apply_options 에 넘길 opts 로 바꾼다. (콘솔 실행용)
    vehicles: 전체 차량 목록 (운행거리 엑셀의 차량. 메인 화면의 [처리 차량]과 같은 목록). 주지 않으면 예전 저장값(vehlist) 또는 예비 목록을 쓴다.
    없는 항목은 logsheet_config 의 현재 값(기본값)을 쓴다."""
    snap = snap if isinstance(snap, dict) else {}
    t_def, o_def = C.default_paths()
    if vehicles:
        vehicles = [str(v) for v in vehicles]
    elif isinstance(snap.get("vehlist"), str) and parse_vehicle_list(snap["vehlist"]):
        vehicles = parse_vehicle_list(snap["vehlist"])
    else:
        vehicles = list(C.VEHICLE_NUMBERS)
    sel = snap.get("selected")
    selected = [str(v) for v in sel] if isinstance(sel, list) else list(vehicles)
    inv_mode = {lab: k for k, lab in C.MODE_LABELS.items()}
    inv_sep = {lab: k for k, lab in C.SEP_LABELS.items()}

    def three(key):
        v = snap.get(key)
        if isinstance(v, list):
            return ([str(x) for x in v] + ["", "", ""])[:3]
        return ["", "", ""]

    def s(key, default):
        v = snap.get(key)
        return v if isinstance(v, str) else default

    widths = dict(C.FIXED_WIDTH_COLS)
    cw = snap.get("col_widths")
    if isinstance(cw, dict):
        for h in C.DEFAULT_FIXED_WIDTH_COLS:
            checkpoint()
            try:
                w = int(cw[h])
            except (KeyError, TypeError, ValueError):
                continue
            if C.COL_WIDTH_MIN <= w <= C.COL_WIDTH_MAX:
                widths[h] = w
    bools = {name: bool(getattr(C, name)) for name, _lab in C.BOOL_OPTIONS}
    sb = snap.get("bools")
    if isinstance(sb, dict):
        for k in bools:
            checkpoint()
            if k in sb:
                bools[k] = bool(sb[k])
    excel = {name: bool(getattr(C, name)) for name, _lab in C.EXCEL_OPTIONS}
    se = snap.get("excel_opts")
    if isinstance(se, dict):
        for k in excel:
            checkpoint()
            if k in se:
                excel[k] = bool(se[k])
    if isinstance(snap.get("color"), str):
        color = color_from_label(snap["color"], snap.get("custom_hex"))
    else:
        color = C.INCOMPLETE_RGB if C.MARK_INCOMPLETE else None
    if snap.get("mark_incomplete") is False:                  # [일지 부족 구간 색 표시 사용] 체크를 끈 상태로 저장된 경우
        color = None
    lr_on = snap["mark_last_row"] if isinstance(snap.get("mark_last_row"), bool) else C.MARK_LAST_ROW
    lr_hex = snap["last_row_hex"] if (isinstance(snap.get("last_row_hex"), str) and re.fullmatch(r"[0-9A-Fa-f]{6}", snap["last_row_hex"])) else C.LAST_ROW_RGB
    last_row = lr_hex.upper() if lr_on else None
    return {
        "target": s("target", "") or t_def, "output": s("output", "") or o_def,
        "vehicles": vehicles, "selected": selected,
        "from": three("from"), "to": three("to"),
        "start": [s("start_year", str(C.START_YEAR or "")), s("start_month", str(C.START_MONTH or "")), s("start_day", str(C.START_DAY or ""))],
        "datecell": s("datecell", C.DATE_CELL), "mode": inv_mode.get(s("mode", ""), C.OUTPUT_MODE),
        "sep": inv_sep.get(s("sep", ""), C.JOIN_SEP), "col_widths": widths, "bools": bools, "excel": excel, "color": color, "last_row": last_row,
    }
