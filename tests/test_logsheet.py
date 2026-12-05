# -*- coding: utf-8 -*-
"""test_logsheet.py - 통합 출력(logsheet_*.py, ui_report*.py, --cli) 시험

[무엇을 확인하나]
 1) 기준 값 비교 : 가짜 일지(이 파일이 만든다)를 읽어 만든 결과 엑셀과 로그가, 합치기 전 원래 프로그램(차량운행일지 통합 출력 v6.8)이 만든 것과
    칸마다 똑같은가.  (tests/golden/logsheet_golden.json = 원래 프로그램으로 한 번 기록해 둔 값. 이 비교는 '미리 거르기'를 끄고 한다)
    시나리오: 새로 쓰기 / 읽기 시작 11월 / 이어쓰기 2번 / 차량+기간 선택 / 색 표시 없음+구분자 쉼표 / 콘솔(--cli) 질문 실행
 2) 콘솔(--cli), 3) 설정 검사(apply_options, snapshot_to_options, 앱 설정 파일 '_report' 구역)
 4) 창 코드 : 가짜 tkinter 로 통합 출력 창을 만들어 collect / 저장 / 불러오기 / 실행(작업 스레드 함수), 차량 체크 칸(목록 자동)
 5) 연결 : ui_main 의 [통합 출력] 단추, main.py 의 --cli
 6) 파일 이름·폴더로 미리 거르기 : 루트 '2026년' / 차량 폴더 / 'N월N일' 또는 '날짜(차량)' 파일에서 날짜·차량을 알아내고,
    거르기를 켠 결과가 끈 결과와 똑같으면서 열어 본 파일 수는 줄어드는지, 일지 A7 과 이름 날짜가 다르면 알려 주는지
(굵은 선 / 열 사용 / 색 표시 사용 / 연도 목록 옵션은 tests/test_logsheet_options.py 에서 확인한다)
실행:  python tests\test_logsheet.py      (실제 화면·엑셀 프로그램은 쓰지 않는다)
"""
import builtins
import contextlib
import datetime as dt
import glob
import importlib
import importlib.util
import io
import json
import os
import re
import shutil
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
for _d in ("ui", "data", "config", "core"):
    sys.path.insert(0, os.path.join(ROOT, _d))
sys.path.insert(0, HERE)
GOLDEN = os.path.join(HERE, "golden", "logsheet_golden.json")

import openpyxl

results = []
PREFILTER_NAMES = ("PREFILTER_BY_PATH", "PREFILTER_VEHICLE_BY_PATH")


def check(name, cond, extra=""):
    results.append(bool(cond))
    print(("  [OK]  " if cond else "  [실패] ") + name + ("" if cond else f"  {extra}"))


# ------------------------------------------------------------
# 가짜 일지 만들기 (차량 3대, 이어지는 장, .xlsx-1 복사본, 날짜 칸 비고 파일명 날짜, 제외될 파일들)
# ------------------------------------------------------------
def _form(ws, vehicle, date_val, odo, prev, fuel, cons, remain, prevrem, purposes, dests, a7=True, labels=True):
    if a7 and date_val is not None:
        ws["A7"] = date_val
    if labels:
        ws["B4"] = "차량번호"
        ws["D4"] = vehicle
        rows = [("금일누계", odo), ("전일누계", prev), ("운행계", None if odo is None or prev is None else odo - prev),
                ("전일잔량", prevrem), ("급유량", fuel), ("소비량", cons), ("잔량", remain)]
        for r, (lab, val) in enumerate(rows, start=9):
            ws.cell(r, 2, lab)
            ws.cell(r, 4, val)
    ws["B20"] = "용무"
    ws["C20"] = "경유지및목적지"
    for i, (p, d) in enumerate(zip(purposes, dests)):
        ws.cell(21 + i, 2, p)
        ws.cell(21 + i, 3, d)
    ws["B34"] = "비고"


SPEC = [
    ("4474", "11월01일.xlsx", dt.datetime(2026, 11, 1), 50000, 49920, 0, 30, 70, 100, ["점검"], ["동구 현장"]),
    ("4474", "11월05일.xlsx", dt.datetime(2026, 11, 5), 50150, 50050, 40, 12.5, 97.5, 70, ["순찰", "민원"], ["서구 A현장", "북구 B현장"]),
    ("4474", "11월05일.xlsx-1", dt.datetime(2026, 11, 5), None, None, 0, None, None, None, ["추가"], ["남구 C"]),
    ("4474", "11월09일.xlsx", dt.datetime(2026, 11, 9), 50300, 50150, 0, 15, 82.5, 97.5, ["순찰"], ["중구 D현장"]),
    ("5555", "2026-11-03(5555).xlsx", None, 60100, 60000, 60, 20, 110, 70, ["작업"], ["E현장; F현장"]),
    ("5555", "11월07일.xlsx", dt.datetime(2026, 11, 7), 60260, 60100, 0, 18, 92, 110, ["작업", "회의"], ["G현장", "본청"]),
    ("1799", "11월02일.xlsx", dt.datetime(2026, 11, 2), 9000, 8900, 100, 25, 175, 100, ["준설"], ["강변 H"]),
    ("1799", "10월30일.xlsx", dt.datetime(2026, 10, 30), 8900, 8800, 0, 20, 100, 120, ["준설"], ["강변 I"]),
]


def build_samples(root):
    os.makedirs(root, exist_ok=True)
    for veh, name, d, odo, prev, fuel, cons, rem, prevrem, pur, des in SPEC:
        folder = os.path.join(root, veh, "2026년")
        os.makedirs(folder, exist_ok=True)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "1쪽"
        _form(ws, veh, d, odo, prev, fuel, cons, rem, prevrem, pur, des, labels=not name.endswith("-1"))
        if name.startswith("11월07"):
            ws2 = wb.create_sheet("2쪽")
            _form(ws2, veh, d, None, None, None, None, None, None, ["이어서"], ["H 추가"], labels=False, a7=False)
        wb.save(os.path.join(folder, name))
    for junk in ("메모.xlsx", "~$11월01일.xlsx", "옛날.xls"):                    # 이름 규칙에 안 맞음 / 엑셀 임시 파일 / .xls
        with open(os.path.join(root, "4474", "2026년", junk), "wb") as f:
            f.write(b"x")
    wb = openpyxl.Workbook()
    wb.active["A1"] = "양식 아님"
    wb.save(os.path.join(root, "4474", "2026년", "11월12일.xlsx"))


def _side(s):
    return s.style if s is not None else None


def dump_xlsx(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        cells = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None or (c.fill and c.fill.fill_type):
                    v = c.value.isoformat() if hasattr(c.value, "isoformat") else c.value
                    cells[c.coordinate] = [v, c.number_format, c.fill.fgColor.rgb if c.fill.fill_type else None, c.font.b, c.font.sz,
                                           c.alignment.horizontal, c.alignment.wrap_text, _side(c.border.left), _side(c.border.right),
                                           _side(c.border.top), _side(c.border.bottom)]
        out[ws.title] = {"cells": cells, "merged": sorted(str(r) for r in ws.merged_cells.ranges),
                         "widths": {k: [v.width, v.hidden] for k, v in sorted(ws.column_dimensions.items())},
                         "heights": {k: v.height for k, v in sorted(ws.row_dimensions.items()) if v.height},
                         "freeze": ws.freeze_panes, "dim": ws.dimensions}
    return json.loads(json.dumps(out))


VEH = ["5555", "4614", "4474", "4485", "1799"]
CARS = sorted(VEH)                                # 콘솔/창이 운행거리 엑셀에서 읽는 전체 차량 목록(정렬됨, main.py 와 같은 방식)
D = dt.date
SCENARIOS = {
    "S1_fresh_default": {},
    "S2_fresh_nov": {"start": (2026, 11, None)},
    "S3_append_twice": {"mode": "append", "runs": 2, "start": (2026, 10, None)},
    "S4_select": {"sel": ["4474"], "from": D(2026, 11, 1), "to": D(2026, 11, 9), "start": (2026, 10, None)},
    "S5_nocolor_sep": {"color": None, "sep": ", ", "start": (None, None, None)},
}
CLI_ANSWERS = ["4474", "2026-11-01", "2026-11-09"]


def norm_log(text, tmp):
    text = "\n".join(l for l in text.split("\n") if not l.startswith("\r["))      # 진행 막대는 제외
    return text.replace(tmp + os.sep, "<TMP>/").replace(tmp, "<TMP>").replace("\\", "/")


def _fake_input(seq):
    it = iter(seq)

    def _in(prompt=""):
        print(prompt, end="")
        return next(it)
    return _in


# ------------------------------------------------------------
# 기준 값 기록 (원래 프로그램으로 한 번 실행: 개발할 때만 쓴다)
# ------------------------------------------------------------
def record_golden(orig_path, out_json):
    gold = {}
    for name, scn in SCENARIOS.items():
        tmp = tempfile.mkdtemp()
        try:
            root = os.path.join(tmp, "일지")
            build_samples(root)
            spec = importlib.util.spec_from_file_location("orig_logsheet_prog", orig_path)
            m = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(m)
            logs = []
            for _ in range(scn.get("runs", 1)):
                m.set_vehicle_numbers(scn.get("vehicles", VEH))
                st = scn.get("start", (2026, 7, None))
                vars(m).update(TARGET_PATH=root, OUTPUT_PATH=os.path.join(tmp, f"out_X_{name}.xlsx"), OUTPUT_MODE=scn.get("mode", "fresh"),
                               INTERACTIVE_SELECT=False, START_YEAR=st[0], START_MONTH=st[1], START_DAY=st[2], OUTPUT_VEHICLES=scn.get("sel"),
                               OUTPUT_DATE_FROM=scn.get("from"), OUTPUT_DATE_TO=scn.get("to"), JOIN_SEP=scn.get("sep", "; "))
                color = scn.get("color", "FFA500")
                if color is None:
                    m.MARK_INCOMPLETE = False
                else:
                    m.MARK_INCOMPLETE = True
                    m.set_incomplete_color(color)
                buf = io.StringIO()
                with contextlib.redirect_stdout(buf):
                    m.main()
                logs.append(norm_log(buf.getvalue(), tmp))
            files = sorted(glob.glob(os.path.join(tmp, "out_X_*.xlsx")))
            gold[name] = {"files": {os.path.basename(f): dump_xlsx(f) for f in files}, "logs": logs}
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    tmp = tempfile.mkdtemp()                                           # 콘솔(--cli) 시나리오: 원래 프로그램의 질문 실행
    try:
        root = os.path.join(tmp, "일지")
        build_samples(root)
        spec = importlib.util.spec_from_file_location("orig_logsheet_prog2", orig_path)
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        m.set_vehicle_numbers(CARS)
        vars(m).update(TARGET_PATH=root, OUTPUT_PATH=os.path.join(tmp, "cli", "out_X_CLI.xlsx"), OUTPUT_MODE="fresh", INTERACTIVE_SELECT=True,
                       START_YEAR=2026, START_MONTH=7, START_DAY=None, OUTPUT_VEHICLES=None, OUTPUT_DATE_FROM=None, OUTPUT_DATE_TO=None)
        old = builtins.input
        builtins.input = _fake_input(CLI_ANSWERS)
        buf = io.StringIO()
        try:
            with contextlib.redirect_stdout(buf):
                m.main()
        finally:
            builtins.input = old
        files = sorted(glob.glob(os.path.join(tmp, "cli", "out_X_*.xlsx")))
        gold["CLI"] = {"files": {os.path.basename(f): dump_xlsx(f) for f in files}, "logs": [norm_log(buf.getvalue(), os.path.join(tmp, "cli"))]}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    os.makedirs(os.path.dirname(out_json), exist_ok=True)
    with open(out_json, "w", encoding="utf-8", newline="\n") as f:
        json.dump(gold, f, ensure_ascii=False, indent=0, sort_keys=True)
    return gold


# ------------------------------------------------------------
# 새 코드 실행
# ------------------------------------------------------------
def fresh_modules():
    import logsheet_config as C
    importlib.reload(C)                                  # 이전 시나리오가 바꾼 설정값을 처음 값으로
    import logsheet_run as RUN
    return C, RUN


def _three(d):
    return ["", "", ""] if d is None else [str(d.year), str(d.month), str(d.day)]


def run_new(scn, tmp, root, name, prefilter=False):
    C, RUN = fresh_modules()
    logs = []
    st = scn.get("start", (2026, 7, None))
    vehicles = scn.get("vehicles", VEH)
    for _ in range(scn.get("runs", 1)):
        opts = {"target": root, "output": os.path.join(tmp, f"out_X_{name}.xlsx"), "vehicles": vehicles, "selected": scn.get("sel") or vehicles,
                "from": _three(scn.get("from")), "to": _three(scn.get("to")), "start": [str(x or "") for x in st], "datecell": "A7",
                "mode": scn.get("mode", "fresh"), "sep": scn.get("sep", "; "), "col_widths": dict(C.DEFAULT_FIXED_WIDTH_COLS),
                "bools": {n: (prefilter or n not in PREFILTER_NAMES) for n, _l in C.BOOL_OPTIONS}, "color": scn.get("color", "FFA500")}
        err = RUN.apply_options(opts)
        assert err is None, err
        buf = []
        C.set_log_sink(buf.append)
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                RUN.main()
        finally:
            C.set_log_sink(None)
        logs.append(norm_log("".join(buf), tmp))
    return logs


def main():
    with open(GOLDEN, encoding="utf-8") as f:
        gold = json.load(f)
    print("[1] 기준 값 비교 (원래 프로그램이 만든 결과 엑셀·로그와 같은가)")
    for name, scn in SCENARIOS.items():
        tmp = tempfile.mkdtemp()
        try:
            root = os.path.join(tmp, "일지")
            build_samples(root)
            logs = run_new(scn, tmp, root, name)
            files = {os.path.basename(f): dump_xlsx(f) for f in sorted(glob.glob(os.path.join(tmp, "out_X_*.xlsx")))}
            check(f"{name}: 결과 파일 이름·칸·서식 동일", files == gold[name]["files"], f"파일 {list(files)} / 기준 {list(gold[name]['files'])}")
            check(f"{name}: 로그 동일", logs == gold[name]["logs"])
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    print("[2] 콘솔(--cli) 질문 실행 (전체 차량 목록은 운행거리 엑셀에서 자동으로)")
    tmp = tempfile.mkdtemp()
    try:
        root = os.path.join(tmp, "일지")
        build_samples(root)
        import settings, storage
        settings.REPORT_PREFILTER_BY_PATH = False          # 원래 프로그램과 같은 로그를 비교하려고 미리 거르기는 끈다
        settings.REPORT_PREFILTER_VEHICLE = False
        C, RUN = fresh_modules()
        import logsheet_console as CON
        settings.TARGET_BASE_DIR = root
        settings.FILES["log_file"] = os.path.join(tmp, "cli", "log.json")
        settings.FILES["mileage_file"] = os.path.join(tmp, "운행거리.xlsx")
        settings.PATH_CONFIG_FILE = os.path.join(tmp, "cfg.json")
        storage._side_file_path = lambda name, logfile=None: os.path.join(tmp, "cfg.json")
        settings.REPORT_OUTPUT_PATH = os.path.join(tmp, "cli", "out_X_CLI.xlsx")
        asked = []
        CON.parse_mileage_data = lambda path: (asked.append(path), {c: {} for c in reversed(VEH)})[1]    # 운행거리 엑셀의 차량 (일부러 거꾸로 줌)
        old = builtins.input
        builtins.input = _fake_input(CLI_ANSWERS)
        buf = io.StringIO()
        try:
            with contextlib.redirect_stdout(buf):
                rc = CON.cli_main()
        finally:
            builtins.input = old
            settings.REPORT_OUTPUT_PATH = ""
            settings.REPORT_PREFILTER_BY_PATH = True
            settings.REPORT_PREFILTER_VEHICLE = True
        files = {os.path.basename(f): dump_xlsx(f) for f in sorted(glob.glob(os.path.join(tmp, "cli", "out_X_*.xlsx")))}
        check("CLI: 종료 코드 0", rc == 0, rc)
        check("CLI: 차량 목록을 운행거리 파일에서 읽음", asked == [settings.FILES["mileage_file"]])
        check("CLI: 결과 엑셀 동일", files == gold["CLI"]["files"])
        check("CLI: 질문과 로그 동일 (차량 목록은 정렬되어 표시)", [norm_log(buf.getvalue(), os.path.join(tmp, "cli"))] == gold["CLI"]["logs"])
        CON.parse_mileage_data = lambda path: (_ for _ in ()).throw(FileNotFoundError("없음"))
        C.reset_paths_to_default()
        with contextlib.redirect_stdout(io.StringIO()):
            fallback = CON._car_list()
        check("CLI: 운행거리 파일을 못 읽으면 설정의 예비 목록", fallback == sorted(settings.REPORT_VEHICLE_NUMBERS))
        C.set_log_sink(None)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print("[3] 설정 검사 (apply_options / snapshot_to_options / 설정 파일 구역)")
    tmp = tempfile.mkdtemp()
    try:
        root = os.path.join(tmp, "일지")
        build_samples(root)
        C, RUN = fresh_modules()
        base = {"target": root, "output": os.path.join(tmp, "o.xlsx"), "vehicles": ["5555", "4474"], "selected": ["4474"], "from": ["", "", ""],
                "to": ["", "", ""], "start": ["2026", "11", ""], "datecell": "A7", "mode": "fresh", "sep": "; ", "col_widths": {}, "bools": {}, "color": "FFA500"}

        def bad(**kw):
            o = dict(base)
            o.update(kw)
            return RUN.apply_options(o)
        check("올바른 설정은 오류 없음", RUN.apply_options(dict(base)) is None)
        check("선택한 차량이 OUTPUT_VEHICLES 에 반영", C.OUTPUT_VEHICLES == ["4474"] and C.VEHICLE_NUMBERS == ["5555", "4474"])
        check("없는 일지 폴더는 오류", "일지 폴더" in (bad(target=os.path.join(tmp, "없음")) or ""))
        check("결과 파일 확장자 오류", ".xlsx" in (bad(output=os.path.join(tmp, "o.txt")) or ""))
        check("날짜 칸 형식 오류", "날짜 셀" in (bad(datecell="7A") or ""))
        check("차량 선택 없음 오류", "체크" in (bad(selected=[]) or ""))
        check("차량 목록 비어 있음 오류", "비어" in (bad(vehicles=[]) or ""))
        check("시작일이 종료일보다 늦으면 오류", "늦" in (bad(**{"from": ["2026", "12", "1"], "to": ["2026", "11", "1"]}) or ""))
        check("없는 날짜(2월 30일) 오류", "존재하지" in (bad(start=["2026", "2", "30"]) or ""))
        check("월만 있고 연도 없음 오류", "연도" in (bad(start=["", "5", ""]) or ""))
        check("노란색은 오류", "노란색" in (bad(color="FFFF00") or ""))
        check("색 None 이면 표시 안 함", bad(color=None) is None and C.MARK_INCOMPLETE is False)
        RUN.apply_options(dict(base))
        snap = {"vehlist": "5555, 4474 1799", "selected": ["4474"], "start_year": "2026", "start_month": "10",
                "mode": C.MODE_LABELS["append"], "sep": C.SEP_LABELS[", "], "color": C.NO_MARK_LABEL, "from": ["2026", "11", "1"]}
        opts = RUN.snapshot_to_options(snap, vehicles=["1799", "4474", "5555"])
        check("저장값 변환: 전체 차량 목록은 넘겨받은 목록(운행거리 엑셀)", opts["vehicles"] == ["1799", "4474", "5555"] and opts["selected"] == ["4474"])
        check("저장값 변환: 방식·구분자·색 없음", opts["mode"] == "append" and opts["sep"] == ", " and opts["color"] is None)
        check("저장값 변환: 기간", opts["from"] == ["2026", "11", "1"] and opts["to"] == ["", "", ""] and opts["start"][:2] == ["2026", "10"])
        check("저장값 변환: 속도 옵션 기본값은 켜짐", opts["bools"]["PREFILTER_BY_PATH"] is True and opts["bools"]["PREFILTER_VEHICLE_BY_PATH"] is True)
        check("저장값 변환: 목록을 안 주면 예전 저장값(vehlist)", RUN.snapshot_to_options(snap)["vehicles"] == ["5555", "4474", "1799"])
        check("저장값 변환: 아무것도 없으면 예비 목록", RUN.snapshot_to_options({})["vehicles"] == list(C.VEHICLE_NUMBERS))
        import specs
        ok, badkeys = specs._report_clean({"target": "x", "mode": 3, "unknown": 1, "bools": {"A": True}, "from": ["1", "2"], "col_widths": {"a": 5}, "vehlist": "5555"})
        check("_report_clean: 올바른 항목만 남김(예전 vehlist 는 경고 없이 받음)", sorted(ok) == ["bools", "col_widths", "target", "vehlist"] and sorted(k for k, _w in badkeys) == ["from", "mode", "unknown"], (ok, badkeys))
        import settings, storage
        cfg_file = os.path.join(tmp, "cfg.json")
        settings.PATH_CONFIG_FILE = cfg_file
        storage._side_file_path = lambda name, logfile=None: cfg_file
        with open(cfg_file, "w", encoding="utf-8") as f:
            json.dump({"_ui": {"X": "1"}, "settings": {"A": "1"}}, f)
        storage._save_report({"target": "T", "bools": {"KEEP_DUPLICATES": False}})
        with open(cfg_file, encoding="utf-8") as f:
            saved = json.load(f)
        check("_report 저장: 다른 구역 보존", saved.get("_ui") == {"X": "1"} and saved.get("settings") == {"A": "1"} and saved["_report"]["target"] == "T")
        check("_report 불러오기", storage._load_report() == {"target": "T", "bools": {"KEEP_DUPLICATES": False}})
        old_app_dir = settings._app_dir
        settings._app_dir = lambda: tmp
        try:                                                   # 예전 단독 프로그램 설정 파일(차량운행일지_설정.json) 이어받기
            with open(cfg_file, "w", encoding="utf-8") as f:
                json.dump({"_ui": {"X": "1"}}, f)
            with open(os.path.join(tmp, "차량운행일지_설정.json"), "w", encoding="utf-8") as f:
                json.dump({"target": "OLD", "mode": "새로 쓰기 (매번 새 파일)", "selected": ["4474"], "col_widths": {"목적지": 80}}, f, ensure_ascii=False)
            check("_report 가 없으면 예전 설정 파일 값을 시작값으로", storage._load_report().get("target") == "OLD" and storage._load_report()["col_widths"] == {"목적지": 80})
            with open(cfg_file, "w", encoding="utf-8") as f:
                json.dump({"_report": {"target": "NEW"}}, f)
            check("_report 가 있으면 예전 설정 파일은 무시", storage._load_report() == {"target": "NEW"})
        finally:
            settings._app_dir = old_app_dir
        with open(cfg_file, "w", encoding="utf-8") as f:
            json.dump({"_report": {"mode": 5, "target": "OK"}}, f)
        with contextlib.redirect_stdout(io.StringIO()) as warn:
            loaded = storage._load_report()
        check("_report 불러오기: 틀린 항목은 버리고 경고", loaded == {"target": "OK"} and "mode" in warn.getvalue())
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print("[4] 창 코드 (가짜 tkinter)")
    tmp = tempfile.mkdtemp()
    try:
        root = os.path.join(tmp, "일지")
        build_samples(root)
        import _fake_tk_report as FT
        tk, mb = FT.install()
        for m in ("ui_report", "ui_report_settings", "winutil", "widgets"):
            sys.modules.pop(m, None)
        import settings, storage
        C, RUN = fresh_modules()
        import ui_report as UR
        cfg_file = os.path.join(tmp, "cfg.json")
        settings.TARGET_BASE_DIR = root
        settings.FILES["log_file"] = os.path.join(tmp, "log.json")
        settings.PATH_CONFIG_FILE = cfg_file
        storage._side_file_path = lambda name, logfile=None: cfg_file
        parent = FT.FakeWidget()
        cars = ["5555", "1799", "4474"]
        dlg = UR.ReportDialog(parent, cars)
        check("창 만들기: 일지 폴더 기본값 = 앱의 일지 폴더", dlg.v_target.get() == root)
        check("창 만들기: 결과 파일 기본값은 로그 폴더 아래 통합출력", dlg.v_output.get().endswith(os.path.join("통합출력", "차량운행일지.xlsx")))
        check("차량 목록은 입력칸 없이 운행거리 엑셀의 차량을 자동으로(정렬)", list(dlg.veh_vars) == ["1799", "4474", "5555"] and not hasattr(dlg, "v_vehlist") and not hasattr(dlg, "on_apply_vehlist"))
        check("출력 차량은 원래 방식: 처음에는 모두 체크 + [전체 차량] 체크", all(v.get() for v in dlg.veh_vars.values()) and dlg.v_all.get() is True)
        check("속도 옵션 2개가 옵션 목록에 있고 처음에는 켜짐", all(dlg.bool_vars[n].get() is True for n in PREFILTER_NAMES))
        dlg.v_start_year.set("2026")
        dlg.v_start_month.set("11")
        dlg.v_start_day.set("")
        dlg.v_output.set(os.path.join(tmp, "결과", "통합.xlsx"))
        check("collect: 올바른 입력은 오류 없음", dlg.collect() is None)
        check("전체 차량이면 OUTPUT_VEHICLES 는 None, 차량 목록은 운행거리 엑셀의 목록", C.OUTPUT_VEHICLES is None and C.VEHICLE_NUMBERS == ["1799", "4474", "5555"])
        dlg.veh_vars["5555"].set(False)
        dlg.on_toggle_one()
        check("한 대를 풀면 [전체 차량]도 풀리고 나머지만 출력", dlg.v_all.get() is False and dlg.collect() is None and C.OUTPUT_VEHICLES == ["1799", "4474"])
        dlg.v_all.set(False)
        dlg.on_toggle_all()
        check("[전체 차량]을 풀면 모두 풀리고, 하나도 없으면 오류 문구", not any(v.get() for v in dlg.veh_vars.values()) and "체크" in (dlg.collect() or ""))
        dlg.v_all.set(True)
        dlg.on_toggle_all()
        check("[전체 차량]을 켜면 모두 체크", all(v.get() for v in dlg.veh_vars.values()))
        for car, var in dlg.veh_vars.items():
            var.set(car == "4474")
        dlg.on_toggle_one()
        check("4474 만 체크하면 반영", dlg.collect() is None and C.OUTPUT_VEHICLES == ["4474"])
        check("preview_output_path: 선택한 차량 이름이 파일명에 붙음", "선택(4474)" in dlg.preview_output_path())
        dlg._worker()
        items = []
        while True:
            try:
                items.append(dlg.q.get_nowait())
            except Exception:
                break
        check("실행(_worker): 로그·진행률·완료 메시지", {i[0] for i in items} >= {"log", "progress", "done"} and items[-1][0] == "done" and items[-1][1] is None)
        check("실행(_worker): 결과 파일 생성", bool(items[-1][2]) and os.path.exists(items[-1][2]), items[-1])
        check("실행 뒤 로그 연결 해제", C._SINK is None and C.PROGRESS_HOOK is None)
        dlg.on_save(silent=True)
        with open(cfg_file, encoding="utf-8") as f:
            saved = json.load(f)
        check("저장: 앱 설정 파일 _report 구역 (차량 목록은 저장하지 않고 체크한 차량만)", sorted(saved) == ["_report"] and saved["_report"]["selected"] == ["4474"] and "vehlist" not in saved["_report"])
        dlg2 = UR.ReportDialog(parent, cars)
        check("다시 열면 저장한 값 복원(체크한 차량 포함)", dlg2.v_start_month.get() == "11" and dlg2.v_output.get() == dlg.v_output.get()
              and [c for c, v in dlg2.veh_vars.items() if v.get()] == ["4474"])
        dlg3 = UR.ReportDialog(parent, ["5555", "1799"])
        check("저장된 차량이 목록에 없으면 아무것도 체크하지 않음(오류 문구로 안내)", not any(v.get() for v in dlg3.veh_vars.values()) and "체크" in (dlg3.collect() or ""))
        dlg4 = UR.ReportDialog(parent, [])
        check("운행거리 엑셀에서 차량을 못 읽으면 설정의 예비 목록 + 안내 문구", list(dlg4.veh_vars) == sorted(settings.REPORT_VEHICLE_NUMBERS) and "예비" in dlg4.cars_note)
        dlg2.v_datecell.set("ZZ")
        check("잘못된 입력은 오류 문구", "날짜 셀" in (dlg2.collect() or ""))
        dlg2.v_datecell.set("A7")
        dlg2.v_target.set(os.path.join(tmp, "없는폴더"))
        check("없는 일지 폴더는 오류 문구", "일지 폴더" in (dlg2.collect() or ""))
        parents = [k.get("parent") for _n, _a, k in mb.log]
        check("메시지창은 모두 이 창(parent)을 지정", mb.log == [] or all(p is not None for p in parents))
        dlg.on_close()
        check("닫기: 창 파괴 + 로그 연결 해제", dlg.root.destroyed and C._SINK is None)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print("[5] 연결 (ui_main 단추 / main.py --cli)")
    src_main = open(os.path.join(ROOT, "ui", "ui_main.py"), encoding="utf-8").read()
    check("ui_main: [통합 출력] 단추가 on_report 에 연결", 'text="통합 출력", command=on_report' in src_main)
    check("ui_main: [처리 차량]과 같은 차량 목록(valid_cars)을 넘김", "ask_report(win, valid_cars)" in src_main)
    src_entry = open(os.path.join(ROOT, "main.py"), encoding="utf-8").read()
    check("main.py: --cli 는 cli_main 으로", "'--cli' in sys.argv" in src_entry and "sys.exit(cli_main())" in src_entry and "from logsheet_console import cli_main" in src_entry)

    print("[6] 파일 이름·폴더로 미리 거르기")
    tmp = tempfile.mkdtemp()
    try:
        C, RUN = fresh_modules()
        import logsheet_util as U
        import logsheet_read as RD
        C.set_vehicle_numbers(VEH)
        b = os.path.join(tmp, "2026년")                              # 일지 폴더 = '2026년' (연도는 이 폴더 이름에서)
        infer = U.infer_path_info
        check("'11월02일.xlsx' + 루트 2026년 + 차량 폴더 4474", infer(os.path.join(b, "4474", "11월02일.xlsx"), b) == (D(2026, 11, 2), "4474"))
        check("'2026-11-26(4474).xlsx' 는 이름의 날짜와 (차량)", infer(os.path.join(b, "4474", "2026-11-26(4474).xlsx"), b) == (D(2026, 11, 26), "4474"))
        check("'11월06일.xlsx-1' 복사본도 같은 날짜", infer(os.path.join(b, "4474", "11월06일.xlsx-1"), b)[0] == D(2026, 11, 6))
        check("'11월06일-2.xlsx' 이어지는 장도 같은 날짜", infer(os.path.join(b, "1799(흡입)", "11월06일-2.xlsx"), b) == (D(2026, 11, 6), "1799"))
        t2 = os.path.join(tmp, "01-일지 테스트")
        check("폴더 '2026년 1799' 에서 연도와 차량", infer(os.path.join(t2, "1799(흡입)", "2026년 1799", "08월11일.xlsx"), t2) == (D(2026, 8, 11), "1799"))
        check("폴더 '2018년도\\10월' 에서 연도", infer(os.path.join(t2, "4474", "2018년도", "10월", "10월30일.xlsx"), t2) == (D(2018, 10, 30), "4474"))
        check("폴더 '2023년도-4614' 에서 연도와 차량", infer(os.path.join(t2, "4614(3.5톤)", "2023년도-4614", "10월", "10월17일.xlsx"), t2) == (D(2023, 10, 17), "4614"))
        check("연도를 알 수 없으면 날짜는 None(항상 열어서 A7 로 판단)", infer(os.path.join(t2, "1799", "11월02일.xlsx"), t2) == (None, "1799"))
        check("차량 폴더가 둘 이상 겹치면 차량은 None", infer(os.path.join(t2, "4474", "4485", "2026-11-26.xlsx"), t2)[1] is None)

        def mk(rel, veh, when, odo, fuel, a7=True):
            os.makedirs(os.path.join(b, os.path.dirname(rel)), exist_ok=True)
            wb = openpyxl.Workbook()
            _form(wb.active, veh, when, odo, odo - 20, fuel, 10, 50, 60, ["작업"], ["현장 A"], a7=a7)
            wb.save(os.path.join(b, rel))
        mk("4474/10월05일.xlsx", "4474", dt.datetime(2026, 10, 5), 1000, 100)           # 읽기 시작(11월)보다 한참 이전 -> 열지 않음
        mk("4474/10월28일.xlsx", "4474", dt.datetime(2026, 10, 28), 1010, 0)            # 여유(7일) 안 -> 열어서 A7 로 판단
        mk("4474/11월02일.xlsx", "4474", dt.datetime(2026, 11, 2), 1020, 100)
        mk("4474/11월06일.xlsx", "4474", dt.datetime(2026, 11, 10), 1030, 0)            # 이름은 11-06, 일지 A7 은 11-10 (충돌)
        mk("4474/2026-11-26(4474).xlsx", "4474", None, 1040, 100, a7=False)             # A7 이 비어 있어 이름 날짜를 씀
        mk("1799/11월03일.xlsx", "1799", dt.datetime(2026, 11, 3), 500, 100)
        mk("5555/2026-10-02(5555).xlsx", "5555", dt.datetime(2026, 10, 2), 700, 100)

        def run_on(sel, prefilter, name):
            C2, R2 = fresh_modules()
            opens = []
            real = RD.load_workbook_any
            RD.load_workbook_any = lambda p: (opens.append(os.path.basename(p)), real(p))[1]
            try:
                opts = {"target": b, "output": os.path.join(tmp, f"o_{name}.xlsx"), "vehicles": VEH, "selected": sel or VEH, "from": ["", "", ""], "to": ["", "", ""],
                        "start": ["2026", "11", ""], "datecell": "A7", "mode": "fresh", "sep": "; ", "col_widths": dict(C2.DEFAULT_FIXED_WIDTH_COLS),
                        "bools": {n: (prefilter or n not in PREFILTER_NAMES) for n, _l in C2.BOOL_OPTIONS}, "color": "FFA500"}
                assert R2.apply_options(opts) is None
                buf = []
                C2.set_log_sink(buf.append)
                try:
                    with contextlib.redirect_stdout(io.StringIO()):
                        R2.main()
                finally:
                    C2.set_log_sink(None)
            finally:
                RD.load_workbook_any = real
            out = glob.glob(os.path.join(tmp, f"o_{name}*.xlsx"))
            return norm_log("".join(buf), tmp), dump_xlsx(out[0]), opens
        log_off, dump_off, op_off = run_on(None, False, "off")
        log_on, dump_on, op_on = run_on(None, True, "on")
        check("거르기를 켜도 결과 엑셀은 끈 것과 칸마다 같다", dump_on == dump_off)
        check("끄면 이름 규칙에 맞는 일지 7개를 모두 열고, 켜면 범위 밖 2개를 열지 않는다", len(op_off) == 7 and len(op_on) == 5 and not ({"10월05일.xlsx", "2026-10-02(5555).xlsx"} & set(op_on)), (op_off, op_on))
        check("여유(7일) 안인 10월28일 일지는 열어서 A7 로 판단", "10월28일.xlsx" in op_on)
        check("로그에 열지 않은 파일 수가 나온다", "열지 않은 파일 2개" in log_on and "열지 않고 건너뜀: 2개" in log_on and "열지 않은 파일" not in log_off)
        check("이름(폴더) 날짜와 일지 A7 이 다르면 알려 준다 (11월06일 / A7 11-10)", "11월06일.xlsx → 파일명·폴더 2026-11-06 / 일지 A7 2026-11-10" in log_on.replace("\\", "/"), log_on[-900:])
        check("일지 A7 이 비어 이름 날짜를 쓴 일지는 충돌로 보지 않는다", "2026-11-26(4474)" not in log_on.split("A7이 다른")[-1] if "A7이 다른" in log_on else True)
        log_v_off, dump_v_off, op_v_off = run_on(["4474"], False, "voff")
        log_v_on, dump_v_on, op_v_on = run_on(["4474"], True, "von")
        check("차량 4474 만 고를 때도 결과는 같고", dump_v_on == dump_v_off)
        check("다른 차량 폴더(1799, 5555) 일지는 열지 않는다", len(op_v_on) == 4 and "11월03일.xlsx" not in op_v_on and "열지 않은 파일 3개" in log_v_on, (op_v_on, log_v_on[-600:]))
        check("차량 선택 거르기 안내(날짜 2 / 차량 1)", "날짜 2개 / 선택하지 않은 차량 1개" in log_v_on)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    ok = sum(results)
    print(f"\n결과: {ok}/{len(results)} 통과")
    return 0 if ok == len(results) else 1


if __name__ == "__main__":
    if len(sys.argv) > 2 and sys.argv[1] == "--record":
        record_golden(sys.argv[2], GOLDEN)
        print("기준 값 기록 완료:", GOLDEN)
        sys.exit(0)
    sys.exit(main())
