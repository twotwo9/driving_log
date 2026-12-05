# -*- coding: utf-8 -*-
"""test_logsheet_options.py - 통합 출력의 [설정] 창 항목과 결과 엑셀 옵션 시험

[무엇을 확인하나]
 1) 결과 엑셀 : 구간마다 굵은 바깥 선 / 구간거리(km) 열 / 운행일수 열 / 목적지(개수) 열을 껐을 때, 그 항목만 빠지고 남은 열의 값은 모두 켰을 때와 같은지
 2) 색 표시 : 끄면 일지 부족 구간에 색을 칠하지 않는지
 3) 이어쓰기 : 열 구성이 다른 기존 결과 파일에는 이어쓰지 않고(파일 그대로) 알려 주는지, 같은 구성이면 이어쓰는지
 4) 저장값 변환 (mark_incomplete / excel_opts / year_range)
 5) 창 ⑥ 옵션 : 색 줄이 설정 창으로 옮겨졌는지, 옵션 잠금이 나머지 V 들을 잠그고 푸는지
 6) 설정 창 [엑셀 결과 항목] 탭 : [일지 부족 구간 색 표시 사용] V + 색상 선택(기본 색 / 사용자 지정 / 노란색 거부), 굵은 선·열 V 4개, 확인/취소/기본값 복원, 저장/복원
 7) 설정 창 [구역 제목 스타일 · 화면] 탭 : 연도 선택 목록의 범위(첫 연도~마지막 연도)를 바꾸면 ③ 날짜 구간 · ④ 읽기 시작의 연도 목록이 바뀌는지
실행:  python tests\test_logsheet_options.py      (실제 화면·엑셀 프로그램은 쓰지 않는다)
"""
import contextlib
import glob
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

import openpyxl
import test_logsheet as T

results = []


def check(name, cond, extra=""):
    results.append(bool(cond))
    print(("  [OK]  " if cond else "  [실패] ") + name + ("" if cond else f"  {extra}"))


def _norm(v):
    return re.sub(r"\s+", "", str(v if v is not None else ""))


def table(path):
    """결과 엑셀을 읽어 (머리글 목록, {머리글: [2행부터의 값]}, 굵은 선 칸 수, 색 칠한 행 수) 로 돌려준다."""
    ws = openpyxl.load_workbook(path).active
    heads = [_norm(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]
    cols = {h: [ws.cell(r, c).value for r in range(2, ws.max_row + 1)] for c, h in enumerate(heads, 1)}
    thick = 0
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if any(getattr(c.border, s) is not None and getattr(c.border, s).style == "medium" for s in ("left", "right", "top", "bottom")):
                thick += 1
    colored = sum(1 for r in range(2, ws.max_row + 1) if ws.cell(r, 1).fill.fill_type and str(ws.cell(r, 1).fill.fgColor.rgb)[-6:] == "FFA500")
    return heads, cols, thick, colored


def run_opts(tmp, root, name, excel=None, color="FFA500", mode="fresh"):
    C, RUN = T.fresh_modules()
    out = os.path.join(tmp, f"{name}.xlsx")
    opts = {"target": root, "output": out, "vehicles": T.VEH, "selected": T.VEH, "from": ["", "", ""], "to": ["", "", ""],
            "start": ["2026", "10", ""], "datecell": "A7", "mode": mode, "sep": "; ", "col_widths": dict(C.DEFAULT_FIXED_WIDTH_COLS),
            "bools": {n: n not in T.PREFILTER_NAMES for n, _l in C.BOOL_OPTIONS}, "excel": excel or {}, "color": color}
    err = RUN.apply_options(opts)
    assert err is None, err
    buf = []
    C.set_log_sink(buf.append)
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            RUN.main()
    finally:
        C.set_log_sink(None)
    outs = sorted(glob.glob(os.path.join(tmp, f"{name}*.xlsx")))
    return "".join(buf), (outs[0] if outs else None), C


def main():
    print("[1] 결과 엑셀: 굵은 선 / 구간거리 / 운행일수 / 목적지(개수) 열")
    tmp = tempfile.mkdtemp()
    try:
        root = os.path.join(tmp, "일지")
        T.build_samples(root)
        _, full_path, C = run_opts(tmp, root, "full")
        heads, cols, thick, colored = table(full_path)
        check("모두 켜면 열 17개, 굵은 선과 구간거리 값이 있다", len(heads) == 17 and thick > 0 and any(v is not None for v in cols["구간거리(km)"]), (len(heads), thick))
        check("기본값은 모두 켜짐", all(getattr(C, n) for n, _l in C.EXCEL_OPTIONS) and C.HEADERS == C.ALL_HEADERS)

        def same_columns(h2, c2):
            return all(c2[h] == cols[h] for h in h2)
        _, p, C2 = run_opts(tmp, root, "noborder", excel={"USE_PERIOD_BORDER": False})
        h2, c2, th2, _ = table(p)
        check("굵은 선을 끄면 굵은 선이 없고 열과 값은 그대로", th2 == 0 and h2 == heads and same_columns(h2, c2))
        _, p, C2 = run_opts(tmp, root, "nodist", excel={"USE_PERIOD_DIST": False})
        h2, c2, th2, _ = table(p)
        check("구간거리(km) 열만 끄면 그 열만 빠진다", "구간거리(km)" not in h2 and len(h2) == 16 and set(heads) - set(h2) == {"구간거리(km)"} and same_columns(h2, c2) and th2 > 0)
        _, p, C2 = run_opts(tmp, root, "nodays", excel={"USE_PERIOD_DAYS": False})
        h2, c2, _, _ = table(p)
        check("운행일수 열만 끄면 그 열만 빠진다", "운행일수" not in h2 and len(h2) == 16 and same_columns(h2, c2))
        _, p, C2 = run_opts(tmp, root, "nodest", excel={"USE_DEST_COUNT": False})
        h2, c2, _, _ = table(p)
        check("목적지(개수) 열만 끄면 그 열만 빠진다 (목적지 열은 남음)", "목적지(개수)" not in h2 and "목적지" in h2 and len(h2) == 16 and same_columns(h2, c2))
        _, p, C2 = run_opts(tmp, root, "none", excel={"USE_PERIOD_BORDER": False, "USE_PERIOD_DIST": False, "USE_PERIOD_DAYS": False, "USE_DEST_COUNT": False})
        h2, c2, th2, col2 = table(p)
        check("전부 끄면 열 14개, 굵은 선 없음, 남은 열 값은 같고 일지 부족 색은 그대로", len(h2) == 14 and th2 == 0 and same_columns(h2, c2) and col2 == colored, (len(h2), th2, col2, colored))
        check("끈 설정은 C.HEADERS 에도 반영", "구간거리(km)" not in C2.HEADERS and "목적지(개수)" in C2.ALL_HEADERS)
        ws = openpyxl.load_workbook(p).active
        check("끈 열이 있어도 열 너비·고정 틀·필터가 정상", ws.freeze_panes is not None and ws.auto_filter.ref.startswith("A1:") and ws.column_dimensions["A"].width is not None)

        print("[2] 일지 부족 구간 색 표시 끄기")
        _, p, C2 = run_opts(tmp, root, "nocolor", color=None)
        h2, c2, th2, col2 = table(p)
        check("색 표시를 끄면 색을 칠하지 않고 값은 같다", colored > 0 and col2 == 0 and h2 == heads and same_columns(h2, c2) and C2.MARK_INCOMPLETE is False, (colored, col2))
        lg, p, _ = run_opts(tmp, root, "nocolor2", color=None)
        check("로그에도 '표시 안 함'", "일지 부족 구간 표시: 표시 안 함" in lg)

        print("[3] 이어쓰기와 열 구성")
        lg1, p1, _ = run_opts(tmp, root, "ap_full", mode="append")
        before = open(p1, "rb").read()
        lg2, p2, _ = run_opts(tmp, root, "ap_full", mode="append", excel={"USE_DEST_COUNT": False})
        check("열 구성이 다르면 이어쓰지 않고 알려 준다", "열 구성이 지금 설정" in lg2 and "[오류]" in lg2)
        check("그때 기존 결과 파일은 그대로(바이트 동일)", open(p1, "rb").read() == before)
        lg3, p3, _ = run_opts(tmp, root, "ap_full", mode="append")
        check("같은 구성이면 정상적으로 이어쓴다(이미 있는 항목은 건너뜀)", "열 구성이 지금 설정" not in lg3 and "이미 있어 건너뜀" in lg3)
        lg4, p4, _ = run_opts(tmp, root, "ap_red", mode="append", excel={"USE_PERIOD_DIST": False, "USE_PERIOD_DAYS": False})
        lg5, p5, _ = run_opts(tmp, root, "ap_red", mode="append", excel={"USE_PERIOD_DIST": False, "USE_PERIOD_DAYS": False})
        h5, _, _, _ = table(p5)
        check("열을 뺀 구성으로 만든 파일에도 같은 구성이면 이어쓴다", "열 구성이 지금 설정" not in lg5 and len(h5) == 15)
        lg6, p6, _ = run_opts(tmp, root, "ap_red", mode="append")
        check("반대로 열을 뺀 파일에 전체 구성으로 이어써도 막는다", "열 구성이 지금 설정" in lg6)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print("[4] 저장값 변환")
    C, RUN = T.fresh_modules()
    o = RUN.snapshot_to_options({"mark_incomplete": False, "color": "주황 (기본)", "excel_opts": {"USE_DEST_COUNT": False}}, vehicles=["1799"])
    check("mark_incomplete=False 이면 색 없음", o["color"] is None)
    check("excel_opts 가 옵션으로 변환되고 나머지는 기본값(켜짐)", o["excel"] == {"USE_PERIOD_BORDER": True, "USE_PERIOD_DIST": True, "USE_PERIOD_DAYS": True, "USE_DEST_COUNT": False})
    check("예전 저장값 '표시 안 함' 도 색 없음", RUN.snapshot_to_options({"color": C.NO_MARK_LABEL}, vehicles=["1799"])["color"] is None)
    check("저장값이 없으면 색과 열 모두 기본값", RUN.snapshot_to_options({}, vehicles=["1799"])["color"] == C.INCOMPLETE_RGB)
    import specs
    ok, bad = specs._report_clean({"mark_incomplete": True, "excel_opts": {"USE_PERIOD_BORDER": False}, "excel": {}, "year_range": [2020, 2030]})
    check("_report_clean: mark_incomplete / excel_opts / year_range 를 받아들임", ok == {"mark_incomplete": True, "excel_opts": {"USE_PERIOD_BORDER": False}, "year_range": [2020, 2030]} and [k for k, _w in bad] == ["excel"])
    ok, bad = specs._report_clean({"year_range": [2030, 2020]})
    check("_report_clean: 첫 연도가 마지막 연도보다 크면 버림", ok == {} and [k for k, _w in bad] == ["year_range"])

    print("[5] 창 ⑥ 옵션: 색 줄은 설정 창으로 옮겨짐")
    tmp = tempfile.mkdtemp()
    try:
        root = os.path.join(tmp, "일지")
        T.build_samples(root)
        import _fake_tk_report as FT
        tk, mb = FT.install()
        for m in ("ui_report", "ui_report_settings", "winutil", "widgets"):
            sys.modules.pop(m, None)
        import settings, storage
        C, RUN = T.fresh_modules()
        import ui_report as UR
        cfg_file = os.path.join(tmp, "cfg.json")
        settings.TARGET_BASE_DIR = root
        settings.FILES["log_file"] = os.path.join(tmp, "log.json")
        settings.PATH_CONFIG_FILE = cfg_file
        storage._side_file_path = lambda name, logfile=None: cfg_file
        parent = FT.FakeWidget()
        cars = ["1799", "4474", "5555"]
        dlg = UR.ReportDialog(parent, cars)
        check("⑥ 옵션에는 색 선택 칸이 없다 (색은 설정 창에서)", not hasattr(dlg, "cb_color") and not hasattr(dlg, "chk_mark") and not hasattr(dlg, "swatch"))
        check("⑥ 옵션 V 는 읽기·합치기·속도 옵션뿐", len(dlg.opt_widgets) == len(C.BOOL_OPTIONS))
        check("일지 부족 구간 색 표시는 처음에 켜짐, 색은 주황(기본)", dlg.v_mark.get() is True and dlg.current_color() == "FFA500")
        dlg.v_lock.set(True)
        dlg._apply_lock()
        check("옵션 잠금을 켜면 ⑥ 옵션 V 들이 모두 잠긴다", all(w.kw.get("state") == "disabled" for w in dlg.opt_widgets))
        dlg.v_lock.set(False)
        dlg._apply_lock()
        check("잠금을 풀면 모두 다시 사용 가능", all(w.kw.get("state") == "normal" for w in dlg.opt_widgets))
        check("실행 확인 문구의 색 항목", "일지 부족 구간 색: 주황 (기본)" in dlg._confirm_text("X.xlsx"))

        print("[6] 설정 창 [엑셀 결과 항목] 탭: 일지 부족 구간 색 + 굵은 선 + 열")
        tabs, navs = [], []

        class NB(FT.FakeWidget):
            def __init__(self, *a, **k):
                super().__init__(*a, **k)
                self.sel = 0
                navs.append(self)

            def add(self, child, **k):
                tabs.append(k.get("text"))

            def select(self, child=None):
                if child is not None:
                    self.sel = 0
                return self.sel

            def index(self, x):
                return x
        sys.modules["tkinter.ttk"].Notebook = NB

        def open_win(d):
            d._set_win = None
            del tabs[:]
            d.open_settings()
            win = d._set_win
            return win, list(FT.walk(win))

        def widgets_of(ws):
            chk_mark = next(w for w in ws if w.__class__.__name__ == "Checkbutton" and w.kw.get("text") == "일지 부족 구간 색 표시 사용")
            cb_mark = next(w for w in ws if w.__class__.__name__ == "Combobox" and "주황 (기본)" in (w.kw.get("values") or []))
            btn_ok = next(w for w in ws if w.kw.get("text") == "확인")
            btn_cancel = next(w for w in ws if w.kw.get("text") == "취소")
            btn_restore = next(w for w in ws if str(w.kw.get("text", "")).startswith("기본값 복원"))
            return chk_mark, cb_mark, btn_ok, btn_cancel, btn_restore
        win, ws = open_win(dlg)
        check("설정 창에 탭이 3개, 새 탭 이름은 '엑셀 결과 항목'", len(tabs) == 3 and "엑셀 결과 항목" in tabs[2], tabs)
        chk_mark, cb_mark, btn_ok, btn_cancel, btn_restore = widgets_of(ws)
        mvar, cvar = chk_mark.kw["variable"], cb_mark.kw["textvariable"]
        check("새 탭에 [일지 부족 구간 색 표시 사용] V 와 색상 선택 칸이 있고 처음 상태는 켜짐/주황", mvar.get() is True and cvar.get() == "주황 (기본)" and cb_mark.kw.get("state") == "readonly")
        mvar.set(False)
        chk_mark.command()
        check("V 를 끄면 색상 선택 칸이 회색(disabled)", cb_mark.kw.get("state") == "disabled")
        mvar.set(True)
        chk_mark.command()
        check("다시 켜면 선택 가능(readonly)", cb_mark.kw.get("state") == "readonly")
        cvar.set("빨강")
        cb_mark.binds["<<ComboboxSelected>>"]()
        btn_ok.command()
        check("[확인]: 고른 기본 색(빨강)이 적용되고 창이 닫힌다", dlg.v_mark.get() is True and dlg.current_color() == "FF6B6B" and win.destroyed)
        check("collect 하면 그 색으로 실행 설정이 바뀐다", dlg.collect() is None and C.INCOMPLETE_RGB == "FF6B6B" and C.MARK_INCOMPLETE is True)
        check("실행 확인 문구에 새 색 이름", "일지 부족 구간 색: 빨강" in dlg._confirm_text("X.xlsx"))

        win, ws = open_win(dlg)
        chk_mark, cb_mark, btn_ok, btn_cancel, btn_restore = widgets_of(ws)
        tk.colorchooser.askcolor = lambda *a, **k: ((0, 0, 0), "#123456")
        cb_mark.kw["textvariable"].set(C.CUSTOM_PICK_LABEL)
        cb_mark.binds["<<ComboboxSelected>>"]()
        check("[직접 선택…]으로 고른 색이 '사용자 지정 (#...)' 으로 목록에 들어간다", cb_mark.kw["textvariable"].get() == "사용자 지정 (#123456)" and "사용자 지정 (#123456)" in cb_mark.kw["values"])
        btn_ok.command()
        check("[확인]: 사용자 지정 색 적용", dlg.current_color() == "123456" and dlg.custom_hex == "123456")
        win, ws = open_win(dlg)
        chk_mark, cb_mark, btn_ok, btn_cancel, btn_restore = widgets_of(ws)
        check("다시 열면 사용자 지정 색이 그대로 보인다", cb_mark.kw["textvariable"].get() == "사용자 지정 (#123456)")
        tk.colorchooser.askcolor = lambda *a, **k: ((255, 255, 0), "#FFFF00")
        cb_mark.kw["textvariable"].set(C.CUSTOM_PICK_LABEL)
        n_warn = len(mb.log)
        cb_mark.binds["<<ComboboxSelected>>"]()
        check("노란색은 거부하고 안내(경고창), 색은 그대로", len(mb.log) == n_warn + 1 and mb.log[-1][0] == "showwarning" and cb_mark.kw["textvariable"].get() == "사용자 지정 (#123456)")
        chk_mark.kw["variable"].set(False)
        chk_mark.command()
        btn_cancel.command()
        check("[취소]: 바꾼 내용을 버리고 닫는다", win.destroyed and dlg.v_mark.get() is True and dlg.current_color() == "123456")

        win, ws = open_win(dlg)
        chk_mark, cb_mark, btn_ok, btn_cancel, btn_restore = widgets_of(ws)
        chk_mark.kw["variable"].set(False)
        chk_mark.command()
        btn_ok.command()
        check("[확인]: 색 표시 사용을 끄면 색은 None, collect 하면 MARK_INCOMPLETE 꺼짐", dlg.v_mark.get() is False and dlg.current_color() is None and dlg.collect() is None and C.MARK_INCOMPLETE is False)
        check("실행 확인 문구는 '표시 안 함'", "일지 부족 구간 색: 표시 안 함" in dlg._confirm_text("X.xlsx"))
        with open(cfg_file, encoding="utf-8") as f:
            saved = json.load(f)["_report"]
        check("저장: mark_incomplete=False, 색은 사용자 지정 값 그대로 기억", saved["mark_incomplete"] is False and saved["custom_hex"] == "123456")
        dlgr = UR.ReportDialog(parent, cars)
        win, ws = open_win(dlgr)
        chk_mark, cb_mark, *_ = widgets_of(ws)
        check("다시 열면 V 가 꺼진 채 복원, 설정 창에서도 색 칸이 회색", dlgr.v_mark.get() is False and chk_mark.kw["variable"].get() is False and cb_mark.kw.get("state") == "disabled")
        with open(cfg_file, "w", encoding="utf-8") as f:
            json.dump({"_report": {"color": C.NO_MARK_LABEL}}, f, ensure_ascii=False)
        dlgl = UR.ReportDialog(parent, cars)
        check("예전 저장값 '표시 안 함' 은 V 를 끈 것으로 불러온다", dlgl.v_mark.get() is False)

        with open(cfg_file, "w", encoding="utf-8") as f:
            json.dump({}, f)
        dlg4 = UR.ReportDialog(parent, cars)
        win, ws = open_win(dlg4)
        boxes = {w.kw.get("text"): w for w in ws if w.__class__.__name__ == "Checkbutton"}
        labels = [lab for _n, lab in dlg4.EXCEL_OPTIONS]
        check("새 탭에 V 항목 4개: 굵은 선 / 구간거리(km) / 운행일수 / 목적지(개수)", all(l in boxes for l in labels) and len(labels) == 4 and "굵은" in labels[0], list(boxes))
        check("처음에는 모두 켜짐(V)", all(boxes[l].kw["variable"].get() is True for l in labels))
        chk_mark, cb_mark, btn_ok, btn_cancel, btn_restore = widgets_of(ws)
        boxes["목적지(개수) 열"].kw["variable"].set(False)
        boxes[labels[0]].kw["variable"].set(False)
        chk_mark.kw["variable"].set(False)
        chk_mark.command()
        cb_mark.kw["textvariable"].set("빨강")
        cb_mark.binds["<<ComboboxSelected>>"]()
        navs[-1].sel = 2
        btn_restore.command()
        check("탭 3 에서 [기본값 복원]: V 4개와 색 표시 사용이 모두 켜지고 색은 주황(기본)", all(boxes[l].kw["variable"].get() is True for l in labels) and chk_mark.kw["variable"].get() is True
              and cb_mark.kw["textvariable"].get() == "주황 (기본)" and cb_mark.kw.get("state") == "readonly")
        boxes["목적지(개수) 열"].kw["variable"].set(False)
        boxes[labels[0]].kw["variable"].set(False)
        btn_ok.command()
        check("[확인]: 굵은 선·목적지(개수) 열 선택이 저장되고 창이 닫힌다", dlg4.excel_opts == {"USE_PERIOD_BORDER": False, "USE_PERIOD_DIST": True, "USE_PERIOD_DAYS": True, "USE_DEST_COUNT": False} and win.destroyed)
        with open(cfg_file, encoding="utf-8") as f:
            saved = json.load(f)["_report"]
        check("앱 설정 파일에 excel_opts 로 저장", saved["excel_opts"]["USE_DEST_COUNT"] is False and saved["excel_opts"]["USE_PERIOD_BORDER"] is False)
        check("collect 하면 굵은 선·목적지(개수) 열이 꺼진 설정이 적용", dlg4.collect() is None and C.USE_PERIOD_BORDER is False and "목적지(개수)" not in C.HEADERS and "구간거리(km)" in C.HEADERS)
        dlg5 = UR.ReportDialog(parent, cars)
        check("다시 열면 저장한 항목이 복원", dlg5.excel_opts["USE_DEST_COUNT"] is False and dlg5.excel_opts["USE_PERIOD_DIST"] is True)
        dlg5.v_output.set(os.path.join(tmp, "결과", "통합.xlsx"))
        dlg5.v_start_year.set("2026")
        dlg5.v_start_month.set("10")
        check("창에서 실행(_worker)하면 목적지(개수) 열이 빠진 엑셀이 나온다", dlg5.collect() is None)
        dlg5._worker()
        out_path = None
        while True:
            try:
                it = dlg5.q.get_nowait()
            except Exception:
                break
            if it[0] == "done":
                out_path = it[2]
        h5, _, th5, _ = table(out_path) if out_path else ([], {}, -1, 0)
        check("결과: '목적지(개수)' 없음, 굵은 선 없음, 구간거리 있음", "목적지(개수)" not in h5 and th5 == 0 and "구간거리(km)" in h5, (h5, th5))

        print("[7] 설정 창 [구역 제목 스타일 · 화면] 탭: 연도 선택 목록 범위")
        with open(cfg_file, "w", encoding="utf-8") as f:
            json.dump({}, f)
        dlgy = UR.ReportDialog(parent, cars)
        check("처음 연도 목록은 2015~2040 (settings.REPORT_YEAR_FROM/TO), 연도 콤보박스 3개(③ 시작·종료, ④ 시작)", dlgy.year_values()[0] == "2015" and dlgy.year_values()[-1] == "2040"
              and len(dlgy.year_boxes) == 3 and all(b.kw["values"] == [""] + dlgy.year_values() for b in dlgy.year_boxes))
        win, ws = open_win(dlgy)
        ycombos = [w for w in ws if w.__class__.__name__ == "Combobox" and len(w.kw.get("values") or []) == 201]
        check("설정 창 탭 2 에 첫 연도·마지막 연도 선택 칸이 있고 현재 값이 들어 있다", len(ycombos) == 2 and ycombos[0].kw["textvariable"].get() == "2015" and ycombos[1].kw["textvariable"].get() == "2040")
        btn_ok = next(w for w in ws if w.kw.get("text") == "확인")
        ycombos[0].kw["textvariable"].set("2030")
        ycombos[1].kw["textvariable"].set("2020")
        n_err = len(mb.log)
        btn_ok.command()
        check("첫 연도가 마지막 연도보다 크면 오류 안내 + 창은 열린 채 + 목록 그대로", len(mb.log) == n_err + 1 and mb.log[-1][0] == "showerror" and not win.destroyed and dlgy.year_range == [2015, 2040])
        ycombos[0].kw["textvariable"].set("1800")
        ycombos[1].kw["textvariable"].set("2030")
        btn_ok.command()
        check("범위 밖 연도(1800)도 오류 안내", len(mb.log) == n_err + 2 and not win.destroyed and dlgy.year_range == [2015, 2040])
        ycombos[0].kw["textvariable"].set("2020")
        ycombos[1].kw["textvariable"].set("2030")
        btn_ok.command()
        check("[확인]: 연도 목록이 2020~2030 으로 바로 바뀐다(3개 콤보박스 모두)", dlgy.year_range == [2020, 2030] and win.destroyed
              and all(b.kw["values"] == [""] + [str(y) for y in range(2020, 2031)] for b in dlgy.year_boxes))
        with open(cfg_file, encoding="utf-8") as f:
            saved = json.load(f)["_report"]
        check("앱 설정 파일에 year_range 로 저장", saved["year_range"] == [2020, 2030])
        dlgz = UR.ReportDialog(parent, cars)
        check("다시 열면 연도 목록 범위가 복원되고 콤보박스 목록에도 반영", dlgz.year_range == [2020, 2030] and all(b.kw["values"] == [""] + [str(y) for y in range(2020, 2031)] for b in dlgz.year_boxes))
        check("목록 밖 연도를 입력해도 그대로 둔다 (직접 입력 허용: state=normal)", all(b.kw.get("state") == "normal" for b in dlgz.year_boxes))
        win, ws = open_win(dlgz)
        ycombos = [w for w in ws if w.__class__.__name__ == "Combobox" and len(w.kw.get("values") or []) == 201]
        navs[-1].sel = 1
        next(w for w in ws if str(w.kw.get("text", "")).startswith("기본값 복원")).command()
        check("탭 2 에서 [기본값 복원]: 연도 목록 범위도 2015~2040 으로", ycombos[0].kw["textvariable"].get() == "2015" and ycombos[1].kw["textvariable"].get() == "2040")
        with open(cfg_file, "w", encoding="utf-8") as f:
            json.dump({"_report": {"year_range": [2030, 2020]}}, f)
        with contextlib.redirect_stdout(io.StringIO()):
            dlgb = UR.ReportDialog(parent, cars)
        check("저장값이 잘못되면(첫 연도 > 마지막 연도) 무시하고 기본 목록", dlgb.year_range == [2015, 2040])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    ok = sum(results)
    print(f"\n결과: {ok}/{len(results)} 통과")
    return 0 if ok == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
