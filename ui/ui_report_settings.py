# -*- coding: utf-8 -*-
"""설정 탭 순서: 열 너비 · 엑셀 결과 / 엑셀 결과 항목 / 구역 제목 스타일 · 화면.
탭 내용과 저장값은 유지하고 배치만 변경."""
import settings
from winutil import _center_on_parent, _hide_until_ready, _schedule_fade_in, _style_titlebar, _theme_palette
import logsheet_config as C
try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, colorchooser
    from tkinter import font as tkfont
    from tkinter.scrolledtext import ScrolledText
    HAS_TK = True
except ImportError:
    HAS_TK = False

class ReportSettingsMixin:
    """통합 출력 창의 [설정] 보조창(열 너비·엑셀 결과 / 엑셀 결과 항목 / 구역 제목 스타일·화면·연도 목록)"""

    def _tab_header(self, tab, banner_color, title, desc):
        """탭 맨 위에 색 배너(제목) + 적용 대상/시점 설명을 넣어 탭을 구분한다."""
        tk.Label(tab, text=f"  {title}", bg=banner_color, fg="white", anchor="w",
                 font=self._title_font(size=None, bold=True, use_style=False),
                 pady=5).pack(fill="x")
        tk.Label(tab, text=desc, anchor="w", justify="left", fg="#444444",
                 wraplength=420).pack(fill="x", padx=6, pady=(6, 2))

    @staticmethod
    def _ui_bg(widget):
        """설정 창 탭 안쪽 바탕색. ttk 위젯이 쓰는 바탕과 같은 색을 찾는다."""
        try:
            st = ttk.Style(widget)
            for name in ("TFrame", "TLabel"):
                c = st.lookup(name, "background")
                if c:
                    return c
        except Exception:
            pass
        try:
            return widget.winfo_toplevel().cget("bg")
        except Exception:
            return "#f0f0f0"

    def _scroll_tab(self, nb, text, bg, scrollers):
        """탭 하나를 세로 스크롤 되는 칸으로 만들어 돌려준다(내용은 돌려받은 칸에 넣는다). 탭을 고를 때는 돌려받은 칸의 _page 를 쓴다."""
        page = ttk.Frame(nb)
        nb.add(page, text=text)
        cv = tk.Canvas(page, highlightthickness=0, bd=0, bg=bg, yscrollincrement=20)
        sb = ttk.Scrollbar(page, orient="vertical", command=cv.yview)
        cv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        cv.pack(side="left", fill="both", expand=True)
        inner = tk.Frame(cv, bg=bg, bd=0, highlightthickness=0)
        wid = cv.create_window(0, 0, window=inner, anchor="nw")
        inner.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.bind("<Configure>", lambda e: cv.itemconfigure(wid, width=e.width))     # 창이 넓어지면 내용도 같은 폭으로
        inner._page, inner._canvas = page, cv
        scrollers[str(page)] = cv
        return inner

    def open_settings(self):
        if getattr(self, "_set_win", None) is not None:
            try:
                if self._set_win.winfo_exists():
                    self._set_win.lift()
                    return
            except Exception:
                pass
        win = tk.Toplevel(self.root)
        _hide_until_ready(win)      # 만드는 동안 투명하게 두어 크기·위치가 바뀌는 모습이 보이지 않게 한다
        self._set_win = win
        win.title("설정")
        win.transient(self.root)
        win.update_idletasks()
        _style_titlebar(win)   # 다른 창과 같은 제목 표시줄/아이콘 스타일
        win.resizable(True, True)      # 창 크기를 늘리거나 줄일 수 있다 (아래 [확인][취소] 줄은 항상 맨 아래에 붙어 있고, 탭 내용 칸이 늘고 줄며 넘치면 스크롤)
        pad = {"padx": 8, "pady": 4}
        ui_bg = self._ui_bg(win)
        scrollers = {}                 # {탭 칸 경로: 캔버스}
        boxes = []                     # 이 창의 모든 구역 상자 (공통 선 설정을 바로 보여 주기 위해)

        def sbox(parent, text):
            b = self._plain_box(parent, text, ui_bg)
            boxes.append(b)
            return b

        style = ttk.Style(win)
        style.configure("Settings.TNotebook.Tab", padding=(14, 6), font=self._title_font(use_style=False))
        try:
            style.map("Settings.TNotebook.Tab",
                      foreground=[("selected", "#000000"), ("!selected", "#777777")],
                      background=[("selected", "#FFFFFF"), ("!selected", "#D0D0D0")])
        except Exception:
            pass
        bf = ttk.Frame(win)                                    # [확인][취소] 줄: 먼저 맨 아래에 붙여 두어 창이 작아져도 항상 보인다
        bf.pack(side="bottom", fill="x", padx=8, pady=8)
        nb = ttk.Notebook(win, style="Settings.TNotebook")
        nb.pack(side="top", fill="both", expand=True, padx=8, pady=(8, 2))

        # ===== 탭 1: 열 너비 (결과 엑셀) =====
        tab1 = self._scroll_tab(nb, " 📊 열 너비 · 엑셀 결과 ", ui_bg, scrollers)
        self._tab_header(tab1, C.TAB_EXCEL_BANNER, "열 너비  ―  결과 엑셀 파일",
                         "저장되는 결과 엑셀의 고정 너비 열 크기를 정합니다. "
                         "다음 실행부터 적용됩니다. (프로그램 화면에는 영향 없음)")
        box1 = sbox(tab1, text=f"고정 너비 열  ({C.COL_WIDTH_MIN}~{C.COL_WIDTH_MAX})")
        box1.pack(fill="x", padx=6, pady=6)
        width_vars = {}
        wvalues = [str(n) for n in range(C.COL_WIDTH_MIN, C.COL_WIDTH_MAX + 1)]
        for i, h in enumerate(C.DEFAULT_FIXED_WIDTH_COLS):
            var = tk.StringVar(value=str(self.col_widths.get(h, C.DEFAULT_FIXED_WIDTH_COLS[h])))
            width_vars[h] = var
            ttk.Label(box1, text=h).grid(row=i, column=0, sticky="w", **pad)
            ttk.Combobox(box1, textvariable=var, values=wvalues, state="normal",
                         width=8).grid(row=i, column=1, sticky="w", **pad)

        # ===== 탭 2: 엑셀 결과 항목 (일지 부족 구간 색 / 구간마다 굵은 선 / 구간거리·운행일수·목적지(개수) 열 사용 여부) =====
        tab3 = self._scroll_tab(nb, " 📑 엑셀 결과 항목 ", ui_bg, scrollers)
        self._tab_header(tab3, C.TAB_EXCEL_BANNER, "엑셀 결과 항목  ―  결과 엑셀 파일",
                         "결과 엑셀에서 일지 부족 구간에 색을 칠할지(색 선택), 구간마다 굵은 바깥 선을 그릴지, "
                         "구간거리(km)·운행일수·목적지(개수) 열을 넣을지 V로 정합니다. 다음 실행부터 적용됩니다. (프로그램 화면에는 영향 없음)")
        box_mark = sbox(tab3, text="일지 부족 구간 색")
        box_mark.pack(fill="x", padx=6, pady=(6, 2))
        mark_var = tk.BooleanVar(value=bool(self.v_mark.get()))
        mark_state = {"hex": self.mark_rgb()}
        preset_hex = {h for _l, h in C.COLOR_PRESETS}

        def mark_label_for(h):
            for l, hh in C.COLOR_PRESETS:
                if hh == h:
                    return l
            return f"사용자 지정 (#{h})"

        def mark_values():
            vals = [l for l, _h in C.COLOR_PRESETS]
            if mark_state["hex"] not in preset_hex:
                vals.append(mark_label_for(mark_state["hex"]))
            vals.append(C.CUSTOM_PICK_LABEL)
            return vals

        mark_color_var = tk.StringVar(value=mark_label_for(mark_state["hex"]))
        chk_mark = ttk.Checkbutton(box_mark, text="일지 부족 구간 색 표시 사용", variable=mark_var, command=lambda: sync_mark())
        chk_mark.grid(row=0, column=0, columnspan=3, sticky="w", **pad)
        ttk.Label(box_mark, text="색상 선택").grid(row=1, column=0, sticky="w", **pad)
        cb_mark = ttk.Combobox(box_mark, textvariable=mark_color_var, values=mark_values(), state="readonly", width=24)
        cb_mark.grid(row=1, column=1, sticky="w", **pad)
        sw_mark = tk.Label(box_mark, width=4, relief="solid", borderwidth=1)
        sw_mark.grid(row=1, column=2, sticky="w", **pad)

        def sync_mark():
            on = bool(mark_var.get())
            cb_mark.config(state="readonly" if on else "disabled")
            sw_mark.config(bg=("#" + mark_state["hex"]) if on else "#f0f0f0")

        def mark_set_hex(h):
            mark_state["hex"] = h
            mark_color_var.set(mark_label_for(h))
            cb_mark.config(values=mark_values())
            sync_mark()

        def on_mark_sel(event=None):
            sel = mark_color_var.get()
            if sel == C.CUSTOM_PICK_LABEL:
                res = colorchooser.askcolor(color="#" + mark_state["hex"], title="일지 부족 구간 색상 선택", parent=win)
                h = str(res[1]).lstrip("#").upper() if res and res[1] else None
                if h and h == C.YELLOW_RGB:
                    messagebox.showwarning("색상 선택", "노란색은 이어쓰기의 '이번 회차 표시'와 겹쳐 사용할 수 없습니다.\n다른 색을 선택하세요.", parent=win)
                    h = None
                if h:
                    mark_set_hex(h)
                else:
                    mark_color_var.set(mark_label_for(mark_state["hex"]))
            else:
                for l, hh in C.COLOR_PRESETS:
                    if l == sel:
                        mark_set_hex(hh)
                        break
                else:
                    mark_color_var.set(mark_label_for(mark_state["hex"]))
        cb_mark.bind("<<ComboboxSelected>>", on_mark_sel)
        sync_mark()

        box_last = sbox(tab3, text="마지막 행 색  (결과 엑셀 맨 아래 데이터 줄 하나)")
        box_last.pack(fill="x", padx=6, pady=2)
        last_var = tk.BooleanVar(value=bool(self.v_last.get()))
        last_state = {"hex": self.last_hex}
        last_preset_hex = {h for _l, h in C.LAST_ROW_COLOR_PRESETS}

        def last_label_for(h):
            for l, hh in C.LAST_ROW_COLOR_PRESETS:
                if hh == h:
                    return l
            return f"사용자 지정 (#{h})"

        def last_values():
            vals = [l for l, _h in C.LAST_ROW_COLOR_PRESETS]
            if last_state["hex"] not in last_preset_hex:
                vals.append(last_label_for(last_state["hex"]))
            vals.append(C.CUSTOM_PICK_LABEL)
            return vals

        last_color_var = tk.StringVar(value=last_label_for(last_state["hex"]))
        chk_last = ttk.Checkbutton(box_last, text="마지막 행 색 표시 사용", variable=last_var, command=lambda: sync_last())
        chk_last.grid(row=0, column=0, columnspan=3, sticky="w", **pad)
        ttk.Label(box_last, text="색상 선택").grid(row=1, column=0, sticky="w", **pad)
        cb_last = ttk.Combobox(box_last, textvariable=last_color_var, values=last_values(), state="readonly", width=24)
        cb_last.grid(row=1, column=1, sticky="w", **pad)
        sw_last = tk.Label(box_last, width=4, relief="solid", borderwidth=1)
        sw_last.grid(row=1, column=2, sticky="w", **pad)
        box_last.columnconfigure(3, weight=1)           # 아래 안내 문구가 더 넓어도 남는 폭은 이 빈 칸이 받는다 (색상 선택·콤보박스·미리보기 사이가 벌어지지 않게)
        ttk.Label(box_last, text="※ 그 줄이 일지 부족 구간으로 표시되는 줄이면 일지 부족 색이 우선합니다. 노란색(이번 회차 표시) 줄은 그대로 둡니다.",
                  wraplength=430, justify="left", foreground="#444444").grid(row=2, column=0, columnspan=4, sticky="w", **pad)

        def sync_last():
            on = bool(last_var.get())
            cb_last.config(state="readonly" if on else "disabled")
            sw_last.config(bg=("#" + last_state["hex"]) if on else "#f0f0f0")

        def last_set_hex(h):
            last_state["hex"] = h
            last_color_var.set(last_label_for(h))
            cb_last.config(values=last_values())
            sync_last()

        def on_last_sel(event=None):
            sel = last_color_var.get()
            if sel == C.CUSTOM_PICK_LABEL:
                res = colorchooser.askcolor(color="#" + last_state["hex"], title="마지막 행 색상 선택", parent=win)
                h = str(res[1]).lstrip("#").upper() if res and res[1] else None
                if h and h == C.YELLOW_RGB:
                    messagebox.showwarning("색상 선택", "노란색은 이어쓰기의 '이번 회차 표시'와 겹쳐 사용할 수 없습니다.\n다른 색을 선택하세요.", parent=win)
                    h = None
                if h:
                    last_set_hex(h)
                else:
                    last_color_var.set(last_label_for(last_state["hex"]))
            else:
                for l, hh in C.LAST_ROW_COLOR_PRESETS:
                    if l == sel:
                        last_set_hex(hh)
                        break
                else:
                    last_color_var.set(last_label_for(last_state["hex"]))
        cb_last.bind("<<ComboboxSelected>>", on_last_sel)
        sync_last()

        box3 = sbox(tab3, text="사용할 항목  (V = 사용)")
        box3.pack(fill="x", padx=6, pady=(2, 6))
        excel_vars = {}
        for i, (name, text) in enumerate(self.EXCEL_OPTIONS):
            var = tk.BooleanVar(value=bool(self.excel_opts.get(name, True)))
            excel_vars[name] = var
            ttk.Checkbutton(box3, text=text, variable=var).grid(row=i, column=0, sticky="w", **pad)
        # [전체 선택] 단추: 누를 때마다 전체 선택 <-> 전체 해제 (일부만 선택된 상태에서는 먼저 전체 선택)
        btn_all = ttk.Button(box3, width=12)
        btn_all.grid(row=len(self.EXCEL_OPTIONS), column=0, sticky="w", **pad)

        def sync_all_btn(*_):
            btn_all.config(text="전체 해제" if all(v.get() for v in excel_vars.values()) else "전체 선택")

        def toggle_all_excel():
            on = not all(v.get() for v in excel_vars.values())
            for v in excel_vars.values():
                v.set(on)
            sync_all_btn()

        btn_all.config(command=toggle_all_excel)
        for v in excel_vars.values():
            v.trace_add("write", sync_all_btn)                  # 항목을 하나씩 바꿔도 단추 글자가 맞게 바뀐다
        sync_all_btn()
        ttk.Label(tab3, text="※ 열을 끄면 결과 엑셀에서 그 열이 빠집니다. '이어쓰기'는 기존 결과 파일과 열 구성이 같아야 하므로, "
                             "항목을 바꾼 뒤에는 [출력 방식]을 '새로 쓰기'로 하세요.",
                  wraplength=430, justify="left", foreground="#444444").pack(fill="x", padx=10, pady=(0, 8))

        # ===== 탭 3: 구역 제목 스타일 (프로그램 화면) =====
        tab2 = self._scroll_tab(nb, " 🎨 구역 제목 스타일 · 화면 ", ui_bg, scrollers)
        self._tab_header(tab2, C.TAB_SCREEN_BANNER, "구역 제목 스타일  ―  프로그램 화면",
                         "이 프로그램 창의 ① 경로 ~ ⑥ 옵션 구역 제목 모양을 정합니다. "
                         "확인을 누르면 바로 적용됩니다. (결과 엑셀에는 영향 없음)")
        st = self.title_style
        box_color = sbox(tab2, text="색상")
        box_font = sbox(tab2, text="글꼴")
        preview = tk.Label(box_color, text=" ③ 출력할 날짜 구간 ", padx=6, pady=2, anchor="w")      # 미리보기는 '현황 로그 창 색'처럼 이 상자 안쪽 맨 아래에 같은 폭으로
        preview.grid(row=2, column=0, columnspan=3, sticky="ew", padx=8, pady=6)

        def font_from_ui():
            t = size_var.get().strip()
            size = int(t) if t.isdigit() and C.TITLE_SIZE_MIN <= int(t) <= C.TITLE_SIZE_MAX else None
            return self._title_font(size=size, bold=bold_var.get(), use_style=False)

        def update_preview(*_):
            try:
                preview.config(bg="#" + bg_state["hex"], fg="#" + fg_state["hex"], font=font_from_ui())
            except Exception:
                pass

        def make_color_row(row, title, hex0, box=None, on_change=None):
            box = box or box_color
            on_change = on_change or update_preview
            state = {"hex": hex0}
            names = dict(C.TITLE_COLOR_PRESETS)

            def label_for(h):
                for l, hh in C.TITLE_COLOR_PRESETS:
                    if hh == h:
                        return l
                return f"사용자 지정 (#{h})"

            def values():
                vals = [l for l, _ in C.TITLE_COLOR_PRESETS]
                if state["hex"] not in names.values():
                    vals.append(label_for(state["hex"]))
                vals.append(C.CUSTOM_PICK_LABEL)
                return vals

            var = tk.StringVar(value=label_for(hex0))
            ttk.Label(box, text=title).grid(row=row, column=0, sticky="w", **pad)
            cb = ttk.Combobox(box, textvariable=var, values=values(), state="readonly", width=24)
            cb.grid(row=row, column=1, sticky="w", **pad)
            sw = tk.Label(box, width=4, relief="solid", borderwidth=1, bg="#" + hex0)
            sw.grid(row=row, column=2, **pad)

            def set_hex(h):
                state["hex"] = h
                var.set(label_for(h))
                cb.config(values=values())
                sw.config(bg="#" + h)
                on_change()

            def on_sel(event=None):
                sel = var.get()
                if sel == C.CUSTOM_PICK_LABEL:
                    res = colorchooser.askcolor(color="#" + state["hex"], title=title, parent=win)
                    if res and res[1]:
                        set_hex(str(res[1]).lstrip("#").upper())
                    else:
                        var.set(label_for(state["hex"]))
                elif sel in names:
                    set_hex(names[sel])
                else:
                    var.set(label_for(state["hex"]))

            cb.bind("<<ComboboxSelected>>", on_sel)
            state["set"] = set_hex
            return state

        fg_state = make_color_row(0, "글씨색", st["fg"])               # 글씨색이 위, 배경색이 아래 (키보드 이동 순서도 같게 글씨색을 먼저 만든다)
        bg_state = make_color_row(1, "배경색", st["bg"])

        size_var = tk.StringVar(value="기본" if st["size"] is None else str(st["size"]))
        ttk.Label(box_font, text="글씨 크기").grid(row=0, column=0, sticky="w", **pad)
        svalues = ["기본"] + [str(n) for n in range(C.TITLE_SIZE_MIN, C.TITLE_SIZE_MAX + 1)]
        cb_size = ttk.Combobox(box_font, textvariable=size_var, values=svalues, state="normal", width=10)
        cb_size.grid(row=0, column=1, sticky="w", **pad)
        cb_size.bind("<<ComboboxSelected>>", update_preview)
        cb_size.bind("<KeyRelease>", update_preview)
        ttk.Label(box_font, text="('기본' = 기본 글꼴 + 1)").grid(row=0, column=2, sticky="w")
        bold_var = tk.BooleanVar(value=bool(st["bold"]))
        ttk.Checkbutton(box_font, text="굵게", variable=bold_var, command=update_preview).grid(
            row=1, column=0, columnspan=2, sticky="w", **pad)
        update_preview()

        # (탭 3 계속) 맨 아래 현황 로그 창의 바탕색·글씨색
        box_log = sbox(tab2, text="현황 로그 창 색  (창 맨 아래 로그)")
        lst = self.log_style
        log_prev = tk.Label(box_log, text=" 읽는 중: 2026-11-27(5555).xlsx ", anchor="w", padx=6, pady=4)
        log_prev.grid(row=2, column=0, columnspan=3, sticky="ew", padx=8, pady=6)

        def update_log_preview():
            try:
                log_prev.config(bg="#" + log_bg_state["hex"], fg="#" + log_fg_state["hex"])
            except Exception:
                pass

        log_fg_state = make_color_row(0, "글씨색", lst["fg"], box_log, update_log_preview)         # 글씨색이 위, 배경색이 아래
        log_bg_state = make_color_row(1, "배경색", lst["bg"], box_log, update_log_preview)
        update_log_preview()

        # (탭 3 계속) 통합 출력 창 크기: 자동(기본 크기) / 직접 지정(가로·세로)
        box_size = sbox(tab2, text="통합 출력 창 크기")
        scr_w, scr_h = win.winfo_screenwidth(), win.winfo_screenheight()
        min_w, min_h = self.MIN_WIN
        cur_w, cur_h = self.root.winfo_width(), self.root.winfo_height()
        size_mode = tk.StringVar(value="manual" if self.win_size else "auto")
        size_w = tk.StringVar(value=str((self.win_size or (cur_w, cur_h))[0]))
        size_h = tk.StringVar(value=str((self.win_size or (cur_w, cur_h))[1]))
        ttk.Radiobutton(box_size, text=f"자동 (기본 {self.DEFAULT_WIN_SIZE[0]} x {self.DEFAULT_WIN_SIZE[1]}, 화면보다 크면 화면에 맞춤)",
                        variable=size_mode, value="auto").grid(row=0, column=0, columnspan=5, sticky="w", **pad)
        ttk.Radiobutton(box_size, text="직접 지정", variable=size_mode, value="manual").grid(row=1, column=0, sticky="w", **pad)
        ttk.Label(box_size, text="가로").grid(row=1, column=1, sticky="e")
        ttk.Spinbox(box_size, from_=min_w, to=scr_w, increment=20, width=6, textvariable=size_w, justify="center").grid(row=1, column=2, **pad)
        ttk.Label(box_size, text="세로").grid(row=1, column=3, sticky="e")
        ttk.Spinbox(box_size, from_=min_h, to=scr_h, increment=20, width=6, textvariable=size_h, justify="center").grid(row=1, column=4, **pad)

        def take_current_size():
            size_w.set(str(self.root.winfo_width()))
            size_h.set(str(self.root.winfo_height()))
            size_mode.set("manual")

        size_w.trace_add("write", lambda *_: size_mode.set("manual"))      # 숫자를 고치면 자동으로 '직접 지정'
        size_h.trace_add("write", lambda *_: size_mode.set("manual"))
        ttk.Button(box_size, text="현재 크기 가져오기", command=take_current_size).grid(row=2, column=0, columnspan=3, sticky="w", **pad)
        ttk.Label(box_size, text=f"(px · 가로 {min_w}~{scr_w}, 세로 {min_h}~{scr_h} · 확인을 누르면 바로 적용)",
                  foreground="#444444").grid(row=3, column=0, columnspan=5, sticky="w", **pad)

        # (탭 3 계속) 구역 테두리: ①~⑥ 구역 상자의 '기존 테두리 선' 하나의 색과 굵기. 기본 = 예전 모양(기존 색, 굵기 1).
        # 미리보기는 '현황 로그 창 색'처럼 이 상자 안쪽 맨 아래에 같은 폭으로 둔다.
        box_border = sbox(tab2, text="구역 테두리  (①~⑥ 구역 상자의 테두리 선 색·굵기)")
        border_none = "기본 (기존 색)"
        border_names = dict(C.TITLE_COLOR_PRESETS)
        wmax = self.BORDER_WIDTH_MAX
        border_state = {}
        border_prev = {}
        n_border = len(self.SECTION_BORDERS)
        ttk.Label(box_border, text="구역").grid(row=0, column=0, sticky="w", **pad)
        ttk.Label(box_border, text="선 색").grid(row=0, column=1, sticky="w", **pad)
        ttk.Label(box_border, text="굵기(px)").grid(row=0, column=3, sticky="w", **pad)
        border_area = tk.Frame(box_border)
        border_area.grid(row=n_border + 1, column=0, columnspan=4, sticky="ew", padx=8, pady=6)

        def default_ring():
            try:
                pal = _theme_palette()
                if pal:
                    return pal["edge"]
            except Exception:
                pass
            return "#D5DFE5"

        def border_width_of(st_):
            t_ = st_["wvar"].get().strip()
            return int(t_) if t_.isdigit() and 1 <= int(t_) <= wmax else None

        def update_border_preview(*_):
            for k_, lab_ in border_prev.items():
                st_ = border_state.get(k_)
                if not st_:
                    continue
                h_ = st_["hex"]
                col_ = ("#" + h_) if h_ else default_ring()
                w_ = border_width_of(st_) or 1
                lab_.config(highlightthickness=w_, highlightbackground=col_, highlightcolor=col_)

        def make_border_row(row, key, name):
            state = {"hex": self.border_colors.get(key)}

            def label_for(h):
                if not h:
                    return border_none
                for l_, hh in C.TITLE_COLOR_PRESETS:
                    if hh == h:
                        return l_
                return f"사용자 지정 (#{h})"

            def values():
                vals = [border_none] + [l_ for l_, _ in C.TITLE_COLOR_PRESETS]
                if state["hex"] and state["hex"] not in border_names.values():
                    vals.append(label_for(state["hex"]))
                vals.append(C.CUSTOM_PICK_LABEL)
                return vals

            var = tk.StringVar(value=label_for(state["hex"]))
            wvar = tk.StringVar(value=str(self.border_widths.get(key, 1)))
            state["wvar"] = wvar
            ttk.Label(box_border, text=name).grid(row=row, column=0, sticky="w", **pad)
            cb = ttk.Combobox(box_border, textvariable=var, values=values(), state="readonly", width=22)
            cb.grid(row=row, column=1, sticky="w", **pad)
            sw = tk.Label(box_border, width=4, relief="solid", borderwidth=1)
            sw.grid(row=row, column=2, **pad)
            ttk.Spinbox(box_border, from_=1, to=wmax, increment=1, width=4, textvariable=wvar, justify="center").grid(row=row, column=3, sticky="w", **pad)
            wvar.trace_add("write", update_border_preview)

            def set_hex(h):
                state["hex"] = h
                var.set(label_for(h))
                cb.config(values=values())
                sw.config(bg=("#" + h) if h else default_ring())
                update_border_preview()

            def on_sel(event=None):
                sel = var.get()
                if sel == C.CUSTOM_PICK_LABEL:
                    res = colorchooser.askcolor(color="#" + (state["hex"] or "808080"), title=f"{name} 테두리 색", parent=win)
                    if res and res[1]:
                        set_hex(str(res[1]).lstrip("#").upper())
                    else:
                        var.set(label_for(state["hex"]))
                elif sel == border_none:
                    set_hex(None)
                elif sel in border_names:
                    set_hex(border_names[sel])
                else:
                    var.set(label_for(state["hex"]))

            cb.bind("<<ComboboxSelected>>", on_sel)
            state["set"] = set_hex
            border_state[key] = state
            lab_ = tk.Label(border_area, text=name, padx=8, pady=4)
            lab_.pack(side="left", expand=True, fill="x", padx=2)
            border_prev[key] = lab_
            return state

        for i_, (key_, name_) in enumerate(self.SECTION_BORDERS):
            make_border_row(i_ + 1, key_, name_)
        for key_, st_ in border_state.items():
            st_["set"](st_["hex"])

        # (탭 3 계속) 연도 선택 목록의 범위: ③ 날짜 구간 · ④ 읽기 시작의 연도 콤보박스에 보이는 연도들
        box_years = sbox(tab2, text="연도 선택 목록  (③ 날짜 구간 · ④ 읽기 시작)")
        yvalues = [str(n) for n in range(C.YEAR_MIN, C.YEAR_MAX + 1)]
        yfrom_var = tk.StringVar(value=str(self.year_range[0]))
        yto_var = tk.StringVar(value=str(self.year_range[1]))
        ttk.Label(box_years, text="첫 연도").grid(row=0, column=0, sticky="w", **pad)
        ttk.Combobox(box_years, textvariable=yfrom_var, values=yvalues, state="normal", width=8).grid(row=0, column=1, sticky="w", **pad)
        ttk.Label(box_years, text="마지막 연도").grid(row=0, column=2, sticky="w", **pad)
        ttk.Combobox(box_years, textvariable=yto_var, values=yvalues, state="normal", width=8).grid(row=0, column=3, sticky="w", **pad)
        ttk.Label(box_years, text=f"선택 목록에 없는 연도도 직접 입력할 수 있습니다. ({C.YEAR_MIN}~{C.YEAR_MAX}, 확인을 누르면 바로 적용)",
                  foreground="#444444").grid(row=1, column=0, columnspan=4, sticky="w", **pad)

        # (탭 3 계속) 구역 상자 선 (세 탭 공통): 이 창의 모든 탭의 구역 상자 선의 색·굵기를 한 번에 정한다. [구역 테두리] 바로 위에 놓는다.
        wmax_c = self.BORDER_WIDTH_MAX
        cbox = sbox(tab2, "구역 상자 선  (이 창의 세 탭 공통)")
        cnames = dict(C.TITLE_COLOR_PRESETS)
        cnone = "기본 (기존 색)"
        cstate = {"hex": self.settings_border.get("color")}
        cw_var = tk.StringVar(value=str(self.settings_border.get("width", 1)))

        def c_label_for(h):
            if not h:
                return cnone
            for l_, hh in C.TITLE_COLOR_PRESETS:
                if hh == h:
                    return l_
            return f"사용자 지정 (#{h})"

        def c_values():
            vals = [cnone] + [l_ for l_, _ in C.TITLE_COLOR_PRESETS]
            if cstate["hex"] and cstate["hex"] not in cnames.values():
                vals.append(c_label_for(cstate["hex"]))
            vals.append(C.CUSTOM_PICK_LABEL)
            return vals

        def c_width():
            v_ = cw_var.get().strip()
            return int(v_) if v_.isdigit() and 1 <= int(v_) <= wmax_c else None

        def c_ring():
            try:
                pal = _theme_palette()
                if pal:
                    return pal["edge"]
            except Exception:
                pass
            return "#D5DFE5"

        def c_apply(*_):
            w_ = c_width()
            csw.config(bg=("#" + cstate["hex"]) if cstate["hex"] else c_ring())
            if w_ is None:
                return
            for b_ in boxes:
                try:
                    b_.set_border(cstate["hex"], w_)
                except Exception:
                    pass

        c_var = tk.StringVar(value=c_label_for(cstate["hex"]))
        ttk.Label(cbox, text="선 색").grid(row=0, column=0, sticky="w", **pad)
        c_cb = ttk.Combobox(cbox, textvariable=c_var, values=c_values(), state="readonly", width=22)
        c_cb.grid(row=0, column=1, sticky="w", **pad)
        csw = tk.Label(cbox, width=4, relief="solid", borderwidth=1)
        csw.grid(row=0, column=2, **pad)
        ttk.Label(cbox, text="굵기(px)").grid(row=0, column=3, sticky="e", **pad)
        ttk.Spinbox(cbox, from_=1, to=wmax_c, increment=1, width=4, textvariable=cw_var, justify="center").grid(row=0, column=4, sticky="w", **pad)

        def c_set_hex(h):
            cstate["hex"] = h
            c_var.set(c_label_for(h))
            c_cb.config(values=c_values())
            c_apply()

        def c_on_sel(event=None):
            sel = c_var.get()
            if sel == C.CUSTOM_PICK_LABEL:
                res = colorchooser.askcolor(color="#" + (cstate["hex"] or "808080"), title="구역 상자 선 색", parent=win)
                if res and res[1]:
                    c_set_hex(str(res[1]).lstrip("#").upper())
                else:
                    c_var.set(c_label_for(cstate["hex"]))
            elif sel == cnone:
                c_set_hex(None)
            elif sel in cnames:
                c_set_hex(cnames[sel])
            else:
                c_var.set(c_label_for(cstate["hex"]))

        c_cb.bind("<<ComboboxSelected>>", c_on_sel)
        cw_var.trace_add("write", c_apply)
        ttk.Button(cbox, text="기본값", width=7, command=lambda: (cw_var.set("1"), c_set_hex(None))).grid(row=0, column=5, sticky="w", **pad)
        ttk.Label(cbox, text="이 창의 세 탭(열 너비·엑셀 결과 / 엑셀 결과 항목 / 구역 제목 스타일·화면)에 있는 구역 상자의 선이 모두 바로 바뀝니다. "
                             "(①~⑥ 구역은 아래 [구역 테두리]에서 따로) 확인을 누르면 저장됩니다.",
                  wraplength=430, justify="left", foreground="#444444").grid(row=1, column=0, columnspan=6, sticky="w", **pad)
        c_apply()

        # 탭 안 구역 순서: 글꼴 -> 연도 선택 목록 -> 통합 출력 창 크기 -> 구역 상자 선(공통) -> 구역 테두리 -> 색상(미리보기 포함) -> 현황 로그 창 색
        box_font.pack(fill="x", padx=6, pady=(6, 2))
        box_years.pack(fill="x", padx=6, pady=2)
        box_size.pack(fill="x", padx=6, pady=2)
        cbox.pack(fill="x", padx=6, pady=2)
        box_border.pack(fill="x", padx=6, pady=2)
        box_color.pack(fill="x", padx=6, pady=2)
        box_log.pack(fill="x", padx=6, pady=(2, 6))

        # ===== 하단 버튼 =====
        tab_names = {0: "열 너비", 1: "엑셀 결과 항목", 2: "구역 제목 스타일"}

        def restore():
            idx = nb.index(nb.select())
            if idx == 0:
                for h, v in width_vars.items():
                    v.set(str(C.DEFAULT_FIXED_WIDTH_COLS[h]))
            elif idx == 1:
                for v in excel_vars.values():
                    v.set(True)
                mark_var.set(True)
                mark_set_hex(C.COLOR_PRESETS[0][1])
                last_var.set(True)
                last_set_hex(C.LAST_ROW_COLOR_PRESETS[0][1])
            else:
                d = C.DEFAULT_TITLE_STYLE
                bg_state["set"](d["bg"])
                fg_state["set"](d["fg"])
                size_var.set("기본" if d["size"] is None else str(d["size"]))
                bold_var.set(bool(d["bold"]))
                log_bg_state["set"](self.DEFAULT_LOG_STYLE["bg"])
                log_fg_state["set"](self.DEFAULT_LOG_STYLE["fg"])
                size_mode.set("auto")
                for st_ in border_state.values():
                    st_["set"](None)
                    st_["wvar"].set("1")
                yfrom_var.set(str(settings.REPORT_YEAR_FROM))
                yto_var.set(str(settings.REPORT_YEAR_TO))
                update_preview()

        def apply():
            new_w = {}
            for h, v in width_vars.items():
                t = v.get().strip()
                if not t.isdigit() or not (C.COL_WIDTH_MIN <= int(t) <= C.COL_WIDTH_MAX):
                    nb.select(tab1._page)
                    messagebox.showerror(
                        "설정 (열 너비)", f"'{h}' 너비는 {C.COL_WIDTH_MIN}~{C.COL_WIDTH_MAX} 사이 숫자로 입력하세요.",
                        parent=win)
                    return
                new_w[h] = int(t)
            t = size_var.get().strip()
            if t in ("", "기본"):
                new_size = None
            elif t.isdigit() and C.TITLE_SIZE_MIN <= int(t) <= C.TITLE_SIZE_MAX:
                new_size = int(t)
            else:
                nb.select(tab2._page)
                messagebox.showerror(
                    "설정 (구역 제목 스타일)",
                    f"글씨 크기는 '기본' 또는 {C.TITLE_SIZE_MIN}~{C.TITLE_SIZE_MAX} 사이 숫자로 입력하세요.",
                    parent=win)
                return
            new_win = None
            if size_mode.get() == "manual":
                ws, hs = size_w.get().strip(), size_h.get().strip()
                if not (ws.isdigit() and hs.isdigit() and min_w <= int(ws) <= scr_w and min_h <= int(hs) <= scr_h):
                    nb.select(tab2._page)
                    messagebox.showerror(
                        "설정 (통합 출력 창 크기)", f"창 크기는 가로 {min_w}~{scr_w}, 세로 {min_h}~{scr_h} 사이 숫자로 입력하세요.",
                        parent=win)
                    return
                new_win = (int(ws), int(hs))
            new_widths = {}
            for k_, st_ in border_state.items():
                w_ = border_width_of(st_)
                if w_ is None:
                    nb.select(tab2._page)
                    messagebox.showerror("설정 (구역 테두리)", f"테두리 굵기는 1~{wmax} 사이 숫자로 입력하세요. ({dict(self.SECTION_BORDERS)[k_]})", parent=win)
                    return
                if w_ != 1:
                    new_widths[k_] = w_
            if c_width() is None:
                nb.select(tab2._page)
                messagebox.showerror("설정 (구역 상자 선)", f"구역 상자 선 굵기는 1~{wmax_c} 사이 숫자로 입력하세요.", parent=win)
                return
            ya, yb = yfrom_var.get().strip(), yto_var.get().strip()
            if not (ya.isdigit() and yb.isdigit() and C.YEAR_MIN <= int(ya) <= int(yb) <= C.YEAR_MAX):
                nb.select(tab2._page)
                messagebox.showerror(
                    "설정 (연도 선택 목록)", f"연도 목록은 {C.YEAR_MIN}~{C.YEAR_MAX} 사이에서 '첫 연도 ≤ 마지막 연도'로 입력하세요.",
                    parent=win)
                return
            self.col_widths = new_w
            self.apply_year_range(ya, yb)
            self.excel_opts = {name: bool(v.get()) for name, v in excel_vars.items()}
            self.v_mark.set(bool(mark_var.get()))
            self.set_mark_color(mark_state["hex"])
            self.v_last.set(bool(last_var.get()))
            self.last_hex = last_state["hex"]
            self.title_style = {"bg": bg_state["hex"], "fg": fg_state["hex"],
                                "size": new_size, "bold": bool(bold_var.get())}
            self.border_colors = {k_: st_["hex"] for k_, st_ in border_state.items() if st_["hex"]}
            self.border_widths = new_widths
            self.apply_title_style()                      # (끝에서 구역 테두리도 함께 적용)
            self.log_style = {"bg": log_bg_state["hex"], "fg": log_fg_state["hex"]}
            self.apply_log_style()
            self.settings_border = {"color": cstate["hex"], "width": c_width()}
            self.win_size = new_win
            self.apply_win_size()
            self.on_save(silent=True)
            self.lbl_status.config(text="설정을 저장했습니다. (열 너비·엑셀 결과 항목·일지 부족 구간 색: 다음 실행부터 / 구역 제목 스타일·구역 테두리·로그 창 색·창 크기·연도 목록: 즉시 적용)")
            win.destroy()

        btn_restore = ttk.Button(bf, text="기본값 복원 (열 너비)", command=restore)
        btn_restore.pack(side="left", padx=4)
        ttk.Button(bf, text="취소", command=win.destroy).pack(side="right", padx=4)
        ttk.Button(bf, text="확인", command=apply).pack(side="right", padx=4)

        def on_tab_changed(event=None):
            btn_restore.config(text=f"기본값 복원 ({tab_names.get(nb.index(nb.select()), '')})")
        nb.bind("<<NotebookTabChanged>>", on_tab_changed)

        # ----- 창 크기·스크롤 -----
        for t_ in (tab1, tab2, tab3):                          # 탭 칸의 필요한 크기로 창의 기본 크기와 최소 크기를 정한다
            t_.update_idletasks()
        inner_w = max(t_.winfo_reqwidth() for t_ in (tab1, tab2, tab3))
        inner_h = max(t_.winfo_reqheight() for t_ in (tab1, tab2, tab3))
        for t_ in (tab1, tab2, tab3):
            t_._canvas.configure(width=inner_w, height=1)
        win.update_idletasks()
        req_w, base_h = win.winfo_reqwidth(), win.winfo_reqheight() - 1          # 탭 칸을 뺀 나머지(탭 줄·단추 줄)의 높이
        sc_w, sc_h = win.winfo_screenwidth(), win.winfo_screenheight()
        smin_w, smin_h = req_w, base_h + 160
        w0, h0 = req_w, min(base_h + inner_h, sc_h - 160)
        if self.settings_win_size:
            w0, h0 = self.settings_win_size
        w0, h0 = max(smin_w, min(w0, sc_w - 40)), max(smin_h, min(h0, sc_h - 80))
        win.minsize(smin_w, smin_h)
        win.geometry(f"{w0}x{h0}")
        win.update_idletasks()
        _center_on_parent(win, self.root)      # [통합 출력] 창의 정중앙 + 제목줄 색(검은 바탕) — 다른 창과 같은 방식
        win.grab_set()
        _schedule_fade_in(win)                 # 자리를 잡은 뒤 서서히 보이게 한다

        def restyle():                          # 창이 화면에 뜬 뒤 제목줄 색을 한 번 더 맞춘다
            try:
                _style_titlebar(win)
            except Exception:
                pass
        win.after(150, restyle)

        def on_wheel(e):                                       # 마우스 휠: 지금 보이는 탭을 스크롤 (목록·숫자 칸 위에서도 값이 바뀌지 않고 스크롤)
            cv_ = scrollers.get(str(nb.select()))
            if cv_ is not None:
                lo, hi = cv_.yview()
                if lo > 0.0 or hi < 1.0:
                    d = getattr(e, "delta", 0)
                    step = (-1 if d > 0 else 1) if d else (-1 if getattr(e, "num", 0) == 4 else 1)
                    cv_.yview_scroll(step * 2, "units")
            return "break"

        win.bind("<MouseWheel>", on_wheel, add="+")
        win.bind("<Button-4>", on_wheel, add="+")
        win.bind("<Button-5>", on_wheel, add="+")
        for w_ in self._iter_widgets(win):
            if w_.winfo_class() in ("TCombobox", "TSpinbox", "Spinbox"):
                w_.bind("<MouseWheel>", on_wheel)

        size_info = {"first": (w0, h0), "last": None, "armed": False}
        win.after(800, lambda: size_info.update(armed=True))   # 처음 자리를 잡는 동안의 크기 변화는 사용자가 바꾼 것으로 치지 않는다

        def on_cfg(e):
            if e.widget is win and size_info["armed"]:
                size_info["last"] = (win.winfo_width(), win.winfo_height())
        win.bind("<Configure>", on_cfg, add="+")

        def on_destroy(e):
            if e.widget is not win:
                return
            sz = size_info["last"]
            if sz and sz != size_info["first"] and sz != self.settings_win_size:
                self.remember_settings_size(sz)                # 조절한 창 크기를 다음에도 쓰도록 저장
            self.root.after(60, self._regrab)
        win.bind("<Destroy>", on_destroy)

