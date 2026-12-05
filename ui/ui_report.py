# -*- coding: utf-8 -*-
"""통합 출력 창. 오른쪽 단추: 설정 / 설정 저장 / 닫기. 읽기·출력 규칙은 core/logsheet_*.py."""
import os
import queue
import re
import subprocess
import sys
import threading
import traceback
import settings
import logsheet_config as C
from report_control import ReportControl, ReportCancelled
from specs import BTN_DEFAULT_BG, BTN_DEFAULT_FG
from logsheet_config import BOOL_OPTIONS as C_BOOL_OPTIONS, EXCEL_OPTIONS as C_EXCEL_OPTIONS, MODE_LABELS as C_MODE_LABELS, SEP_LABELS as C_SEP_LABELS
from storage import _load_report, _save_report
from ui_report_settings import ReportSettingsMixin
from winutil import _center_on_parent, _hide_until_ready, _monitor_work_area, _outer_box, _schedule_fade_in, _style_titlebar, _theme_palette
from logsheet_run import apply_options, color_from_label, preview_output_path, run_report
from logsheet_util import describe_range, get_output_path, locked_message, output_lock_status
try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, colorchooser
    from tkinter import font as tkfont
    from tkinter.scrolledtext import ScrolledText
    HAS_TK = True
except ImportError:
    HAS_TK = False

_BTN_STYLES = {}          # 색을 바꾼 단추의 ttk 모양: {(배경색, 글자색): 모양 이름}. 프로그램이 실행되는 동안 계속 쓴다 (통합 출력 창을 다시 열어도 같은 이름을 다시 만들지 않는다)
_BTN_IMGS = []            # 단추 그림(사라지지 않게 붙들어 둔다)

if HAS_TK:
    class _BorderedSection(tk.Frame):
        """구역 상자. 예전 ttk.LabelFrame 과 똑같이 '상자 하나 + 윗줄에 걸친 제목'이고, 그 테두리 선 하나의 색과 굵기를 바꿀 수 있다.
        (ttk.LabelFrame 은 윈도우 기본 모양에서 테두리 색·굵기를 바꿀 수 없어, 같은 모양을 직접 그린다. 선을 하나 더 두르지 않는다)
        구성: 바깥 틀(outer) > 테두리 선(ring: 선 하나) > 안쪽 칸(이 객체: 항목을 놓는 곳). 제목 라벨은 바깥 틀 위에 얹어 선에 걸친다.
        pack/grid/place 는 바깥 틀로 보내서, 불러 쓰는 쪽은 예전 ttk.LabelFrame 처럼 그대로 쓴다."""
        DEFAULT_RGB = "D5DFE5"                  # 예전 구역 상자(윈도우 기본 모양)의 테두리 색

        def __init__(self, parent):
            self._outer = tk.Frame(parent, bd=0, highlightthickness=0)
            self._ring = tk.Frame(self._outer, bd=0, highlightthickness=1)
            tk.Frame.__init__(self, self._ring, bd=0, highlightthickness=0)
            self._label = None
            self._rgb, self._width = None, 1
            self.set_border(None, 1)
            self.relayout()

        @property
        def outer(self):
            """바깥 틀. 제목 라벨은 이 틀 위에 만든다."""
            return self._outer

        def attach_title(self, label):
            """제목 라벨을 선 위쪽(선이 라벨 가운데를 지나가게)에 얹는다."""
            self._label = label
            label.place(x=12, y=0)
            self.relayout()

        def relayout(self):
            """제목 라벨 높이에 맞춰 선·안쪽 칸의 위치를 다시 잡는다. (제목 글꼴 크기가 바뀐 뒤에도 부른다)"""
            h = self._label.winfo_reqheight() if self._label is not None else 0
            self._ring.pack_configure(fill="both", expand=True, pady=(h // 2, 0))
            tk.Frame.pack_configure(self, fill="both", expand=True, padx=4, pady=(h - h // 2 + 2, 4))
            if self._label is not None:
                self._label.lift()

        def set_bg(self, bg):
            """상자 바탕색(안쪽·선 바깥쪽·제목 라벨)을 모두 bg 로 맞춘다. (탭처럼 바탕이 회색이 아닐 수 있는 곳에 놓을 때)"""
            for w in (self._outer, self._ring, self):
                try:
                    w.configure(bg=bg)
                except Exception:
                    pass
            if self._label is not None:
                try:
                    self._label.configure(bg=bg)
                except Exception:
                    pass

        def set_border(self, rgb, width=None):
            """테두리 선의 색(RRGGBB, None 이면 기존 색)과 굵기(px)를 정한다."""
            self._rgb = rgb
            if width is not None:
                self._width = max(1, int(width))
            color = "#" + (rgb or self._default_rgb())
            self._ring.configure(highlightthickness=self._width, highlightbackground=color, highlightcolor=color)

        @staticmethod
        def _default_rgb():
            """색을 정하지 않은 구역의 선 색: 기본은 예전 모양과 같은 색, 다크 모드/창 색을 쓰면 그 '테두리·구분선 색'."""
            try:
                pal = _theme_palette()
                if pal:
                    return pal["edge"].lstrip("#")
            except Exception:
                pass
            return _BorderedSection.DEFAULT_RGB

        def pack_configure(self, cnf={}, **kw):
            return self._outer.pack_configure(cnf, **kw)
        pack = pack_configure

        def grid_configure(self, cnf={}, **kw):
            return self._outer.grid_configure(cnf, **kw)
        grid = grid_configure

        def place_configure(self, cnf={}, **kw):
            return self._outer.place_configure(cnf, **kw)
        place = place_configure

        def pack_forget(self):
            self._outer.pack_forget()

        def grid_forget(self):
            self._outer.grid_forget()

        def grid_remove(self):
            self._outer.grid_remove()

        def place_forget(self):
            self._outer.place_forget()

        def pack_info(self):
            return self._outer.pack_info()

        def grid_info(self):
            return self._outer.grid_info()

        def destroy(self):
            outer = self._outer
            tk.Frame.destroy(self)
            outer.destroy()


def _place_dialog(win, parent, w, h):
    """win 을 parent(메인 화면)의 정중앙에 놓는다. 제목줄·테두리까지 포함한 바깥 크기로 가운데를 계산하고, 메인 화면이 있는 모니터 안에 들어오게 한다."""
    win.update_idletasks()
    try:
        parent.update_idletasks()
    except Exception:
        pass
    try:
        _style_titlebar(win)
    except Exception:
        pass
    try:
        px, py, pw, ph = _outer_box(parent)
        area = _monitor_work_area(px + pw // 2, py + ph // 2)
    except Exception:
        px, py, pw, ph, area = 0, 0, win.winfo_screenwidth(), win.winfo_screenheight(), None
    if not area:
        area = (0, 0, win.winfo_screenwidth(), win.winfo_screenheight())
    try:                                                          # 테두리·제목줄 두께 (메인 화면과 같다고 보고 바깥 크기를 계산)
        bx = max(parent.winfo_rootx() - parent.winfo_x(), 0) if parent.winfo_ismapped() else 0
        ty = max(parent.winfo_rooty() - parent.winfo_y(), 0) if parent.winfo_ismapped() else 0
    except Exception:
        bx = ty = 0
    w, h = min(w, area[2] - area[0] - 20 - 2 * bx), min(h, area[3] - area[1] - 60 - ty - bx)
    ow, oh = w + 2 * bx, h + ty + bx                              # 창의 바깥 크기
    x = max(area[0], min(px + (pw - ow) // 2, area[2] - ow))
    y = max(area[1], min(py + (ph - oh) // 2, area[3] - oh))
    win.geometry(f"{w}x{h}+{x}+{y}")


def _recenter_on_parent(win, parent):
    """통합 출력 창을 메인 화면의 정중앙으로 옮긴다. (크기는 그대로, 위치만)
    _place_dialog 는 창이 뜨기 전에 메인 화면의 테두리·제목줄 두께로 어림해서 놓는다. 이 함수는 창이 실제로 화면에 뜬 뒤
    두 창의 실제 바깥 크기로 다시 계산해서 어긋남이 있으면 바로잡는다. 메인 화면이 가려져 있으면 하지 않는다.
    창이 모니터보다 커서 가운데에 놓으면 화면 밖으로 나가는 경우에만 화면 안으로 당긴다. 옮겼으면 True."""
    try:
        if not (win.winfo_ismapped() and parent.winfo_ismapped()) or str(parent.state()) in ("iconic", "withdrawn"):
            return False
        win.update_idletasks()
        px, py, pw, ph = _outer_box(parent)
        ox, oy, ow, oh = _outer_box(win)
        area = _monitor_work_area(px + pw // 2, py + ph // 2) or (0, 0, win.winfo_screenwidth(), win.winfo_screenheight())
        nx = max(area[0], min(px + (pw - ow) // 2, area[2] - ow))
        ny = max(area[1], min(py + (ph - oh) // 2, area[3] - oh))
        if abs(nx - ox) > 1 or abs(ny - oy) > 1:
            win.geometry(f"+{nx}+{ny}")
            return True
    except Exception:
        pass
    return False


class ReportDialog(ReportSettingsMixin):
    YEARS = [str(y) for y in range(settings.REPORT_YEAR_FROM, settings.REPORT_YEAR_TO + 1)]     # 연도 목록의 기본값 (실제 목록은 year_values(): 설정 > [구역 제목 스타일 · 화면] 탭)
    # 화면 문구 <-> 내부 값은 logsheet_config 의 것을 그대로 쓴다 (콘솔 실행과 같은 표)
    MODE_LABELS = C_MODE_LABELS
    SEP_LABELS = C_SEP_LABELS
    BOOL_OPTIONS = C_BOOL_OPTIONS
    EXCEL_OPTIONS = C_EXCEL_OPTIONS
    # 클릭해도 포커스(커서)를 유지하는 위젯 종류 (입력/선택용 위젯)
    KEEP_FOCUS_CLASSES = {"TEntry", "Entry", "TCombobox", "Text", "Listbox", "TSpinbox", "Spinbox"}
    ENTRY_CLASSES = {"TEntry", "Entry", "TCombobox", "TSpinbox", "Spinbox"}
    DEFAULT_LOG_STYLE = {"bg": "000000", "fg": "FFFFFF"}      # 맨 아래 현황 로그 창: 검정 바탕 + 흰 글씨 (설정 > [구역 제목 스타일 · 화면] 탭에서 변경)
    DEFAULT_WIN_SIZE = (1140, 920)                            # 통합 출력 창 기본 크기 (설정 > [구역 제목 스타일 · 화면] 탭 > 통합 출력 창 크기 에서 직접 지정 가능)
    MIN_WIN = (900, 600)                                      # 창 최소 크기 (build() 의 minsize 와 같다)
    # 구역 상자마다 테두리 선 색·굵기를 따로 정한다 (설정 > [구역 제목 스타일 · 화면] 탭 > 구역 테두리). (저장 이름, 화면에 보일 이름)
    SECTION_BORDERS = [("path", "① 경로"), ("vehicle", "② 출력할 차량"), ("dates", "③ 출력할 날짜 구간"),
                       ("start", "④ 읽기 시작"), ("mode", "⑤ 출력 방식"), ("options", "⑥ 옵션")]
    SECTION_KEY_BY_NUM = {"①": "path", "②": "vehicle", "③": "dates", "④": "start", "⑤": "mode", "⑥": "options"}
    BORDER_WIDTH_MAX = 8                                      # 테두리 굵기 범위 1~8 (기본 1)

    def __init__(self, parent, cars=None):
        self.parent = parent
        # 전체 차량 목록: 메인 화면의 [처리 차량]과 같은 목록 (운행거리 엑셀의 차량, 자동). 읽지 못했으면 설정의 예비 목록을 쓴다.
        self.cars = sorted(cars) if cars else sorted(settings.REPORT_VEHICLE_NUMBERS)
        self.cars_note = ("차량 목록은 운행거리 엑셀에서 자동으로 불러옵니다. (메인 화면 [처리 차량]과 같은 목록)" if cars
                          else "운행거리 엑셀에서 차량을 읽지 못해 설정의 예비 차량 목록을 씁니다. ([경로 입력] 확인)")
        self.year_range = [settings.REPORT_YEAR_FROM, settings.REPORT_YEAR_TO]     # 연도 선택 목록의 범위 (설정 > [구역 제목 스타일 · 화면] 탭)
        self.year_boxes = []                                                       # 연도 콤보박스들 (범위를 바꾸면 목록을 바로 바꾼다)
        self.root = tk.Toplevel(parent)
        _hide_until_ready(self.root)
        C.reset_paths_to_default()        # 앱 [경로 입력]에서 바꾼 일지 폴더/로그 폴더를 따라가는 기본 경로 (저장된 값이 있으면 아래 load_settings 가 덮어씀)
        self.q = queue.Queue()
        self.running = False
        self.control = None
        self._close_when_done = False
        self.last_output = None
        self.veh_vars = {}
        self.col_widths = dict(C.FIXED_WIDTH_COLS)
        self.title_style = dict(C.DEFAULT_TITLE_STYLE)
        self.log_style = dict(self.DEFAULT_LOG_STYLE)
        self.border_colors = {}                                                    # {구역 저장 이름: 'RRGGBB'}  없는 구역은 기본 색(기존 테두리 색)
        self.border_widths = {}                                                    # {구역 저장 이름: 굵기(px)}  없는 구역은 1
        self._sections = {}                                                        # {구역 저장 이름: 구역 상자}
        self.win_size = None                                                       # None = 자동(기본 크기), (가로, 세로) = 직접 지정
        self.settings_win_size = None                                              # [설정] 창 크기: None = 내용에 맞춘 기본 크기, (가로, 세로) = 마지막으로 직접 조절한 크기
        self.settings_border = {"color": None, "width": 1}                         # [설정] 창의 구역 상자들(세 탭 모두)에 쓰는 공통 선 색(RRGGBB, None = 기본)·굵기(px)
        self.opt_widgets = []     # ⑥ 옵션 잠금 대상 위젯
        self._title_labels = []   # 구역 제목 라벨(참조 유지)

        sep_default = self.SEP_LABELS.get(C.JOIN_SEP, self.SEP_LABELS["; "])
        self.v_target = tk.StringVar(value=C.TARGET_PATH)
        self.v_output = tk.StringVar(value=C.OUTPUT_PATH)
        self.v_mode = tk.StringVar(value=self.MODE_LABELS.get(C.OUTPUT_MODE, self.MODE_LABELS["fresh"]))
        # 읽기 시작: 값이 없으면 '전체'가 아니라 빈칸
        self.v_start_year = tk.StringVar(value=str(C.START_YEAR) if C.START_YEAR else "")
        self.v_start_month = tk.StringVar(value=str(C.START_MONTH) if C.START_MONTH else "")
        self.v_start_day = tk.StringVar(value=str(C.START_DAY) if C.START_DAY else "")
        self.v_datecell = tk.StringVar(value=C.DATE_CELL)
        self.v_sep = tk.StringVar(value=sep_default)
        self.v_all = tk.BooleanVar(value=True)
        self.v_lock = tk.BooleanVar(value=False)
        self.v_from = [tk.StringVar(value="") for _ in range(3)]
        self.v_to = [tk.StringVar(value="") for _ in range(3)]
        self.bool_vars = {name: tk.BooleanVar(value=bool(getattr(C, name)))
                          for name, _ in self.BOOL_OPTIONS}

        # 일지 부족 구간 색상 (콤보박스 항목 이름으로 관리)
        self.custom_hex = None
        self.v_mark = tk.BooleanVar(value=bool(C.MARK_INCOMPLETE))          # 일지 부족 구간에 색을 칠할지 (설정 > [엑셀 결과 항목] 탭의 V)
        color_label = next((lab for lab, h in C.COLOR_PRESETS if h == C.INCOMPLETE_RGB), None)
        if color_label is None:
            self.custom_hex = C.INCOMPLETE_RGB
            color_label = self._custom_label()
        self.v_color = tk.StringVar(value=color_label)
        self.v_last = tk.BooleanVar(value=bool(C.MARK_LAST_ROW))                     # 마지막 행 색 표시 사용 (설정 > [엑셀 결과 항목] 탭)
        self.last_hex = C.LAST_ROW_RGB                                               # 마지막 행 색 (RRGGBB)
        self.excel_opts = {name: bool(getattr(C, name)) for name, _lab in self.EXCEL_OPTIONS}      # 설정 > [엑셀 결과 항목] 탭

        self.load_settings()
        self.build()
        self.rebuild_veh_checks(self.cars, {})
        self._restore_vehicle_selection()
        self._apply_lock()
        self.root.bind("<Button-1>", self._on_click_anywhere, add="+")
        self._clear_focus()
        _place_dialog(self.root, parent, *(self.win_size or self.DEFAULT_WIN_SIZE))
        self.root.attributes("-topmost", bool(getattr(settings, "MAIN_ALWAYS_ON_TOP", True)))
        self.root.grab_set()
        self.root.bind("<Escape>", lambda ev: self.on_close() if ev.widget is self.root else None)
        _recenter_on_parent(self.root, parent)                      # 창이 뜨기 전(투명 상태)에 실제 크기로 정중앙 확인
        _schedule_fade_in(self.root)
        self.root.after(150, self._restyle_titlebar)

    # ---------- 구역 제목 (큰 굵은 글씨 + 엷은 회색 배경) ----------
    def _title_font(self, size=None, bold=None, use_style=True):
        """구역 제목 글꼴. 기본은 기본 글꼴보다 1단계 큰 굵은 글꼴, 설정에서 크기/굵기 변경 가능."""
        st = self.title_style if use_style else {}
        if size is None:
            size = st.get("size")
        if bold is None:
            bold = st.get("bold", True)
        weight = "bold" if bold else "normal"
        try:
            base = tkfont.nametofont("TkDefaultFont").actual()
            family, bsize = base["family"], int(base["size"])
            if size is None:
                size = bsize + 1 if bsize > 0 else bsize - 1   # 음수는 픽셀 단위
            return (family, size, weight)
        except Exception:
            return ("Malgun Gothic", size or 10, weight)

    def apply_title_style(self):
        """현재 title_style을 모든 구역 제목에 즉시 적용한다."""
        st = self.title_style
        for lab in self._title_labels:
            try:
                lab.config(bg="#" + st["bg"], fg="#" + st["fg"], font=self._title_font())
            except Exception:
                pass
        self.apply_border_colors()                                      # 제목 글꼴 크기가 바뀌면 선이 제목 가운데를 지나도록 배치를 다시 잡는다

    def apply_log_style(self):
        """현황 로그 창의 바탕색·글씨색(·커서색)을 self.log_style 대로 바꾼다."""
        st = self.log_style
        try:
            self.log.config(bg="#" + st["bg"], fg="#" + st["fg"], insertbackground="#" + st["fg"])
        except Exception:
            pass

    def apply_win_size(self):
        """self.win_size(없으면 기본 크기)로 통합 출력 창 크기를 바꾼다. 위치는 유지하되 모니터 작업 영역 밖으로 나가지 않게 한다."""
        w, h = self.win_size or self.DEFAULT_WIN_SIZE
        try:
            px, py, pw, ph = _outer_box(self.root)
            area = _monitor_work_area(px + pw // 2, py + ph // 2)
        except Exception:
            px, py, pw, ph, area = self.root.winfo_x(), self.root.winfo_y(), 0, 0, None
        if not area:
            area = (0, 0, self.root.winfo_screenwidth(), self.root.winfo_screenheight())
        w, h = min(w, area[2] - area[0] - 20), min(h, area[3] - area[1] - 60)
        x, y = max(area[0], min(px, area[2] - w)), max(area[1], min(py, area[3] - h))
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def _restyle_titlebar(self):
        """제목줄(창을 잡고 옮기는 부분)을 다른 창과 같은 검은 바탕으로 다시 맞춘다. (창이 화면에 뜬 뒤 한 번 더)"""
        try:
            _style_titlebar(self.root)
        except Exception:
            pass
        try:                                                      # 제목줄을 바꾼 뒤 창 바깥 크기가 달라졌을 수 있으니 한 번 더 정중앙 확인
            _recenter_on_parent(self.root, self.root.master)
        except Exception:
            pass

    def _info_dialog(self, title, msg):
        """안내 창. 운영체제 기본 메시지 상자는 제목줄 색을 바꿀 수 없어서, 다른 창과 같은 제목줄(검은 바탕)을 쓰는 창으로 직접 만든다."""
        dlg = tk.Toplevel(self.root)
        _hide_until_ready(dlg)
        dlg.title(title)
        dlg.transient(self.root)
        dlg.resizable(False, False)
        body = ttk.Frame(dlg, padding=(20, 18, 20, 8))
        body.pack(fill="both", expand=True)
        ttk.Label(body, text=msg, justify="left", wraplength=460).pack(anchor="w")
        bar = ttk.Frame(dlg, padding=(10, 0, 10, 12))
        bar.pack(fill="x")
        btn = ttk.Button(bar, text="확인", width=10, command=dlg.destroy)
        btn.pack(side="right", padx=6)
        dlg.bind("<Return>", lambda ev: dlg.destroy())
        dlg.bind("<Escape>", lambda ev: dlg.destroy())
        _center_on_parent(dlg, self.root)
        dlg.grab_set()
        btn.focus_set()
        _schedule_fade_in(dlg)

        def restyle():
            try:
                _style_titlebar(dlg)
            except Exception:
                pass
        dlg.after(150, restyle)
        self.root.wait_window(dlg)
        self._regrab()

    def _section(self, parent, text):
        """제목이 크고 굵고 엷은 회색 배경인 구역 상자를 만든다. 구역마다 테두리 선의 색·굵기를 정할 수 있다(border_colors / border_widths)."""
        frame = _BorderedSection(parent)
        lab = tk.Label(frame.outer, text=f" {text} ", font=self._title_font(),
                       bg="#" + self.title_style["bg"], fg="#" + self.title_style["fg"],
                       padx=6, pady=2)
        self._title_labels.append(lab)
        frame.attach_title(lab)
        key = self.SECTION_KEY_BY_NUM.get(text[:1])
        if key:
            self._sections[key] = frame
            frame.set_border(self.border_colors.get(key), self.border_widths.get(key, 1))
        return frame

    def _plain_box(self, parent, text, bg=None):
        """제목만 있는 일반 구역 상자(설정 창의 글꼴·색상 등). 선의 색·굵기는 settings_border(공통 설정 하나)를 따른다.
        ttk.LabelFrame(parent, text=...) 대신 쓰며, 선 모양은 ①~⑥ 구역 상자와 같다(제목 뒤로 선이 지나가고 제목 칸이 선을 가림)."""
        frame = _BorderedSection(parent)
        lab = tk.Label(frame.outer, text=f" {text} ", padx=2)
        frame.attach_title(lab)
        if bg:
            frame.set_bg(bg)
        frame.set_border(self.settings_border.get("color"), self.settings_border.get("width", 1))
        return frame

    def remember_settings_size(self, size):
        """[설정] 창을 닫을 때, 사용자가 조절한 창 크기를 기억해 설정 파일에 저장한다."""
        try:
            self.settings_win_size = (int(size[0]), int(size[1]))
            if self.root.winfo_exists():
                _save_report(self._snapshot())
        except Exception:
            pass

    def apply_border_colors(self):
        """현재 border_colors / border_widths 를 모든 구역 상자의 테두리 선에 즉시 적용한다. (제목 크기가 바뀐 경우를 위해 배치도 다시 잡는다)"""
        for key, frame in self._sections.items():
            try:
                frame.set_border(self.border_colors.get(key), self.border_widths.get(key, 1))
                frame.relayout()
            except Exception:
                pass

    # ---------- 단추 색상 ----------
    BTN_ELEM_PAD = 3          # 색을 바꾼 단추: 둥근 테두리 그림 안쪽 여백(px). 윈도우 기본 단추와 크기를 맞추는 값 (단추가 더 크면 줄이고, 더 작으면 늘린다)
    BTN_TEXT_PAD = 1          # 색을 바꾼 단추: 글자 둘레 여백(px). 윈도우 기본 ttk 단추의 기본값(1)과 같다

    @staticmethod
    def _shade_hex(hexv, amount=0.12):
        """밝은 색은 조금 어둡게, 어두운 색은 조금 밝게 (눌렀을 때·마우스를 올렸을 때의 색)."""
        h = hexv.lstrip("#")
        r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
        k = -amount if (0.299 * r + 0.587 * g + 0.114 * b) > 128 else amount
        f = (lambda c: max(0, min(255, int(round(c + (255 - c) * k if k > 0 else c * (1 + k))))))
        return "#%02X%02X%02X" % (f(r), f(g), f(b))

    @staticmethod
    def _mix_hex(c1, c2, t):
        """c1 과 c2 를 t(0~1) 비율로 섞은 색."""
        a, b = c1.lstrip("#"), c2.lstrip("#")
        v = [int(round(int(a[i:i + 2], 16) * (1 - t) + int(b[i:i + 2], 16) * t)) for i in (0, 2, 4)]
        return "#%02X%02X%02X" % tuple(v)

    def _round_img(self, fill, edge, size=24, r=5):
        """모서리가 둥근 단추 그림(바탕 fill, 테두리 edge). 가운데는 늘어나고 모서리는 그대로 쓰인다."""
        img = tk.PhotoImage(master=self.root, width=size, height=size)

        def inside(x, y, lo, hi, rr):
            if x < lo or x > hi or y < lo or y > hi:
                return False
            dx, dy = min(x - lo, hi - x), min(y - lo, hi - y)
            if dx >= rr or dy >= rr:
                return True
            return (rr - dx - 0.5) ** 2 + (rr - dy - 0.5) ** 2 <= rr * rr
        for y in range(size):
            for x in range(size):
                if inside(x, y, 0, size - 1, r):
                    img.put(fill if inside(x, y, 1, size - 2, max(r - 1, 1)) else edge, (x, y))
        return img

    def _color_btn_style(self, bg, fg):
        """색을 바꾼 단추용 ttk 모양(style) 이름. 윈도우 기본 단추와 같은 크기·둥근 모양이고, 바탕·글자색만 정한 색이다.
        (ttk 기본 단추는 배경색을 바꿀 수 없어서, 같은 모양의 그림을 만들어 입힌다.)
        모양(element)은 한 번 만들면 그 Tk 환경이 끝날 때까지 남으므로, 같은 색은 통합 출력 창을 몇 번 다시 열어도 처음에 만든 것을 그대로 쓴다.
        메인 창을 다시 만들면(화면 설정 확인) Tk 환경이 새로 시작돼 모양이 사라지므로, 이때는 같은 이름으로 새 환경에 다시 만든다.
        (창을 다시 열 때마다 같은 이름으로 또 만들면 오류가 나서 색이 됐다 안 됐다 했다)"""
        key = (bg.upper(), fg.upper())
        st = ttk.Style(self.root)
        if key in _BTN_STYLES:
            sname = _BTN_STYLES[key]
            ename = sname.replace(".TButton", ".button")
            try:
                alive = ename in st.element_names()                            # 지금 창(Tk 환경)에 그 모양이 실제로 있나?
            except tk.TclError:
                alive = False
            if alive:
                return sname
            # [화면 설정] 확인 등으로 메인 창을 다시 만들면 Tk 환경이 새로 시작돼 예전 모양이 없다 -> 같은 이름으로 새 환경에 다시 만든다
        else:
            n = len(_BTN_STYLES) + 1
            sname, ename = f"RptColor{n}.TButton", f"RptColor{n}.button"
        edge, edge_h, edge_p, edge_d = "#ADADAD", "#0078D7", "#005499", "#BFBFBF"
        imgs = {"n": self._round_img(bg, edge),
                "h": self._round_img(self._shade_hex(bg, 0.10), edge_h),
                "p": self._round_img(self._shade_hex(bg, 0.20), edge_p),
                "d": self._round_img(self._mix_hex(bg, "#F0F0F0", 0.6), edge_d)}
        _BTN_IMGS.append(imgs)                                                 # 그림이 사라지지 않게 붙들어 둔다
        ep = self.BTN_ELEM_PAD
        try:
            st.element_create(ename, "image", imgs["n"], ("disabled", imgs["d"]), ("pressed", imgs["p"]), ("active", imgs["h"]),
                              border=6, padding=(ep, ep, ep, ep), sticky="nswe")    # padding 을 따로 정해 그림 테두리 두께만큼 단추가 커지지 않게 한다
        except tk.TclError as e:
            if "already exists" not in str(e):                                 # 이미 만들어 둔 같은 이름이면 그대로 쓴다
                raise
        st.layout(sname, [(ename, {"sticky": "nswe", "children": [
            ("Button.padding", {"sticky": "nswe", "children": [("Button.label", {"sticky": "nswe"})]})]})])
        st.configure(sname, foreground=fg, padding=self.BTN_TEXT_PAD, anchor="center")
        st.map(sname, foreground=[("disabled", self._mix_hex(fg, "#F0F0F0", 0.55))])
        _BTN_STYLES[key] = sname
        return sname

    def _btn(self, parent, **kw):
        """이 창의 단추. 메인 화면 [화면 설정] > [단추 색상] > '통합 출력' 묶음(settings.REPORT_BUTTON_COLORS)에서 색을 바꾸지 않은 단추는 예전과 똑같은 단추(ttk.Button)이고,
        색을 바꾼 단추는 같은 크기·같은 둥근 모양에 그 색만 입힌 ttk 단추다. (직사각형으로 바뀌거나 커지지 않는다)"""
        c = (getattr(settings, "REPORT_BUTTON_COLORS", None) or {}).get(str(kw.get("text", "")))
        bg, fg = (c or {}).get("bg", BTN_DEFAULT_BG), (c or {}).get("fg", BTN_DEFAULT_FG)
        if c and (str(bg).upper(), str(fg).upper()) != (BTN_DEFAULT_BG.upper(), BTN_DEFAULT_FG.upper()):
            try:
                return ttk.Button(parent, style=self._color_btn_style(str(bg), str(fg)), **kw)
            except Exception as e:                                             # 색을 입히지 못하면 기본 단추로 두되, 이유를 콘솔에 남긴다
                print(f"[안내] 통합 출력 단추 색을 적용하지 못했습니다: {kw.get('text')!r} ({e})")
        return ttk.Button(parent, **kw)

    # ---------- 포커스(커서) 해제 ----------
    def _iter_widgets(self, w):
        for child in w.winfo_children():
            yield child
            yield from self._iter_widgets(child)

    def _clear_focus(self):
        """입력칸/콤보박스의 커서와 선택 영역을 없앤다."""
        try:
            self.root.focus_set()
        except Exception:
            pass
        try:
            for w in self._iter_widgets(self.root):
                try:
                    if w.winfo_class() in self.ENTRY_CLASSES:
                        w.selection_clear()
                except Exception:
                    pass
        except Exception:
            pass

    def _on_click_anywhere(self, event):
        """입력용 위젯이 아닌 곳(라벨, 여백, 버튼 등)을 클릭하면 커서/선택을 해제한다."""
        try:
            cls = event.widget.winfo_class()
        except Exception:
            return
        if cls in self.KEEP_FOCUS_CLASSES:
            return
        try:
            if event.widget.winfo_toplevel() is not self.root:   # 설정 창 등 보조 창은 건드리지 않음
                return
        except Exception:
            return
        self._clear_focus()

    # ---------- ⑥ 옵션 잠금(비활성화) ----------
    def _apply_lock(self):
        """옵션 잠금이 체크되어 있으면 ⑥ 옵션 항목을 모두 회색(비활성)으로 만든다."""
        locked = bool(self.v_lock.get())
        for w in self.opt_widgets:
            try:
                if locked:
                    w.config(state="disabled")
                else:
                    w.config(state="normal")
            except Exception:
                pass

    def on_toggle_lock(self):
        self._apply_lock()
        if self.v_lock.get():
            self.lbl_status.config(text="옵션이 잠겼습니다. (현재 값 그대로 적용, 해제하면 다시 변경 가능)")
        else:
            self.lbl_status.config(text="옵션 잠금을 해제했습니다.")
        self._clear_focus()

    # ---------- 읽기 시작 날짜 초기화 ----------
    def clear_start(self):
        """읽기 시작(연·월·일)을 모두 빈칸으로 되돌린다. → 모든 날짜의 일지를 읽음"""
        self.v_start_year.set("")
        self.v_start_month.set("")
        self.v_start_day.set("")
        self.lbl_status.config(text="읽기 시작 날짜를 초기화했습니다. (빈칸 = 모든 날짜를 읽음)")
        self._clear_focus()

    # ---------- 일지 부족 구간 색상 ----------
    def _custom_label(self):
        return f"사용자 지정 (#{self.custom_hex})"


    def current_color(self):
        """선택된 색 RRGGBB. '표시 안 함'이면 None."""
        if not self.v_mark.get():
            return None
        lab = self.v_color.get()
        if lab == C.NO_MARK_LABEL:
            return None
        for l, h in C.COLOR_PRESETS:
            if l == lab:
                return h
        m = re.search(r"#([0-9A-Fa-f]{6})", lab or "")
        if m:
            return m.group(1).upper()
        return C.COLOR_PRESETS[0][1]



    # ---------- 화면 구성 ----------
    def build(self):
        r = self.root
        r.title("차량운행일지 통합 출력")
        r.protocol("WM_DELETE_WINDOW", self.on_close)
        r.minsize(900, 600)
        pad = {"padx": 6, "pady": 3}
        top = ttk.Frame(r, padding=8)
        top.pack(fill="both", expand=True)

        f = self._section(top, "① 경로")
        f.pack(fill="x", **pad)
        ttk.Label(f, text="일지 폴더").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(f, textvariable=self.v_target).grid(row=0, column=1, sticky="we", **pad)
        self._btn(f, text="찾아보기", command=self.browse_target).grid(row=0, column=2, **pad)
        ttk.Label(f, text="결과 파일").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(f, textvariable=self.v_output).grid(row=1, column=1, sticky="we", **pad)
        self._btn(f, text="저장 위치", command=self.browse_output).grid(row=1, column=2, **pad)
        f.columnconfigure(1, weight=1)

        f = self._section(top, "② 출력할 차량 (체크한 차량만 출력)")
        f.pack(fill="x", **pad)
        ttk.Checkbutton(f, text="전체 차량", variable=self.v_all,
                        command=self.on_toggle_all).grid(row=0, column=0, sticky="w", **pad)
        self.veh_frame = ttk.Frame(f)                        # 차량별 체크 칸 (차량 목록은 운행거리 엑셀에서 자동으로 불러온다)
        self.veh_frame.grid(row=0, column=1, sticky="w", **pad)
        ttk.Label(f, text=self.cars_note, foreground="#555555").grid(row=1, column=0, columnspan=2, sticky="w", **pad)
        f.columnconfigure(1, weight=1)

        # ③ 출력할 날짜 구간 (왼쪽) | 구분선 | ④ 읽기 시작 (오른쪽)
        row3 = ttk.Frame(top)
        row3.pack(fill="x", **pad)
        row3.columnconfigure(0, weight=3)
        row3.columnconfigure(2, weight=2)

        f = self._section(row3, "③ 출력할 날짜 구간 (비워 두면 제한 없음)")
        f.grid(row=0, column=0, sticky="nsew")
        years = [""] + self.year_values()
        months = [""] + [str(m) for m in range(1, 13)]
        days = [""] + [str(d) for d in range(1, 32)]
        for row, (title, vars_) in enumerate((("시작일", self.v_from), ("종료일", self.v_to))):
            ttk.Label(f, text=title).grid(row=row, column=0, sticky="w", **pad)
            for i, (values, unit, w) in enumerate(((years, "년", 7), (months, "월", 5), (days, "일", 5))):
                cbx = ttk.Combobox(f, textvariable=vars_[i], values=values,
                                   state="normal", width=w)
                cbx.grid(row=row, column=1 + i * 2, **pad)
                if i == 0:
                    self.year_boxes.append(cbx)                  # 연도 선택 목록 범위를 설정에서 바꾸면 이 칸의 목록도 바뀐다
                ttk.Label(f, text=unit).grid(row=row, column=2 + i * 2, **pad)
        self._btn(f, text="기간 초기화", command=self.clear_dates).grid(row=0, column=8, rowspan=2, **pad)
        ttk.Label(f, text="연·월·일 모두 목록에서 고르거나 직접 입력할 수 있습니다 (연도 1900~2100). "
                          "일을 비우면 시작일=1일, 종료일=말일 / 월도 비우면 해당 연도 전체",
                  wraplength=520, justify="left").grid(
            row=2, column=0, columnspan=9, sticky="w", **pad)

        ttk.Separator(row3, orient="vertical").grid(row=0, column=1, sticky="ns", padx=10)

        fs = self._section(row3, "④ 읽기 시작 (이 날짜부터 읽음)")
        fs.grid(row=0, column=2, sticky="nsew")
        cb_sy = ttk.Combobox(fs, textvariable=self.v_start_year, values=years,
                             state="normal", width=7)
        cb_sy.grid(row=0, column=0, **pad)
        self.year_boxes.append(cb_sy)
        ttk.Label(fs, text="년").grid(row=0, column=1)
        ttk.Combobox(fs, textvariable=self.v_start_month, values=months,
                     state="readonly", width=5).grid(row=0, column=2, **pad)
        ttk.Label(fs, text="월").grid(row=0, column=3)
        ttk.Combobox(fs, textvariable=self.v_start_day, values=days,
                     state="normal", width=5).grid(row=0, column=4, **pad)
        ttk.Label(fs, text="일부터").grid(row=0, column=5)
        self._btn(fs, text="날짜 초기화", command=self.clear_start).grid(
            row=1, column=0, columnspan=3, sticky="w", **pad)
        ttk.Label(fs, text="연·월·일을 모두 비우면 모든 날짜를 읽습니다. 일을 비우면 그 달 1일부터, "
                           "일을 넣으면 그 날짜부터 읽습니다.",
                  wraplength=330, justify="left").grid(
            row=2, column=0, columnspan=6, sticky="w", **pad)

        f = self._section(top, "⑤ 출력 방식")
        f.pack(fill="x", **pad)
        ttk.Label(f, text="출력 방식").grid(row=0, column=0, sticky="w", **pad)
        ttk.Combobox(f, textvariable=self.v_mode, values=list(self.MODE_LABELS.values()),
                     state="readonly", width=26).grid(row=0, column=1, sticky="w", **pad)
        ttk.Label(f, text="날짜 셀").grid(row=0, column=2, sticky="e", **pad)
        ttk.Entry(f, textvariable=self.v_datecell, width=8).grid(row=0, column=3, sticky="w", **pad)
        ttk.Label(f, text="용무/목적지 구분자").grid(row=0, column=4, sticky="e", **pad)
        ttk.Combobox(f, textvariable=self.v_sep, values=list(self.SEP_LABELS.values()),
                     state="readonly", width=14).grid(row=0, column=5, sticky="w", **pad)
        ttk.Label(f, text="※ 차량/날짜를 선택하면 누적 파일 대신 별도 파일로 저장됩니다.").grid(
            row=1, column=0, columnspan=6, sticky="w", **pad)

        f = self._section(top, "⑥ 옵션")
        f.pack(fill="x", **pad)
        ttk.Label(f, text="일지 부족 구간 색 표시와 엑셀 결과 항목(굵은 선·열)은 [설정] 단추 > [엑셀 결과 항목] 탭에서 정합니다.",
                  foreground="#555555").grid(row=0, column=0, sticky="w", **pad)
        ttk.Checkbutton(f, text="옵션 비활성화 (잠금)", variable=self.v_lock,
                        command=self.on_toggle_lock).grid(row=0, column=1, sticky="e", **pad)
        for i, (name, text) in enumerate(self.BOOL_OPTIONS):
            cb = ttk.Checkbutton(f, text=text, variable=self.bool_vars[name])
            cb.grid(row=i // 2 + 1, column=i % 2, sticky="w", **pad)
            self.opt_widgets.append(cb)
        f.columnconfigure(0, weight=1)
        f.columnconfigure(1, weight=1)

        f = ttk.Frame(top)
        f.pack(fill="x", **pad)
        self.btn_run = self._btn(f, text="▶ 실행", command=self.on_run)
        self.btn_run.pack(side="left", **pad)
        self._btn(f, text="결과 폴더 열기", command=self.open_folder).pack(side="left", **pad)
        self._btn(f, text="결과 파일 열기", command=self.open_output).pack(side="left", **pad)
        # 오른쪽 끝에서부터 [닫기] -> [💾 설정 저장] -> [설정] 순으로 놓아, 화면에서는 왼쪽부터 [설정] [💾 설정 저장] [닫기] 로 보인다
        self._btn(f, text="닫기", command=self.on_close).pack(side="right", **pad)
        self._btn(f, text="💾 설정 저장", command=self.on_save).pack(side="right", **pad)
        self._btn(f, text="설정", command=self.open_settings).pack(side="right", **pad)

        self.pb = ttk.Progressbar(top, mode="determinate")
        self.pb.pack(fill="x", **pad)
        prog = ttk.Frame(top)                                           # 진행 바 바로 아래: 진행 글자(왼쪽) + [작업 취소] 버튼(오른쪽 끝)
        prog.pack(fill="x")
        self.btn_cancel = self._btn(prog, text="작업 취소", command=self.on_cancel, state="disabled")
        self.btn_cancel.pack(side="right", **pad)
        self.lbl_progress = ttk.Label(prog, text="0 / 0개 · 0.0%")
        self.lbl_progress.pack(side="left", **pad)
        self.lbl_status = ttk.Label(top, text="대기 중")
        self.lbl_status.pack(anchor="w", **pad)
        self.log = ScrolledText(top, height=14, wrap="word")
        self.log.pack(fill="both", expand=True, **pad)
        self.apply_log_style()

    # ---------- 차량 체크박스 ----------

    def rebuild_veh_checks(self, nums, states):
        for w in self.veh_frame.winfo_children():
            w.destroy()
        self.veh_vars = {}
        for i, v in enumerate(nums):
            var = tk.BooleanVar(value=states.get(v, True))
            self.veh_vars[v] = var
            ttk.Checkbutton(self.veh_frame, text=v, variable=var,
                            command=self.on_toggle_one).grid(row=0, column=i, padx=6)
        self.v_all.set(all(var.get() for var in self.veh_vars.values()) if self.veh_vars else False)

    def _restore_vehicle_selection(self):
        saved = getattr(self, "_saved_selected", None)
        if saved is not None:
            for v, var in self.veh_vars.items():
                var.set(v in saved)
            self.v_all.set(all(var.get() for var in self.veh_vars.values()) if self.veh_vars else False)



    def on_toggle_all(self):
        for var in self.veh_vars.values():
            var.set(self.v_all.get())

    def on_toggle_one(self):
        self.v_all.set(all(var.get() for var in self.veh_vars.values()))

    def clear_dates(self):
        for v in self.v_from + self.v_to:
            v.set("")

    # ---------- 파일/폴더 ----------
    def browse_target(self):
        p = filedialog.askdirectory(title="일지 폴더 선택", initialdir=self.v_target.get() or None, parent=self.root)
        if p:
            self.v_target.set(os.path.normpath(p))

    def browse_output(self):
        p = filedialog.asksaveasfilename(title="결과 파일 저장 위치", defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")],
                                         initialfile=os.path.basename(self.v_output.get() or "결과.xlsx"), parent=self.root)
        if p:
            self.v_output.set(os.path.normpath(p))

    def _open_path(self, p):
        try:
            if sys.platform.startswith("win"):
                os.startfile(p)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", p])
            else:
                subprocess.Popen(["xdg-open", p])
        except Exception as e:
            messagebox.showerror("열기 실패", str(e), parent=self.root)

    def open_output(self):
        p = self.last_output
        if p and os.path.exists(p):
            self._open_path(p)
        else:
            messagebox.showinfo("안내", "아직 열 수 있는 결과 파일이 없습니다. 먼저 실행하세요.", parent=self.root)

    def open_folder(self):
        p = os.path.dirname(self.last_output or self.v_output.get())
        if p and os.path.isdir(p):
            self._open_path(p)
        else:
            messagebox.showinfo("안내", "결과 폴더가 아직 없습니다.", parent=self.root)

    # ---------- 설정 창 (탭: 열 너비·엑셀 / 구역 제목 스타일·화면) ----------


    # ---------- 설정 저장/불러오기/닫기 ----------
    def _snapshot(self):
        return {
            "target": self.v_target.get(), "output": self.v_output.get(),
            "mode": self.v_mode.get(),
            "start_year": self.v_start_year.get(), "start_month": self.v_start_month.get(),
            "start_day": self.v_start_day.get(),
            "year_range": list(self.year_range),
            "datecell": self.v_datecell.get(), "sep": self.v_sep.get(),
            "selected": [v for v, var in self.veh_vars.items() if var.get()],
            "from": [v.get() for v in self.v_from], "to": [v.get() for v in self.v_to],
            "bools": {k: v.get() for k, v in self.bool_vars.items()},
            "mark_incomplete": bool(self.v_mark.get()),
            "mark_last_row": bool(self.v_last.get()), "last_row_hex": self.last_hex,
            "color": self.v_color.get(), "custom_hex": self.custom_hex,
            "excel_opts": dict(self.excel_opts),
            "options_locked": bool(self.v_lock.get()),
            "col_widths": dict(self.col_widths),
            "title_style": dict(self.title_style),
            "log_style": dict(self.log_style),
            "border_colors": dict(self.border_colors),
            "border_widths": dict(self.border_widths),
            "win_size": list(self.win_size) if self.win_size else None,
            "settings_win_size": list(self.settings_win_size) if self.settings_win_size else None,
            "settings_border": dict(self.settings_border),
        }

    def on_save(self, silent=False):
        """현재 화면 설정을 앱 설정 파일의 '_report' 구역에 저장한다."""
        msg = _save_report(self._snapshot())
        self.lbl_status.config(text=msg)
        if not silent:
            self._info_dialog("설정 저장", msg)

    def on_close(self):
        if self.running:
            if messagebox.askyesno("작업 중", "작업 취소를 요청하고, 안전하게 중단된 뒤 창을 닫을까요?", parent=self.root):
                self._close_when_done = True
                self.on_cancel()
            return
        self.on_save(silent=True)
        self.root.destroy()

    def on_cancel(self):
        if not self.running or self.control is None:
            return
        accepted = self.control.request_cancel()
        self.btn_cancel.config(state="disabled")
        self.lbl_status.config(text=("취소 요청됨 · 현재 파일 처리가 끝나면 안전하게 중단합니다."
                                     if accepted else "결과 파일 교체/완료 단계입니다. 잠시 기다려 주세요."))

    def load_settings(self):
        """앱 설정 파일의 '_report' 구역에서 마지막으로 저장한 설정을 불러와 화면 값에 넣는다."""
        s = _load_report()
        if not s:
            return
        pairs = [("target", self.v_target), ("output", self.v_output), ("mode", self.v_mode),
                 ("start_year", self.v_start_year), ("start_month", self.v_start_month),
                 ("start_day", self.v_start_day),
                 ("datecell", self.v_datecell), ("sep", self.v_sep)]
        for key, var in pairs:
            if key in s and isinstance(s[key], str):
                var.set(s[key])
        # 예전 버전에서 '전체'로 저장된 읽기 시작 값은 빈칸으로 변환
        for var in (self.v_start_year, self.v_start_month, self.v_start_day):
            if var.get().strip() == "전체":
                var.set("")
        for key, vars_ in (("from", self.v_from), ("to", self.v_to)):
            if isinstance(s.get(key), list):
                for var, val in zip(vars_, s[key]):
                    var.set(str(val))
        for k, v in (s.get("bools") or {}).items():
            if k in self.bool_vars:
                self.bool_vars[k].set(bool(v))
        if isinstance(s.get("selected"), list):
            self._saved_selected = set(s["selected"])
        if "options_locked" in s:
            self.v_lock.set(bool(s["options_locked"]))
        cw = s.get("col_widths")
        if isinstance(cw, dict):
            for h in C.DEFAULT_FIXED_WIDTH_COLS:
                try:
                    w = int(cw[h])
                except (KeyError, TypeError, ValueError):
                    continue
                if C.COL_WIDTH_MIN <= w <= C.COL_WIDTH_MAX:
                    self.col_widths[h] = w
        ts = s.get("title_style")
        if isinstance(ts, dict):
            for k in ("bg", "fg"):
                v = ts.get(k)
                if isinstance(v, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", v.lstrip("#")):
                    self.title_style[k] = v.lstrip("#").upper()
            sz = ts.get("size")
            if sz is None or (isinstance(sz, int) and not isinstance(sz, bool)
                              and C.TITLE_SIZE_MIN <= sz <= C.TITLE_SIZE_MAX):
                self.title_style["size"] = sz
            if isinstance(ts.get("bold"), bool):
                self.title_style["bold"] = ts["bold"]
        ls = s.get("log_style")
        if isinstance(ls, dict):
            for k in ("bg", "fg"):
                v = ls.get(k)
                if isinstance(v, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", v.lstrip("#")):
                    self.log_style[k] = v.lstrip("#").upper()
        valid_sec = {k for k, _n in self.SECTION_BORDERS}
        bc = s.get("border_colors")
        if isinstance(bc, dict):
            self.border_colors = {k: v.lstrip("#").upper() for k, v in bc.items()
                                  if k in valid_sec and isinstance(v, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", v.lstrip("#"))}
        bw = s.get("border_widths")
        if isinstance(bw, dict):
            self.border_widths = {k: v for k, v in bw.items()
                                  if k in valid_sec and isinstance(v, int) and not isinstance(v, bool) and 1 <= v <= self.BORDER_WIDTH_MAX}
        ws = s.get("win_size")
        if (isinstance(ws, list) and len(ws) == 2 and all(isinstance(n, int) and not isinstance(n, bool) for n in ws)
                and self.MIN_WIN[0] <= ws[0] <= self.root.winfo_screenwidth() and self.MIN_WIN[1] <= ws[1] <= self.root.winfo_screenheight()):
            self.win_size = (ws[0], ws[1])
        sws = s.get("settings_win_size")
        if (isinstance(sws, list) and len(sws) == 2 and all(isinstance(n, int) and not isinstance(n, bool) for n in sws)
                and 200 <= sws[0] <= self.root.winfo_screenwidth() and 200 <= sws[1] <= self.root.winfo_screenheight()):
            self.settings_win_size = (sws[0], sws[1])
        sb = s.get("settings_border")
        if isinstance(sb, dict):
            c = sb.get("color")
            if isinstance(c, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", c.lstrip("#")):
                self.settings_border["color"] = c.lstrip("#").upper()
            w = sb.get("width")
            if isinstance(w, int) and not isinstance(w, bool) and 1 <= w <= self.BORDER_WIDTH_MAX:
                self.settings_border["width"] = w
        # 일지 부족 구간 색상
        ch = s.get("custom_hex")
        if isinstance(ch, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", ch):
            self.custom_hex = ch.upper()
        lab = s.get("color")
        if isinstance(lab, str):
            preset_labels = {l for l, _ in C.COLOR_PRESETS}
            if lab in preset_labels:
                self.v_color.set(lab)
            else:
                m = re.search(r"#([0-9A-Fa-f]{6})", lab)
                if m:
                    self.custom_hex = m.group(1).upper()
                    self.v_color.set(self._custom_label())
        # [일지 부족 구간 색 표시 사용] V (예전 저장값 '표시 안 함'이면 끈 상태로)
        if isinstance(s.get("mark_incomplete"), bool):
            self.v_mark.set(s["mark_incomplete"])
        elif s.get("color") == C.NO_MARK_LABEL:
            self.v_mark.set(False)
        # [설정] > [엑셀 결과 항목] 탭 (굵은 선 / 열 사용 여부)
        if isinstance(s.get("mark_last_row"), bool):
            self.v_last.set(s["mark_last_row"])
        lh = s.get("last_row_hex")
        if isinstance(lh, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", lh) and lh.upper() != C.YELLOW_RGB:
            self.last_hex = lh.upper()
        eo = s.get("excel_opts")
        if isinstance(eo, dict):
            for name in self.excel_opts:
                if isinstance(eo.get(name), bool):
                    self.excel_opts[name] = eo[name]
        # [설정] > [구역 제목 스타일 · 화면] 탭의 연도 목록 범위
        yr = s.get("year_range")
        if isinstance(yr, list) and len(yr) == 2 and C.YEAR_MIN <= yr[0] <= yr[1] <= C.YEAR_MAX:
            self.year_range = [yr[0], yr[1]]

    # ---------- 설정 수집 → 전역 설정 반영 ----------
    def collect(self):
        """화면 값을 모아 검증하고 통합 출력 설정(logsheet_config)에 반영한다. 문제가 있으면 오류 문구를 반환."""
        opts = {
            "target": self.v_target.get(), "output": self.v_output.get(),
            "vehicles": list(self.veh_vars.keys()),
            "selected": [v for v, var in self.veh_vars.items() if var.get()],
            "from": [v.get() for v in self.v_from], "to": [v.get() for v in self.v_to],
            "start": [self.v_start_year.get(), self.v_start_month.get(), self.v_start_day.get()],
            "datecell": self.v_datecell.get(),
            "mode": next((k for k, lab in self.MODE_LABELS.items() if lab == self.v_mode.get()), "fresh"),
            "sep": next((k for k, lab in self.SEP_LABELS.items() if lab == self.v_sep.get()), "; "),
            "col_widths": dict(self.col_widths),
            "bools": {name: bool(var.get()) for name, var in self.bool_vars.items()},
            "excel": dict(self.excel_opts),                  # [설정] > [엑셀 결과 항목] 탭: 굵은 선 / 열 사용 여부
            "last_row": self.last_hex if self.v_last.get() else None,     # [설정] > [엑셀 결과 항목] 탭의 [마지막 행 색 표시 사용]을 끄면 None
            "color": self.current_color(),                   # [설정] > [엑셀 결과 항목] 탭의 [일지 부족 구간 색 표시 사용]을 끄면 None
        }
        return apply_options(opts)

    # ---------- 실제 저장될 결과 파일 경로 미리 계산 ----------
    def preview_output_path(self):
        """collect() 이후, 실행 시 실제로 저장될 파일 경로를 (설정을 바꾸지 않고) 계산한다.
        차량/기간을 선택하면 파일명에 선택 내용이 붙기 때문에 필요하다."""
        return preview_output_path()

    # ---------- 실행 확인 ----------
    def _confirm_text(self, out_path):
        """collect() 이후의 설정을 요약한 확인 문구."""
        veh = ", ".join(C.OUTPUT_VEHICLES) if C.OUTPUT_VEHICLES else "전체 차량"
        if C.OUTPUT_DATE_FROM or C.OUTPUT_DATE_TO:
            per = f"{C.OUTPUT_DATE_FROM or '처음'} ~ {C.OUTPUT_DATE_TO or '끝'}"
        else:
            per = "전체 기간"
        selected = bool(C.OUTPUT_VEHICLES or C.OUTPUT_DATE_FROM or C.OUTPUT_DATE_TO)
        if selected:
            mode = "선택 출력 (별도 파일로 저장)"
        else:
            mode = self.MODE_LABELS.get(C.OUTPUT_MODE, C.OUTPUT_MODE)
        color = self.v_color.get() if self.v_mark.get() else "표시 안 함"
        return (f"일지 폴더: {C.TARGET_PATH}\n"
                f"읽기 시작: {describe_range()}\n"
                f"출력 차량: {veh}\n"
                f"출력 기간: {per}\n"
                f"출력 방식: {mode}\n"
                f"결과 파일: {out_path}\n"
                f"일지 부족 구간 색: {color}\n\n"
                f"이 설정으로 실행할까요?")

    # ---------- 실행 ----------
    def on_run(self):
        if self.running:
            return
        err = self.collect()
        if err:
            messagebox.showerror("설정 확인", err, parent=self.root)
            return

        # 같은 경로에 같은 이름의 결과 파일이 열려 있으면 실행하지 않고 경고
        out_path = self.preview_output_path()
        status = output_lock_status(out_path)
        if status == "locked":
            messagebox.showwarning("엑셀 파일이 열려 있습니다", locked_message(out_path), parent=self.root)
            self.lbl_status.config(text="결과 파일이 열려 있어 실행하지 않았습니다. 파일을 닫고 다시 실행하세요.")
            return
        if status == "maybe":
            if not messagebox.askyesno(
                    "엑셀 파일이 열려 있을 수 있습니다",
                    f"엑셀의 임시 잠금 파일(~$)이 남아 있습니다.\n\n{out_path}\n\n"
                    f"이 파일이 엑셀에서 열려 있다면 먼저 닫아야 저장할 수 있습니다.\n"
                    f"파일이 닫혀 있다면 [예]를 눌러 계속하세요. 계속할까요?", parent=self.root):
                self.lbl_status.config(text="실행을 취소했습니다.")
                return

        if not messagebox.askyesno("실행 확인", self._confirm_text(out_path), parent=self.root):
            self.lbl_status.config(text="실행을 취소했습니다.")
            return
        self.on_save(silent=True)
        self._busy_states = {}
        for widget in self._iter_widgets(self.root):
            if widget is self.btn_cancel or widget.winfo_class() == "Text":     # [작업 취소] 버튼과 로그 창은 실행 중에도 살려 둔다
                continue
            try:
                state = widget.cget("state")
                widget.config(state="disabled")
                self._busy_states[widget] = state
            except Exception:
                pass
        self.running = True
        self.control = ReportControl(lambda text: self.q.put(("stage", text)))
        self.btn_cancel.config(state="normal")
        self._reset_progress()
        self.btn_run.config(state="disabled")
        self.log.delete("1.0", tk.END)
        self.pb.config(value=0, maximum=100)
        self.lbl_status.config(text="실행 중...")
        self.q = queue.Queue()
        threading.Thread(target=self._worker, daemon=True).start()
        self.root.after(100, self._poll)

    def _worker(self):
        """별도 스레드에서 통합 출력을 실행한다. 로그와 진행률은 큐로 화면에 보낸다."""
        C.set_log_sink(lambda s: self.q.put(("log", s)))
        C.PROGRESS_HOOK = lambda c, t, f: self.q.put(("progress", c, t, f))
        tb = None
        cancelled = False
        try:
            run_report(self.control)
        except ReportCancelled:
            cancelled = True
        except Exception:
            tb = traceback.format_exc()
        finally:
            C.set_log_sink(None)
            C.PROGRESS_HOOK = None
        try:
            out = get_output_path()
        except Exception:
            out = None
        self.q.put(("done", tb, out, cancelled))

    def _poll(self):
        finished = False
        try:
            while True:
                item = self.q.get_nowait()
                kind = item[0]
                if kind == "log":
                    self.log.insert(tk.END, item[1])
                    self.log.see(tk.END)
                elif kind == "progress":
                    _, cur, tot, name = item
                    self.pb.config(maximum=max(tot, 1), value=cur)
                    pct = cur * 100 / tot if tot else 0.0
                    self.lbl_progress.config(text=f"{cur:,} / {tot:,}개 · {pct:.1f}% (파일 읽기)")
                    if not (self.control and self.control.event.is_set()):
                        self.lbl_status.config(text=f"읽는 중: {name}")
                elif kind == "stage":
                    if not (self.control and self.control.event.is_set()):
                        self.lbl_status.config(text=item[1])
                elif kind == "done":
                    finished = True
                    self._on_done(item[1], item[2], item[3])
        except queue.Empty:
            pass
        if not finished:
            self.root.after(100, self._poll)

    def _reset_progress(self):
        """진행 바와 '0 / 0개' 글자를 처음 상태로 되돌린다."""
        try:
            self.pb.stop()
            self.pb.config(value=0, maximum=100)
            self.lbl_progress.config(text="0 / 0개 · 0.0%")
        except tk.TclError:
            pass                                                        # 창이 이미 닫힌 경우

    def _on_done(self, tb, out, cancelled=False):
        """작업이 끝났을 때(완료·취소·오류 모두) 화면을 정리하고, 안내 창이 닫힌 뒤 진행 바를 초기화한다."""
        try:
            self._on_done_body(tb, out, cancelled)
        finally:
            self._reset_progress()

    def _on_done_body(self, tb, out, cancelled=False):
        self.running = False
        for widget, state in getattr(self, "_busy_states", {}).items():
            try:
                widget.config(state=state)
            except Exception:
                pass
        self.btn_run.config(state="normal")
        self.btn_cancel.config(state="disabled")
        if cancelled:
            self.lbl_status.config(text="작업을 취소했습니다. 결과 파일은 저장하지 않았습니다.")
            self.log.insert(tk.END, "\n[취소] 작업을 안전하게 중단했습니다.\n")
        if self._close_when_done:
            self._close_when_done = False
            self.on_close()
            return
        if cancelled:
            return
        if tb:
            self.log.insert(tk.END, "\n[오류]\n" + tb)
            self.lbl_status.config(text="오류가 발생했습니다.")
            messagebox.showerror("실행 오류", tb.strip().splitlines()[-1], parent=self.root)
            return
        if C.LOCKED_OUTPUT:
            self.lbl_status.config(text="결과 파일이 열려 있어 저장하지 못했습니다. 파일을 닫고 다시 실행하세요.")
            messagebox.showwarning("엑셀 파일이 열려 있습니다", locked_message(out), parent=self.root)
            return
        if out and os.path.exists(out):
            self.last_output = out
            self.lbl_status.config(text=f"완료: {out}")
            messagebox.showinfo("완료", f"결과 파일을 저장했습니다.\n{out}", parent=self.root)
        else:
            self.lbl_status.config(text="완료 (저장된 결과 파일 없음 - 로그를 확인하세요)")
            messagebox.showwarning("안내", "저장된 결과 파일이 없습니다. 로그를 확인하세요.", parent=self.root)

    def _regrab(self):
        """설정 보조창이 닫힌 뒤 이 창을 다시 모달(다른 창 클릭 막기)로 되돌린다."""
        try:
            if self.root.winfo_exists():
                self.root.grab_set()
        except Exception:
            pass

    def year_values(self):
        """연도 콤보박스(③ 날짜 구간, ④ 읽기 시작)에 보일 연도 목록. 범위는 설정 > [구역 제목 스타일 · 화면] 탭에서 정한다."""
        a, b = self.year_range
        return [str(y) for y in range(a, b + 1)]

    def apply_year_range(self, a, b):
        """연도 목록 범위를 바꾸고 ③ 날짜 구간·④ 읽기 시작의 연도 선택 목록에 바로 반영한다."""
        self.year_range = [int(a), int(b)]
        vals = [""] + self.year_values()
        for cb in self.year_boxes:
            try:
                cb.config(values=vals)
            except Exception:
                pass

    def mark_rgb(self):
        """일지 부족 구간 색(RRGGBB). '사용' 여부와 상관없이 지금 골라 둔 색 (사용자 지정이면 그 색)"""
        return color_from_label(self.v_color.get(), self.custom_hex) or C.COLOR_PRESETS[0][1]

    def set_mark_color(self, rgb):
        """고른 색을 화면 값에 넣는다. 기본 색 목록에 있으면 그 이름으로, 아니면 사용자 지정으로 기억한다."""
        rgb = str(rgb).lstrip("#").upper()
        for lab, h in C.COLOR_PRESETS:
            if h == rgb:
                self.v_color.set(lab)
                return
        self.custom_hex = rgb
        self.v_color.set(self._custom_label())



def ask_report(parent=None, cars=None):
    """통합 출력 창. 차량 목록은 메인 화면에서 받는다."""
    if not HAS_TK or parent is None:
        return
    dlg = ReportDialog(parent, list(cars or []))
    try:
        parent.wait_window(dlg.root)
    finally:
        C.set_log_sink(None)
        C.PROGRESS_HOOK = None
