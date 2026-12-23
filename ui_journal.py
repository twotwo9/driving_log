# -*- coding: utf-8 -*-
"""ui_journal.py - [일지작성] 차량번호·날짜로 기준 일지를 찾고, 용무·목적지·시간을 직접 입력해 새 일지를 만든다.

- 날짜는 입력·저장할 때 항상 YYYY-MM-DD (예: 2026-01-03)로 정규화한다. '1-3'은 현재 연도로 해석한다.
- 차량번호·승차자·용무는 가운데 맞춤, 목적지는 왼쪽 맞춤. 라벨과 입력 칸 간격을 줄여 차량번호·승차자 입력 칸을 라벨 가까이에 배치한다.
- 시간은 엑셀 양식처럼 줄마다 출발·도착 입력칸이 있고 모든 칸을 편집할 수 있다. 기본 배치는 출발 첫 줄, 도착 마지막 목적지 줄이다.
- 같은 날짜의 파일이 있으면 확인창 없이 바로 용무·목적지·시간을 불러온다. 줄바꿈 자리는 유지하고, 칸 폭보다 긴 줄만 화면에 맞게 나눈다.
- 기존 일지를 불러와 수정하면 기존 파일 이름 그대로 덮어쓴다. 새로 작성할 때는 YYYY-MM-DD(차량번호).xlsx, 추가 장은 -1, -2 순이다.
- 장을 이동하거나 불러오면 스크롤을 맨 위로 올린다.
"""
import math
import os
import re
import subprocess
import sys
import time
from datetime import date, timedelta
import settings
import storage
import fillup_io
import journal_io
import typo_check
import dest_suggest
import journal_symbols
from journal_assist_toggle import AssistSwitches
import engine
from engine import parse_mileage_data
from excel_io import _prepare_excel
from specs import parse_pin_date
from ui_fillup import pick_date
from winutil import _center_on_parent, _hide_until_ready, _schedule_fade_in


NOTICE_LINES = 3          # 표 위 안내 영역에 항상 확보해 둘 줄 수 (기준 일지 줄 1 + 알림 문구 최대 2). 알림이 더 늘면 이 값을 키운다
PREVIEW_LINES = 3         # 표 아래 '저장 위치·저장 파일(+같은 이름 파일 알림)' 영역에 항상 확보해 둘 줄 수 (2~3줄)
NOTICE_AREA_LINES = 6        # 표 아래 알림 영역(저장 위치·저장 파일·알림 + 상태 문구)에 항상 확보해 둘 전체 줄 수. 알림은 이 안에서만 늘고 줄어 아래 버튼은 움직이지 않는다. 알림이 이보다 길어지면 그때만 영역이 커진다
STATUS_LINES = 1          # 표 아래 상태 문구(입력 제한·진행 상황 등) 영역에 항상 확보해 둘 줄 수


# ---- 일지 저장 때의 엑셀 처리 (경로와 파일명이 같은 파일이 열려 있을 때만 막는다)
def _save_blocker(path):
    """저장(덮어쓰기)하려는 파일이 막혀 있는지 본다. None = 저장 가능 / 'open' = 엑셀 등 다른 프로그램이 열어 둠 / 'readonly' = 읽기 전용.
    파일이 아직 없으면(새로 만드는 일지) 막힌 것이 없다. 경로와 파일명이 같은 파일만 보므로, 다른 엑셀 파일이 열려 있는 것은 상관없다."""
    if not os.path.exists(path):
        return None
    try:
        with open(path, 'r+b'):
            pass
    except PermissionError as e:
        if getattr(e, 'winerror', None) in (32, 33):               # 다른 프로그램(엑셀)이 그 파일을 열어 두고 있음
            return 'open'
        return 'readonly' if not os.access(path, os.W_OK) else 'open'
    except OSError:
        return None
    return None


def _blocked_text(blocked):
    """blocked = [(경로, 'open'|'readonly'), ...] -> 사용자에게 보일 안내 문구"""
    opened = [p for p, why in blocked if why == 'open']
    ro = [p for p, why in blocked if why == 'readonly']
    parts = []
    if opened:
        parts.append("저장할 일지 파일이 엑셀(또는 다른 프로그램)에서 열려 있습니다.\n" + "\n".join(opened)
                     + "\n\n그 파일을 닫은 뒤 [일지 저장]을 다시 눌러 주세요.\n(경로와 파일명이 같은 파일만 해당합니다. 다른 엑셀 파일이 열려 있는 것은 상관없습니다)")
    if ro:
        parts.append("읽기 전용 파일이라 덮어쓸 수 없습니다.\n" + "\n".join(ro) + "\n\n파일의 읽기 전용 속성을 풀거나 다른 이름으로 저장하세요.")
    return "\n\n".join(parts)


class _OwnExcelHolder(fillup_io.ExcelHolder):
    """일지 저장용 엑셀: 사용자가 열어 둔 엑셀에 붙지 않고 별도의 엑셀을 새로 띄워 쓰고, 끝나면 우리가 띄운 엑셀만 종료한다.
    (그래서 다른 엑셀 파일이 열려 있어도 그 창을 숨기거나 닫지 않는다. 미리보기(DRY_RUN)가 쓰는 별도 엑셀 방식과 같다)"""

    @property
    def app(self):
        if self._session is None:
            old = settings.DRY_RUN
            settings.DRY_RUN = True                                 # ExcelSession 이 별도 엑셀(DispatchEx)을 띄우는 쪽을 쓰게 한다 (처음 띄울 때만)
            try:
                return super().app
            finally:
                settings.DRY_RUN = old
        return super().app


def ask_journal(parent=None):
    import tkinter as tk
    from tkinter import ttk
    import journal_dialog as messagebox                               # 안내·경고·확인 창: 운영체제 기본 상자 대신 다른 창과 같은 제목줄 색을 쓰는 창 (함수 이름·사용법은 messagebox 와 같다)
    n = int(journal_io.cfg('JOURNAL_ROWS'))
    align = {'car': 'center', 'rider': 'center', 'driver': 'center', 'purpose': 'center', 'dest': 'left'}
    try:
        cars = sorted(parse_mileage_data(settings.FILES['mileage_file']).keys())
    except Exception:
        cars = []
    holder = _OwnExcelHolder()                                        # 사용자가 열어 둔 엑셀에 붙지 않는 별도 엑셀
    state = {'sources': None, 'key': None, 'loaded': None, 'page': 0, 'names': None}
    pages = [[('', '')] * n]
    tdef = {'dep': journal_io.cfg('JOURNAL_DEP_DEFAULT'), 'arr': journal_io.cfg('JOURNAL_ARR_DEFAULT')}
    tman = {'dep': None, 'arr': None}
    last = {}

    dlg = tk.Toplevel(parent)
    from tkinter.font import Font as _TkFont
    ui = {'font': 10, 'win': None}                                        # 저장된 화면 설정 (글자 크기, 창 크기)
    try:
        _sv = storage._read_config().get('_journal_ui') or {}
        if 8 <= int(_sv.get('font', 10)) <= 16: ui['font'] = int(_sv.get('font', 10))
        if _sv.get('width') and _sv.get('height'):
            ui['win'] = (max(700, min(int(_sv['width']), dlg.winfo_screenwidth())), max(450, min(int(_sv['height']), dlg.winfo_screenheight())))
    except Exception:
        pass
    all_texts = []                                                         # (입력 칸, 칸 종류) 목록: 글자 크기를 바꿀 때 칸 넓이를 다시 맞춘다
    last_focus = {'w': None}                                               # 마지막으로 클릭한 입력 칸 ([특수문자표]가 글자를 넣을 칸)
    check_of = {}                                                          # 입력 칸 -> 그 칸의 입력 검사 함수 (줄 넘김·글자 수 제한)
    edit_font = _TkFont(root=dlg, family='맑은 고딕', size=ui['font'])    # 입력 칸 글꼴 (메인 화면과 같은 글꼴)
    def text_width_units(field):
        return max(4, math.ceil(journal_io.field_spec(field)[0] * edit_font.measure('가') / max(1, edit_font.measure('0'))) + 1)
    def set_ime_font(w):
        """한글 입력기(IME)의 조합 중 글자 글꼴을 칸 글꼴·크기에 맞춘다. 맞추지 않으면 조합 중인 글자만 크게 보였다가 완성되면 작아진다. (Windows 전용)"""
        try:
            if sys.platform != 'win32':
                return
            import ctypes
            from ctypes import wintypes
            class LOGFONTW(ctypes.Structure):
                _fields_ = [('lfHeight', wintypes.LONG), ('lfWidth', wintypes.LONG), ('lfEscapement', wintypes.LONG), ('lfOrientation', wintypes.LONG),
                            ('lfWeight', wintypes.LONG), ('lfItalic', ctypes.c_ubyte), ('lfUnderline', ctypes.c_ubyte), ('lfStrikeOut', ctypes.c_ubyte),
                            ('lfCharSet', ctypes.c_ubyte), ('lfOutPrecision', ctypes.c_ubyte), ('lfClipPrecision', ctypes.c_ubyte), ('lfQuality', ctypes.c_ubyte),
                            ('lfPitchAndFamily', ctypes.c_ubyte), ('lfFaceName', ctypes.c_wchar * 32)]
            act = _TkFont(root=dlg, font=w.cget('font')).actual()
            size = int(act['size'])
            px = abs(size) if size < 0 else int(round(size * w.winfo_fpixels('1i') / 72.0))
            lf = LOGFONTW()
            lf.lfHeight = -px
            lf.lfWeight = 700 if act.get('weight') == 'bold' else 400
            lf.lfCharSet = 129                                              # HANGEUL_CHARSET
            lf.lfFaceName = act['family'][:31]
            imm = ctypes.windll.imm32
            imm.ImmGetContext.argtypes = [wintypes.HWND]; imm.ImmGetContext.restype = wintypes.HANDLE
            imm.ImmSetCompositionFontW.argtypes = [wintypes.HANDLE, ctypes.POINTER(LOGFONTW)]
            imm.ImmReleaseContext.argtypes = [wintypes.HWND, wintypes.HANDLE]
            hwnd = w.winfo_id()
            himc = imm.ImmGetContext(hwnd)
            if himc:
                imm.ImmSetCompositionFontW(himc, ctypes.byref(lf))
                imm.ImmReleaseContext(hwnd, himc)
        except Exception:
            pass
    hangul_once = {'sent': False}                                          # 한/영 키 보내기는 창을 연 뒤 한 번만 (상태를 잘못 읽어도 켰다 껐다 하지 않게)
    ime_mem = {'native': None}                                             # 사용자가 마지막으로 둔 한/영 상태 (True=한글, False=영문). 칸을 옮겨도 이 상태를 유지한다
    def _imm_ctx(w):
        import ctypes
        from ctypes import wintypes
        imm = ctypes.windll.imm32
        imm.ImmGetContext.argtypes = [wintypes.HWND]; imm.ImmGetContext.restype = wintypes.HANDLE
        imm.ImmReleaseContext.argtypes = [wintypes.HWND, wintypes.HANDLE]
        imm.ImmGetConversionStatus.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD), ctypes.POINTER(wintypes.DWORD)]
        imm.ImmSetConversionStatus.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.DWORD]
        imm.ImmSetOpenStatus.argtypes = [wintypes.HANDLE, wintypes.BOOL]
        hwnd = w.winfo_id()
        return ctypes, wintypes, imm, hwnd, imm.ImmGetContext(hwnd)
    def ime_get(w):
        """입력기가 지금 한글이면 True, 영문이면 False, 알 수 없으면 None. (Windows 전용)"""
        try:
            if sys.platform != 'win32':
                return None
            ctypes, wintypes, imm, hwnd, himc = _imm_ctx(w)
            if not himc:
                return None
            conv, sent = wintypes.DWORD(), wintypes.DWORD()
            try:
                if not imm.ImmGetConversionStatus(himc, ctypes.byref(conv), ctypes.byref(sent)):
                    return None
                return bool(conv.value & 1)                                  # IME_CMODE_NATIVE
            finally:
                imm.ImmReleaseContext(hwnd, himc)
        except Exception:
            return None
    def ime_put(w, native, allow_key=False):
        """입력기를 한글(True) 또는 영문(False)으로 맞춘다. 이미 그 상태면 아무것도 하지 않는다.
        한글로 안 바뀌고 allow_key 이고 한국어 키보드이면 한/영 키를 창을 연 뒤 한 번만 보낸다. 실패해도 조용히 넘어간다."""
        try:
            if sys.platform != 'win32':
                return
            ctypes, wintypes, imm, hwnd, himc = _imm_ctx(w)
            if not himc:
                return
            conv, sent = wintypes.DWORD(), wintypes.DWORD()
            try:
                if not imm.ImmGetConversionStatus(himc, ctypes.byref(conv), ctypes.byref(sent)) or bool(conv.value & 1) == native:
                    return
                if native:
                    imm.ImmSetOpenStatus(himc, True)
                    imm.ImmSetConversionStatus(himc, conv.value | 1, sent.value)
                else:
                    imm.ImmSetConversionStatus(himc, conv.value & ~1, sent.value)
                ok = imm.ImmGetConversionStatus(himc, ctypes.byref(conv), ctypes.byref(sent)) and bool(conv.value & 1) == native
            finally:
                imm.ImmReleaseContext(hwnd, himc)
            user32 = ctypes.windll.user32
            if not ok and allow_key and not hangul_once['sent'] and (user32.GetKeyboardLayout(0) & 0xFFFF) == 0x0412:
                hangul_once['sent'] = True
                user32.keybd_event(0x15, 0, 0, 0)                           # VK_HANGUL 누름
                user32.keybd_event(0x15, 0, 2, 0)                           # 뗌
        except Exception:
            pass
    def cell_focus_in(w):
        """[첫문장 한글] 켜짐: 글자 칸(승차자·차량번호·운전원·용무·목적지)이 비어 있으면 어느 칸이든 한글로 시작한다. (숫자만 쓰는 날짜·시간 칸은 해당 없음)
        꺼짐: 1장 1번 줄 용무 칸만 비어 있을 때 한글로 시작하고, 나머지 칸은 사용자가 마지막으로 정한 한/영 상태를 그대로 유지한다. (포커스가 자리 잡은 뒤에 맞춘다)"""
        def run():
            try:
                if dlg.focus_get() is not w:
                    return
                empty = not tget(w).strip()
                first_purpose = w is row_entries[0][0] and state['page'] == 0
                if empty and (first_var.get() or first_purpose):
                    ime_put(w, True, allow_key=True)
                elif ime_mem['native'] is not None:
                    ime_put(w, ime_mem['native'])
            except Exception:
                pass
        w.after(60, run)
    def cell_focus_out(w):
        """칸을 떠날 때의 한/영 상태를 기억해 두었다가 다음 칸에서 그대로 쓴다."""
        try:
            v = ime_get(w)
            if v is not None:
                ime_mem['native'] = v
        except Exception:
            pass
    dlg.title("일지 작성 - 새 차량운행일지")
    _hide_until_ready(dlg)
    dlg.attributes('-topmost', True)
    dlg.grab_set()
    tk.Label(dlg, justify='left', fg='#1F2F5C', font=('', 10, 'bold'),
             text="차량번호와 작성 날짜를 정하면 최근 일지에서 차량번호·승차자를 불러옵니다. 같은 날짜 일지가 있으면 용무·목적지·시간도 불러옵니다."
             , wraplength=560).grid(row=0, column=0, columnspan=3, padx=14, pady=(6, 2), sticky='w')
    top_btns = tk.Frame(dlg)                                  # 창 오른쪽 위: [설명] [설정]
    top_btns.grid(row=0, column=3, padx=(0, 14), pady=(6, 2), sticky='ne')
    btn_help = tk.Button(top_btns, text="설명", width=8, command=lambda: messagebox.showinfo("일지 작성 설명", help_text, parent=dlg))
    btn_help.pack(side='left')
    btn_settings = tk.Button(top_btns, text="설정", width=8, command=lambda: open_settings())
    btn_settings.pack(side='left', padx=(6, 0))

    source_var, page_var, preview_var, status_var = tk.StringVar(value=''), tk.StringVar(value=''), tk.StringVar(value=''), tk.StringVar(value='')
    checker = typo_check.TypoChecker(status_var.get, status_var.set)
    suggester = dest_suggest.DestSuggest(dlg, lambda: settings.FILES.get('distance_table'))
    assist = AssistSwitches(checker, suggester, status_var)
    try:
        _as = storage._read_config().get('_journal_assist') or {}          # 마지막으로 고른 '오타 검사'·'문장 자동생성' 상태 (창을 닫거나 프로그램을 다시 켜도 유지)
    except Exception:
        _as = {}
    typo_var = tk.BooleanVar(value=bool(_as.get('typo', True)))
    suggest_var = tk.BooleanVar(value=bool(_as.get('suggest', True)))
    try:
        _raw = storage._read_config().get('_journal_open_all', True)        # [파일 열기]에서 날짜의 모든 장을 열지(켜짐, 기본) 지금 보는 장만 열지(꺼짐)
        _oa = _raw.get('all', True) if isinstance(_raw, dict) else bool(_raw)
        if isinstance(_raw, bool):                                         # 예전 방식(true/false 값)으로 저장돼 있으면 고쳐 쓴다: 이 파일은 계산 쪽도 읽는데 bool 값이 있으면 거기서 멈춘다
            _cfg = storage._read_config()
            if _raw:
                _cfg.pop('_journal_open_all', None)
            else:
                _cfg['_journal_open_all'] = {'all': False}
            storage._write_config(_cfg)
    except Exception:
        _oa = True
    open_all_var = tk.BooleanVar(value=bool(_oa))
    try:
        _fh = storage._read_config().get('_journal_first_hangul')           # '첫문장 한글' 상태 (기본 켜짐). 꺼 둔 경우만 {'on': False} 로 저장한다 (값이 true/false 만 있으면 계산 쪽이 멈추므로 dict 로)
        _fh_on = bool(_fh.get('on', True)) if isinstance(_fh, dict) else True
    except Exception:
        _fh_on = True
    first_var = tk.BooleanVar(value=_fh_on)
    def on_first():
        try:
            cfg = storage._read_config()
            if first_var.get():
                cfg.pop('_journal_first_hangul', None)
            else:
                cfg['_journal_first_hangul'] = {'on': False}
            storage._write_config(cfg)
        except Exception:
            pass
        ime_mem['native'] = None
    def on_open_all():
        """'모든 파일열기' 체크 상태를 저장한다. 켜짐(기본값)이면 저장분을 지운다. 값은 dict 로 저장한다. 저장 실패는 이번 실행에만 적용하고 넘어간다."""
        try:
            cfg = storage._read_config()
            if open_all_var.get():
                cfg.pop('_journal_open_all', None)
            else:
                cfg['_journal_open_all'] = {'all': False}
            storage._write_config(cfg)
        except Exception:
            pass
    def save_assist():
        """두 체크의 지금 상태를 저장한다. 둘 다 켜짐(기본값)이면 저장분을 지운다. 저장 실패는 이번 실행에만 적용하고 넘어간다."""
        try:
            cfg = storage._read_config()
            if typo_var.get() and suggest_var.get():
                cfg.pop('_journal_assist', None)
            else:
                cfg['_journal_assist'] = {'typo': bool(typo_var.get()), 'suggest': bool(suggest_var.get())}
            storage._write_config(cfg)
        except Exception:
            pass
    def on_typo():
        assist.set_typo(typo_var.get())
        save_assist()
    def on_suggest():
        assist.set_suggest(suggest_var.get())
        save_assist()
    try:
        assist.set_typo(typo_var.get())                       # 저장된 상태를 검사기·자동생성에 바로 반영
        assist.set_suggest(suggest_var.get())
    except Exception:
        pass
    dlg.columnconfigure(0, weight=1)                         # 창이 넓어지면 남는 폭을 양쪽 끝 열이 나눠 가져, 가운데 상자(차량·날짜 줄과 표)가 항상 창의 가운데에 놓인다
    dlg.columnconfigure(3, weight=1)
    center_box = tk.Frame(dlg)                               # 차량번호·날짜 줄, 안내문, 표, 미리보기, 상태 줄을 한 상자에 담는다: 상자 폭 = 표 폭
    center_box.grid(row=1, column=0, columnspan=4, padx=14)  # sticky 없음 = 창의 정가운데. 안내문이 길어져도 창이 넓어지거나 표가 옆으로 밀리지 않는다
    center_box.columnconfigure(0, weight=1)
    ctrl_row = tk.Frame(center_box)                          # [차량번호 ▼]  작성 날짜 [◀ 전날] [날짜] [다음날 ▶] [달력] [v 일지 없는날 제외]  - 표와 함께 정 가운데
    ctrl_row.grid(row=0, column=0, pady=(0, 4))
    tk.Label(ctrl_row, text="차량번호", anchor='e').pack(side='left', padx=(0, 4))
    cb_car = ttk.Combobox(ctrl_row, values=cars, width=14, justify='center')
    cb_car.pack(side='left', padx=(0, 18))
    if len(cars) == 1:
        cb_car.set(cars[0])
    tk.Label(ctrl_row, text="작성 날짜", anchor='e').pack(side='left', padx=(0, 4))
    date_row = tk.Frame(ctrl_row)
    date_row.pack(side='left')
    btn_day_prev = tk.Button(date_row, text="◀ 전날", width=6)
    btn_day_prev.pack(side='left', padx=(0, 4))
    e_date = tk.Entry(date_row, width=13, justify='center')
    e_date.pack(side='left')
    e_date.insert(0, date.today().strftime('%Y-%m-%d'))
    btn_day_next = tk.Button(date_row, text="다음날 ▶", width=7)
    btn_day_next.pack(side='left', padx=(4, 0))
    btn_cal = tk.Button(date_row, text="달력", width=5)
    btn_cal.pack(side='left', padx=(4, 0))
    only_exist_var = tk.BooleanVar(value=False)              # v 표시: [전날]·[다음날]이 일지가 없는 날짜는 건너뛰고 일지가 있는 날짜로 바로 이동
    chk_exist = tk.Checkbutton(date_row, text="일지 없는날 제외", variable=only_exist_var)
    chk_exist.pack(side='left', padx=(10, 0))

    # 표 위 안내 영역: 기준 일지 줄 1줄 + 알림 문구 최대 2개 = NOTICE_LINES 줄을 항상 확보해 둔다. 알림이 1개였다 2개였다 해도 표가 위아래로 움직이지 않는다.
    # anchor='nw': 글이 적을 때도 맨 윗줄 위치는 그대로 (가운데로 내려오지 않음). 이보다 줄이 많아지면 그때만 늘어난다 (알림을 가리지 않기 위해).
    lbl_source = tk.Label(center_box, textvariable=source_var, justify='left', anchor='nw', fg='#333333', wraplength=700, height=NOTICE_LINES)
    lbl_source.grid(row=1, column=0, pady=(0, 2), sticky='ew')

    def tget(t):
        return t.get('1.0', 'end-1c')

    def align_text(t):
        t.tag_add('all', '1.0', 'end')
        t.tag_remove('vertical_center', '1.0', 'end')
        lines = tget(t).count('\n') + 1
        from tkinter.font import Font
        line_px = Font(root=dlg, font=t.cget('font')).metrics('linespace')
        pad = max(0, (int(t.cget('height')) - lines) * line_px // 2)
        t.tag_configure('vertical_center', spacing1=pad)
        t.tag_add('vertical_center', '1.0', '2.0')

    def tset(t, s):
        t.delete('1.0', 'end')
        t.insert('1.0', s)
        align_text(t)
        last[id(t)] = s

    def make_text(parent_w, field, width, on_change=None):
        _w, max_lines = journal_io.field_spec(field)
        t = tk.Text(parent_w, width=width, height=max_lines, wrap='none', undo=True, padx=1, font=edit_font)
        all_texts.append((t, field))
        t.configure(width=text_width_units(field))   # 칸 넓이 = 한 줄 글자 수만큼
        t.tag_configure('all', justify=align[field])
        last[id(t)] = ''
        cap = journal_io.field_spec(field)[0]
        def nlines():
            return int(t.index('end-1c').split('.')[0])
        def line_text(i):
            return t.get(f'{i}.0', f'{i}.end')
        def remove_blank_near(ref):
            """ref 줄 아래(없으면 위)에서 가장 가까운 빈 줄 하나를 없앤다. 없앴으면 True."""
            total = nlines()
            for i in list(range(ref + 1, total + 1)) + list(range(ref - 1, 0, -1)):
                if line_text(i).strip() == '':
                    if i < total:
                        t.delete(f'{i}.0', f'{i + 1}.0')
                    elif i > 1:
                        t.delete(f'{i - 1}.end', f'{i}.end')
                    else:
                        return False
                    return True
            return False
        def merge_near(ref):
            """줄 수가 넘칠 때: 이웃한 두 줄을 합쳐도 한 줄 폭 안에 들어가면 하나로 합친다.
            ref 줄(방금 나눈 아랫줄)부터 아래쪽을 먼저 보고, 없으면 위쪽을 본다. 합쳤으면 True."""
            total = nlines()
            for i in list(range(ref, total)) + list(range(ref - 2, 0, -1)):
                a, b = line_text(i), line_text(i + 1)
                sep = '' if (a == '' or b == '' or a.endswith(' ') or b.startswith(' ')) else ' '
                if journal_io.text_width(a + sep + b) <= cap + 1e-9:
                    t.delete(f'{i}.end', f'{i + 1}.0')
                    if sep:
                        t.insert(f'{i}.{len(a)}', ' ')
                    return True
            return False
        def make_room(ref):
            """줄 수가 최대를 넘었을 때 빈 줄을 없애거나 짧은 이웃 줄을 합쳐서 최대 줄 수 안으로 되돌린다."""
            while nlines() > max_lines:
                if not (remove_blank_near(ref) or merge_near(ref)):
                    return False
            return True
        def break_overflow():
            """한 줄 폭을 넘은 글자 바로 앞에 줄바꿈을 끼워 넣는다 (전체를 지우고 다시 쓰지 않으므로 커서·입력기 상태가 유지된다)."""
            for _ in range(500):
                pos = None
                for ln in range(1, nlines() + 1):
                    cur = ''
                    for k, ch in enumerate(line_text(ln)):
                        if cur and journal_io.text_width(cur + ch) > cap + 1e-9:
                            pos = (ln, k); break
                        cur += ch
                    if pos: break
                if not pos: return
                t.insert(f'{pos[0]}.{pos[1]}', '\n')
                if nlines() > max_lines:
                    make_room(pos[0] + 1)
        def check(_ev=None):
            break_overflow()
            v = tget(t)
            prob = journal_io.field_problem(v, field)
            if prob is None:
                last[id(t)] = v
                if status_var.get().endswith('입력되지 않았습니다.'):
                    status_var.set('')
            else:
                t.delete('1.0', 'end')
                t.insert('1.0', last[id(t)])
                t.mark_set('insert', 'end-1c')
                status_var.set(f"{prob} 입력되지 않았습니다.")
            t.see('insert')
            align_text(t)
            if on_change:
                on_change()
        def push_split():
            """Enter 를 줄 가운데에서 눌렀고 아래에 다음 줄이 있으면 줄을 새로 끼우지 않는다:
            커서 뒤의 글을 다음 줄 맨 앞으로 내리고, 원래 있던 다음 줄의 글은 빈칸 하나를 사이에 두고 그 오른쪽으로 민다.
            그래서 줄 수는 늘지 않는다. 밀려서 한 줄 폭을 넘는 글은 빈칸에서(없으면 폭이 차는 글자에서) 끊어 같은 방식으로 그 아래 줄로 내린다.
            줄 끝·줄 맨 앞에서 누르거나, 마지막 줄이거나, 밀다 보니 최대 줄 수를 넘으면 False (예전처럼 줄을 나눈다)."""
            row, col = (int(x) for x in t.index('insert').split('.'))
            total = nlines()
            if row >= total:
                return False
            ln = line_text(row)
            head, tail = ln[:col].rstrip(), ln[col:].lstrip()
            if not head or not tail:
                return False
            lines = [line_text(i) for i in range(1, total + 1)]
            lines[row - 1] = head
            nxt = lines[row]
            lines[row] = tail + (' ' + nxt.lstrip() if nxt.strip() else '')
            k = row
            while k < len(lines):
                s = lines[k]
                if journal_io.text_width(s) <= cap + 1e-9:
                    break
                cur, pos = '', len(s)
                for idx, ch in enumerate(s):
                    if cur and journal_io.text_width(cur + ch) > cap + 1e-9:
                        pos = idx
                        break
                    cur += ch
                cut = s.rfind(' ', 1, pos + 1)
                if cut > 0:
                    keep, rest = s[:cut].rstrip(), s[cut + 1:].lstrip()
                else:
                    keep, rest = s[:pos], s[pos:]
                lines[k] = keep
                if k + 1 < len(lines):
                    nx = lines[k + 1]
                    lines[k + 1] = rest + (' ' + nx.lstrip() if nx.strip() else '')
                else:
                    lines.append(rest)
                k += 1
            if len(lines) > max_lines:
                return False
            t.delete('1.0', 'end')
            t.insert('1.0', '\n'.join(lines))
            t.mark_set('insert', f'{row + 1}.0')
            return True
        def on_return(_ev=None):
            """Enter: 줄이 가득 차 있어도 글이 들어갈 자리가 있으면 줄을 나눈다.
            자리 = 빈 줄, 또는 합쳐도 한 줄 폭 안에 드는 이웃한 짧은 두 줄. 자리가 전혀 없을 때만 막는다."""
            if t.tag_ranges('sel'):
                t.delete('sel.first', 'sel.last')
            if push_split():
                t.see('insert'); check()
                return 'break'
            before, cur_idx = t.get('1.0', 'end-1c'), t.index('insert')
            t.insert('insert', '\n')
            if nlines() > max_lines:
                ref = int(t.index('insert').split('.')[0])
                if not make_room(ref):
                    t.delete('1.0', 'end'); t.insert('1.0', before)
                    t.mark_set('insert', cur_idx)
                    status_var.set(f"{journal_io._FIELD_LABEL[field]}은(는) {max_lines}줄까지만 쓸 수 있습니다. 줄을 나눌 자리가 없습니다.")
                    return 'break'
            t.see('insert'); check()
            return 'break'
        def on_tab(_ev=None):
            try:
                t.tk_focusNext().focus_set()
            except Exception:
                pass
            return 'break'
        check_of[t] = check                                            # [특수문자표]가 글자를 넣은 뒤에도 같은 검사를 하도록
        t.bind('<FocusIn>', lambda ev: last_focus.__setitem__('w', t), add='+')
        t.bind('<KeyPress>', lambda ev: t.after_idle(check), add='+')   # 글자가 들어간 직후에도 줄 넘김 검사 (한글 입력기 포함)
        t.bind('<FocusIn>', lambda ev: set_ime_font(t), add='+')       # 한글 조합 중 글자가 커 보이지 않게 입력기 글꼴을 칸 글꼴에 맞춘다
        t.bind('<FocusIn>', lambda ev: cell_focus_in(t), add='+')       # [첫문장 한글]: 1번 용무가 비어 있으면 한글로 시작, 그 뒤로는 사용자가 정한 한/영 상태 유지
        t.bind('<FocusOut>', lambda ev: cell_focus_out(t), add='+')
        t.bind('<KeyRelease>', check)
        if field in ('purpose', 'dest'):
            assist.attach_typo(t, field)
        if field == 'dest':
            assist.attach_suggest(t)
        t.bind('<<Paste>>', lambda ev: t.after_idle(check))
        t.bind('<Return>', on_return)
        t.bind('<Tab>', on_tab)
        return t

    main_row = tk.Frame(center_box)
    main_row.grid(row=2, column=0, pady=(2, 0))                  # sticky 없음 = 가운데 상자의 정가운데
    side = tk.Frame(main_row)                                    # 표 왼쪽 위부터 아래로: 승차자 -> 차량번호 -> 운전원
    side.pack(side='left', anchor='n', padx=(0, 12), pady=(36, 0))
    tk.Label(side, text="승차자", anchor='w').pack(anchor='w')
    t_rider = make_text(side, 'rider', 12)
    t_rider.pack(anchor='w', pady=(0, 10))
    tk.Label(side, text="차량번호", anchor='w').pack(anchor='w')
    t_car = make_text(side, 'car', 20)
    t_car.pack(anchor='w', pady=(0, 10))
    tk.Label(side, text="운전원", anchor='w').pack(anchor='w')
    t_driver = make_text(side, 'driver', 16)
    t_driver.pack(anchor='w')
    chk_open_all = tk.Checkbutton(side, text='모든 파일열기', variable=open_all_var, command=on_open_all)
    chk_open_all.pack(anchor='w', pady=(8, 0))                           # '오타 검사' 바로 위
    chk_typo = tk.Checkbutton(side, text='오타 검사', variable=typo_var, command=on_typo)
    chk_typo.pack(anchor='w', pady=(2, 0))
    chk_suggest = tk.Checkbutton(side, text='문장 자동생성', variable=suggest_var, command=on_suggest)
    chk_suggest.pack(anchor='w', pady=(2, 0))
    chk_first = tk.Checkbutton(side, text='한글 우선', variable=first_var, command=on_first)   # 문장 자동생성 바로 아래: 켜면 모든 글자 칸을 한글로 시작, 끄면 1번 용무만
    chk_first.pack(anchor='w', pady=(2, 0))
    sym_state = {'win': None}

    def symbol_target():
        """[특수문자표]가 글자를 넣을 칸의 이름 (마지막으로 클릭한 칸). 없으면 ''"""
        t = last_focus['w']
        for tt, fld in all_texts:
            if tt is t:
                return journal_io._FIELD_LABEL.get(fld, fld)
        return ''

    def insert_symbol(ch):
        """마지막으로 클릭한 입력 칸의 커서 자리(선택한 글자가 있으면 그 자리)에 글자를 넣고, 직접 칠 때와 같은 검사(줄 넘김·글자 수 제한)를 한다. (성공 여부, 안내 문구)"""
        t = last_focus['w']
        try:
            usable = t is not None and bool(t.winfo_exists()) and str(t.cget('state')) != 'disabled'
        except tk.TclError:
            usable = False
        if not usable:
            return False, "넣을 칸이 없습니다. 일지 입력 칸을 먼저 클릭하세요."
        before = tget(t)
        if t.tag_ranges('sel'):
            t.delete('sel.first', 'sel.last')
        t.insert('insert', ch)
        chk = check_of.get(t)
        if chk:
            chk()
        t.focus_force()                                                    # 이어서 바로 글자를 칠 수 있게 입력 칸으로 돌아온다
        if tget(t) == before:                                              # 글자 수·줄 수 제한 때문에 검사가 되돌렸다
            return False, status_var.get() or "글자 수 제한 때문에 넣지 못했습니다."
        return True, f"'{ch}' 을(를) {symbol_target() or '입력 칸'}에 넣었습니다."

    def on_symbols():
        w = sym_state['win']
        try:
            if w is not None and w.winfo_exists():
                w.deiconify()
                w.lift()
                return
        except tk.TclError:
            pass
        sym_state['win'] = journal_symbols.open_symbol_table(tk, ttk, dlg, btn_symbols, insert_symbol, symbol_target)

    btn_symbols = tk.Button(side, text='특수문자표', command=on_symbols)       # 문장 자동생성 바로 아래: 특수문자를 골라 입력 칸에 넣는다
    btn_symbols.pack(anchor='w', pady=(6, 0))
    area = tk.Frame(main_row)                                    # 표 영역: 위에서부터 [이전 장·다음 장·시간 기본값] -> 머리글 -> 표
    area.pack(side='left', anchor='n')
    page_row = tk.Frame(area)
    page_row.pack(side='top', pady=(0, 3))                       # 표 바로 위 정 가운데
    btn_prev = tk.Button(page_row, text="◀ 이전 장", width=10)
    btn_prev.pack(side='left')
    tk.Label(page_row, textvariable=page_var, width=24, font=('', 9, 'bold')).pack(side='left')
    btn_next = tk.Button(page_row, text="다음 장 ▶", width=10)
    btn_next.pack(side='left')
    btn_times = tk.Button(page_row, text="시간 기본값", width=10)
    btn_times.pack(side='left', padx=(16, 0))

    head_frame = tk.Frame(area, bg='#8C8C8C')            # 머리글: 표 위쪽 바깥에 따로 놓는다 (표 안에 붙이지 않고, 스크롤해도 고정)
    head_frame.pack(side='top', anchor='w', pady=(0, 3))
    body = tk.Frame(area)
    body.pack(side='top')
    canvas = tk.Canvas(body, width=820, height=330, highlightthickness=0)
    scroll = tk.Scrollbar(body, orient='vertical', command=canvas.yview)
    spacer = tk.Frame(body, width=17)                    # 스크롤바가 없을 때 그 자리를 비워 둔다: 스크롤바가 나타나고 사라져도 표의 폭·위치가 변하지 않는다
    canvas.configure(yscrollcommand=scroll.set)
    canvas.pack(side='left')
    scroll.pack(side='left', fill='y')
    grid = tk.Frame(canvas, bg='#8C8C8C')   # 칸 사이 틈으로 이 색이 보여 선이 된다
    canvas.create_window((0, 0), window=grid, anchor='nw')
    grid.bind('<Configure>', lambda ev: canvas.configure(scrollregion=canvas.bbox('all')))
    dlg.bind('<MouseWheel>', lambda ev: canvas.yview_scroll(int(-ev.delta / 120), 'units'))
    def pad_(r, c):
        """표 본체: 칸 사이에 1px 틈을 둬 바탕색(선 색)이 선으로 보이게 한다. 바깥 테두리도 1px."""
        return dict(padx=(1, 1 if c == 4 else 0), pady=(1 if r == 0 else 0, 1), sticky='nsew')
    head_font = _TkFont(root=dlg, family='맑은 고딕', size=ui['font'], weight='bold')
    for c_, txt_ in enumerate(("번호", "용 무", "경유지 및 목적지", "출발", "도착")):
        # 메인 화면의 [항목 / 설정값 / 기본값] 머리글과 같은 색·글꼴·테두리
        tk.Label(head_frame, text=txt_, font=head_font, bg='#DCE6F5', fg='#1F2F5C', relief='ridge', bd=2, pady=3).grid(
            row=0, column=c_, padx=(1, 1 if c_ == 4 else 0), pady=1, sticky='nsew')
    def sync_head(_ev=None):
        """머리글 칸 너비를 아래 표의 칸 너비에 맞춘다."""
        try:
            for c_ in range(5):
                head_frame.grid_columnconfigure(c_, minsize=grid.grid_bbox(c_, 0)[2])
        except tk.TclError:
            pass

    def put_entry(e, text):
        e.delete(0, 'end')
        if text:
            e.insert(0, text)

    row_entries, num_labels, dep_cells, arr_cells = [], [], [], []
    for i in range(n):
        lb = tk.Label(grid, text=str(i + 1), width=4, bg='white', font=edit_font)
        lb.grid(row=i, column=0, **pad_(i, 0))
        ep = make_text(grid, 'purpose', 14)
        ep.configure(bg='white', relief='flat', borderwidth=0, highlightthickness=0)
        ep.grid(row=i, column=1, **pad_(i, 1))
        et = make_text(grid, 'dest', 48, on_change=lambda: on_rows_changed())
        et.configure(bg='white', relief='flat', borderwidth=0, highlightthickness=0)
        et.grid(row=i, column=2, **pad_(i, 2))
        cf_d = tk.Frame(grid, bg='white'); cf_d.grid(row=i, column=3, **pad_(i, 3))
        ed = tk.Entry(cf_d, width=7, justify='center', relief='flat', bg='white', font=edit_font)
        ed.pack(expand=True, padx=4)
        ed.bind('<KeyRelease>', lambda ev, i=i: on_time_edit('dep', i))
        cf_a = tk.Frame(grid, bg='white'); cf_a.grid(row=i, column=4, **pad_(i, 4))
        ea = tk.Entry(cf_a, width=7, justify='center', relief='flat', bg='white', font=edit_font)
        ea.pack(expand=True, padx=4)
        ea.bind('<KeyRelease>', lambda ev, i=i: on_time_edit('arr', i))
        row_entries.append((ep, et)); num_labels.append(lb); dep_cells.append(ed); arr_cells.append(ea)

    grid.bind('<Configure>', sync_head, add='+')

    cells = [[ep_, et_, ed_, ea_] for (ep_, et_), ed_, ea_ in zip(row_entries, dep_cells, arr_cells)]   # 줄마다 [용무, 목적지, 출발, 도착]
    def ensure_visible(r):
        """r번 줄이 화면에서 잘려 있으면 그 줄이 보이도록 표를 스크롤한다."""
        try:
            region = canvas.bbox('all')
            if not region: return
            total, view = region[3] - region[1], canvas.winfo_height()
            if total <= view: return
            ref = cells[r][1]
            y0 = ref.winfo_rooty() - grid.winfo_rooty()
            h = ref.winfo_height()
            top = canvas.canvasy(0)
            if y0 < top + 2:
                new_top = y0 - 4
            elif y0 + h > top + view - 2:
                new_top = y0 + h - view + 4
            else:
                return
            canvas.yview_moveto(max(0, new_top) / total)
        except tk.TclError:
            pass
    def goto(r, c, how):
        """r줄 c칸으로 커서를 옮긴다. 줄 번호가 이 장 밖이면 이전/다음 장으로 넘어간다. 옮겼으면 True."""
        if r < 0:
            if state['page'] == 0: return False
            save_page(); show_page(state['page'] - 1); r = n - 1
        elif r >= n:
            if state['page'] + 1 >= len(pages): return False
            save_page(); show_page(state['page'] + 1); r = 0
        w = cells[r][c]
        w.focus_set()
        if isinstance(w, tk.Text):
            w.mark_set('insert', 'end-1c' if how == 'end' else ('end-1c linestart' if how == 'up' else '1.0'))
            w.see('insert')
        else:
            w.icursor('end' if how == 'end' else 0)
        ensure_visible(r)
        return True
    tab_chain = {'anchor': None, 'pos': None, 'pending': False, 'n': 0}   # 엑셀처럼: 처음 글을 쓴 칸에서 Tab 으로 옆 칸들을 지나 왔을 때, 아래로 가면 '처음 칸'의 아래로 간다
    pos_of = {}                                                        # 칸(위젯) -> (줄, 열)
    def chain_clear():
        tab_chain['anchor'] = tab_chain['pos'] = None
        tab_chain['pending'] = False
    def on_tab_press(ev):
        """표의 칸에서 Tab 을 누른 순간: Tab 으로 이어 온 칸이면 처음 칸을 그대로 두고, 아니면 지금 칸을 처음 칸으로 삼는다."""
        p = pos_of.get(ev.widget)
        if p is None:
            return None
        if not (tab_chain['anchor'] is not None and tab_chain['pos'] == p):
            tab_chain['anchor'] = p
        tab_chain['pos'] = p
        tab_chain['pending'] = True
        tab_chain['n'] += 1
        n_ = tab_chain['n']
        dlg.after(120, lambda: tab_chain.update(pending=False) if tab_chain['n'] == n_ else None)   # Tab 이 표 밖으로 갔다면 '탭으로 도착' 표시를 거둔다
        return None
    def on_shift_tab(_ev):
        chain_clear(); return None
    dlg.bind_class('JournalCell', '<Tab>', on_tab_press)
    dlg.bind_class('JournalCell', '<Shift-Tab>', on_shift_tab)
    try:
        dlg.bind_class('JournalCell', '<ISO_Left_Tab>', on_shift_tab)   # 리눅스용 Shift+Tab 이름: 윈도우 Tk 에는 없어서 건너뜀
    except tk.TclError:
        pass
    def bind_nav(w, r, c):
        """방향키: 칸 안에서는 글자·줄 이동, 칸의 끝에서는 이웃 칸(위·아래·좌·우)으로 이동."""
        is_text = isinstance(w, tk.Text)
        def selected():
            return bool(w.tag_ranges('sel')) if is_text else w.selection_present()
        def at_start():
            return (w.compare('insert', '==', '1.0') if is_text else w.index('insert') == 0) and not selected()
        def at_end():
            return (w.compare('insert', '>=', 'end-1c') if is_text else w.index('insert') >= len(w.get())) and not selected()
        def up(_ev):
            if is_text and int(w.index('insert').split('.')[0]) > 1: return None
            goto(r - 1, c, 'up'); return 'break'
        def down(_ev):
            if is_text and int(w.index('insert').split('.')[0]) < int(w.index('end-1c').split('.')[0]): return None
            a = tab_chain['anchor']
            if a is not None and tab_chain['pos'] == (r, c) and a[0] == r and a[1] != c:   # Tab 으로 옮겨 온 뒤 아래로: 처음 글을 쓴 칸의 바로 아래 칸으로
                chain_clear(); goto(r + 1, a[1], 'down'); return 'break'
            goto(r + 1, c, 'down'); return 'break'
        def left(_ev):
            if not at_start(): return None
            if c > 0: goto(r, c - 1, 'end')
            else: goto(r - 1, 3, 'end')
            return 'break'
        def right(_ev):
            if not at_end(): return None
            if c < 3: goto(r, c + 1, 'start')
            else: goto(r + 1, 0, 'start')
            return 'break'
        w.bind('<Up>', up); w.bind('<Down>', down); w.bind('<Left>', left); w.bind('<Right>', right)
        w.bind('<FocusIn>', lambda ev: ensure_visible(r), add='+')   # 마우스로 눌러도, 탭으로 옮겨도 그 칸이 보이게 스크롤
        def arrived(_ev):
            if tab_chain['pending'] and tab_chain['anchor'] is not None and tab_chain['anchor'][0] == r:
                tab_chain['pending'] = False; tab_chain['pos'] = (r, c)       # Tab 으로 같은 줄의 이 칸에 도착
            else:
                chain_clear()                                                 # 마우스·방향키 등 다른 방법으로 옮기면 처음 칸 기억을 버린다
        w.bind('<FocusIn>', arrived, add='+')
        pos_of[w] = (r, c)
        w.bindtags(('JournalCell',) + tuple(w.bindtags()))
    for r_, row_ in enumerate(cells):
        for c_, w_ in enumerate(row_):
            bind_nav(w_, r_, c_)

    help_text = ("칸마다 Enter 로 원하는 곳에서 아래 줄로 내려 쓸 수 있습니다. 한 줄 글자 수(칸의 넓이)와 줄 수(칸의 높이)를 넘으면 입력되지 않습니다. (영문·숫자·공백은 0.5자) 엑셀 칸의 글자 위치도 여기와 같습니다.\n"
                  "출발·도착은 모든 줄의 칸을 고칠 수 있습니다. 처음에는 출발이 첫 줄에, 도착이 마지막 목적지 줄에 있고 목적지를 더 쓰면 도착이 따라 내려가며, 다른 줄에 시간을 쓰면 쓴 대로 들어갑니다. [시간 기본값]은 처음 배치로 되돌립니다. 비우면 그 시간은 쓰지 않습니다.\n"
                  f"목적지가 {n}줄을 넘으면 [다음 장 ▶]으로 계속 입력하세요. 새로 만들 때는 1장 '2026-10-30(4474)', 2장 '2026-10-30(4474)-1' 순서로 저장됩니다. 기존 일지를 불러와 고치면 그 파일 이름 그대로 덮어씁니다.")
    # 표 아래 안내 영역도 같은 방식으로 자리를 고정한다: 저장 위치·저장 파일(+덮어쓰기 알림) 2~3줄은 PREVIEW_LINES 줄, 상태 문구 1줄은 STATUS_LINES 줄.
    # 알림이 2개였다 3개였다 해도 아래 버튼들이 위아래로 움직이지 않는다.
    notice_box = tk.Frame(center_box)                                      # 크기가 고정된 알림 자리: 안의 글이 늘고 줄어도 이 틀의 높이는 그대로라 아래 버튼이 움직이지 않는다
    notice_box.grid(row=3, column=0, rowspan=2, pady=(2, 0), sticky='ew')
    notice_box.pack_propagate(False)
    lbl_preview = tk.Label(notice_box, textvariable=preview_var, justify='left', anchor='nw', fg='#1F2F5C', wraplength=700)
    lbl_preview.pack(side='top', fill='x', anchor='nw')
    lbl_status = tk.Label(notice_box, textvariable=status_var, justify='left', anchor='nw', fg='#1F6FEB', font=('', 9, 'bold'), wraplength=700)
    lbl_status.pack(side='top', fill='x', anchor='nw', pady=(2, 0))
    fit_job = {'id': None}

    def refit_all(*_a):
        """알림 틀의 높이를 정한다: 평소에는 NOTICE_AREA_LINES 줄 높이로 고정, 글이 그보다 길 때만 필요한 만큼 키운다 (마지막 줄이 잘리지 않게)."""
        fit_job['id'] = None
        try:
            lbl_preview.update_idletasks()
            lh = max(1, _TkFont(root=dlg, font=lbl_preview.cget('font')).metrics('linespace'))
            need = lbl_preview.winfo_reqheight() + lbl_status.winfo_reqheight() + 2
            want = max(NOTICE_AREA_LINES * lh + 6, need)
            if int(notice_box.cget('height')) != want:
                notice_box.config(height=want)
                try:
                    dlg.after_idle(fit_table)                               # 틀이 커지면 표 높이를 줄여 아래 버튼이 가려지지 않게
                except NameError:
                    pass
        except tk.TclError:
            pass

    def schedule_refit(*_a):
        if fit_job['id'] is None:
            try:
                fit_job['id'] = dlg.after_idle(refit_all)
            except tk.TclError:
                pass
    preview_var.trace_add('write', schedule_refit)
    status_var.trace_add('write', schedule_refit)
    refit_all()
    bar = tk.Frame(dlg)
    bar.grid(row=9, column=0, columnspan=4, padx=14, pady=6, sticky='ew')
    btn_save = tk.Button(bar, text="저장", width=10); btn_save.pack(side='left')
    btn_clear = tk.Button(bar, text="용무·목적지 지우기", width=18); btn_clear.pack(side='left', padx=(10, 0))
    btn_close = tk.Button(bar, text="닫기", width=10, command=dlg.destroy); btn_close.pack(side='right')
    btn_folder = tk.Button(bar, text="폴더 열기", command=lambda: open_save_folder())
    btn_folder.pack(side="left", padx=(10, 4))
    btn_open = tk.Button(bar, text="파일 열기", command=lambda: open_save_files())
    btn_open.pack(side="left", padx=(0, 8))
    buttons = (btn_help, btn_settings, btn_folder, btn_open, btn_save, btn_clear, btn_cal, chk_exist, chk_open_all, btn_day_prev, btn_day_next, btn_prev, btn_next, btn_times, btn_close)

    def busy(text):
        status_var.set(text)
        for b in buttons: b.config(state='disabled')
        dlg.config(cursor='watch'); dlg.update()

    def idle():
        status_var.set('')
        for b in buttons: b.config(state='normal')
        dlg.config(cursor='')

    def cur_date():
        d = parse_pin_date(str(e_date.get()).strip(), str(date.today().year))
        if not d: return None
        y, m, dd = (int(x) for x in d.split('-'))
        return date(y, m, dd)

    def set_entry(e, text):
        e.delete(0, 'end'); e.insert(0, text)

    def normalize_date():
        """날짜 칸을 YYYY-MM-DD 로 고쳐 쓴다. '1-3'은 현재 연도로 해석한다."""
        d = cur_date()
        if d is not None:
            txt = d.strftime('%Y-%m-%d')
            if e_date.get().strip() != txt: set_entry(e_date, txt)
        return d

    def save_page(): pages[state['page']] = [(tget(ep), tget(et)) for ep, et in row_entries]
    def all_rows():
        save_page(); return [r for pg in pages for r in pg]
    def auto_pos(kind, rows):
        if kind == 'dep': return 0
        k, idx = journal_io.arrival_position(rows); return k * n + idx
    def eff(kind, rows=None):
        if tman[kind] is None: return {auto_pos(kind, rows if rows is not None else all_rows()): tdef[kind]} if tdef[kind] else {}
        return {g: t for g, t in tman[kind].items() if t}
    def refresh_time_cells():
        rows = all_rows()
        for kind, cells in (('dep', dep_cells), ('arr', arr_cells)):
            vals = eff(kind, rows)
            for i, c in enumerate(cells): put_entry(c, vals.get(state['page'] * n + i, ''))
    def on_time_edit(kind, i):
        cells = dep_cells if kind == 'dep' else arr_cells
        g, text = state['page'] * n + i, cells[i].get().strip()
        if text == eff(kind).get(g, ''):     # Tab·방향키·Shift 처럼 글자가 바뀌지 않은 키는 수정으로 보지 않는다 (자동 배치가 수동으로 바뀌어 도착 시간이 멈추는 문제 방지)
            return
        if tman[kind] is None:
            pos = auto_pos(kind, all_rows())
            if g == pos:
                tdef[kind] = text
            else:
                dct = {pos: tdef[kind]} if tdef[kind] else {}
                if text: dct[g] = text
                else: dct.pop(g, None)
                tman[kind] = dct
        elif text: tman[kind][g] = text
        else: tman[kind].pop(g, None)
        refresh_preview()
    def on_times_default():
        tdef['dep'], tdef['arr'] = journal_io.cfg('JOURNAL_DEP_DEFAULT'), journal_io.cfg('JOURNAL_ARR_DEFAULT')
        tman['dep'] = tman['arr'] = None; refresh_time_cells(); refresh_preview()
    def time_list():
        rows = all_rows(); a, b = eff('dep', rows), eff('arr', rows)
        return [(a.get(g, ''), b.get(g, '')) for g in range(len(rows))]
    def on_rows_changed(): refresh_time_cells(); refresh_preview()

    def show_page(k):
        """장 변경 때는 반드시 캔버스를 먼저 맨 위로 되감고, 새 장 1번 줄부터 보이게 한다."""
        state['page'] = k
        canvas.yview_moveto(0)                                              # 이전 장 스크롤 위치가 남지 않게, 내용 표시 전에 먼저 맨 위로
        for i, (ep, et) in enumerate(row_entries):
            tset(ep, pages[k][i][0]); tset(et, pages[k][i][1])
            num_labels[i].config(text=str(k * n + i + 1))
        page_var.set(f"{k + 1} / {len(pages)} 장")
        refresh_time_cells(); refresh_preview()
        canvas.yview_moveto(0)                                              # 새 내용의 scrollregion 갱신 뒤에도 맨 위 확인

    def page_has_content(k): return any(p.strip() or t.strip() for p, t in pages[k])
    def rows_empty(): return not any(p.strip() or t.strip() for p, t in all_rows())
    def load_rows(rows):
        pages[:] = [list(c) for c in journal_io.split_files(rows)]
        show_page(0)
    def load_times(times):
        dep_d = {g: d for g, (d, _a) in enumerate(times) if d}
        arr_d = {g: a for g, (_d, a) in enumerate(times) if a}
        if not dep_d and not arr_d: return
        rows = all_rows()
        if set(dep_d) <= {auto_pos('dep', rows)} and set(arr_d) <= {auto_pos('arr', rows)}:
            tman['dep'] = tman['arr'] = None
            tdef['dep'] = dep_d.get(0, ''); tdef['arr'] = arr_d.get(auto_pos('arr', rows), '')
        else:
            tman['dep'], tman['arr'] = dict(dep_d), dict(arr_d)
        refresh_time_cells()
    def on_next():
        save_page(); k = state['page']
        if k + 1 >= len(pages):
            if not page_has_content(k):
                messagebox.showinfo("일지작성", "이 장이 비어 있어 다음 장을 만들지 않습니다. 먼저 이 장에 목적지를 입력하세요.", parent=dlg); return
            pages.append([('', '')] * n)
        show_page(k + 1)
    def on_prev():
        save_page()
        if state['page'] > 0: show_page(state['page'] - 1)
    def on_clear_rows():
        pages[:] = [[('', '')] * n]; state['names'] = None; show_page(0)
    def make_plan(car, d):
        return journal_io.build_plan(car, d, tget(t_car), tget(t_rider), all_rows(), sources=state['sources'], times=time_list(), names=state['names'], driver=tget(t_driver))

    def refresh_preview():
        car, d, src = cb_car.get().strip(), cur_date(), state['sources']
        if not car or d is None or src is None or src['source'] is None:
            preview_var.set(''); return
        plan = make_plan(car, d)
        if plan['target_dir']:
            names = ', '.join(f['filename'] for f in plan['files'])
            cells = journal_io.time_summary(plan)
            preview_var.set(f"저장 위치: {plan['target_dir']}\n저장 파일: {names}" + (f" (총 {plan['n_files']}개)" if plan['n_files'] > 1 else '')
                            + ("\n※ 같은 이름 파일이 이미 있습니다. 저장하면 같은 이름으로 덮어씁니다." if plan['exists'] else ''))

    declined = set()                                                # 폴더를 만들지 않겠다고 답한 차량번호 (차량을 다시 고르거나 [일지 저장]을 누르면 다시 묻는다)
    def ask_create_folder(car):
        """일지 폴더 아래에 차량 폴더가 없을 때 새로 만들지 묻는다. 만들었으면 True."""
        path = journal_io.new_car_folder_path(car)
        if not messagebox.askyesno("일지작성 - 차량 폴더",
                f"일지 폴더 '{settings.TARGET_BASE_DIR}' 아래에서 차량번호 '{car}' 가 이름에 들어간 폴더를 찾지 못했습니다.\n\n"
                f"새 폴더를 만들까요?\n만들 폴더: {path}\n\n"
                "※ 차량번호가 틀리지 않았는지 먼저 확인하세요.\n"
                "※ 새 폴더에는 기준이 될 일지가 없습니다. 첫 일지는 양식 파일을 복사해 넣어야 저장할 수 있습니다.", parent=dlg):
            declined.add(car); return False
        try:
            made = journal_io.create_car_folder(car)
        except fillup_io.FillupError as err:
            messagebox.showerror("일지작성 - 차량 폴더", str(err), parent=dlg); declined.add(car); return False
        print(f"[안내] 일지작성: 차량 폴더를 만들었습니다: {made}")
        status_var.set(f"차량 폴더를 만들었습니다: {made}")
        return True

    def refresh_sources(force=False):
        car, d = cb_car.get().strip(), normalize_date()
        if not car:
            source_var.set("차량번호를 입력하거나 고르세요."); lbl_source.config(fg='#333333'); return False
        if d is None:
            source_var.set(f"날짜 '{e_date.get().strip()}' 형식이 올바르지 않습니다. (예: 2026-10-30 / 10-30) 달력으로 고를 수도 있습니다."); lbl_source.config(fg='#C00000'); return False
        err = None
        try: src = journal_io.find_sources(car, d)
        except journal_io.CarFolderMissing as e:
            err = e
            if car not in declined and ask_create_folder(car):                      # 폴더가 없으면 만들지 묻고, 만들었으면 다시 찾는다
                try: src, err = journal_io.find_sources(car, d), None
                except fillup_io.FillupError as e2: err = e2
        except fillup_io.FillupError as e:
            err = e
        if err is not None:
            state['sources'], state['key'] = None, None
            msg = str(err) + ("\n※ 새 폴더를 만들려면 [일지 저장]을 누르거나 차량번호를 다시 고르세요." if isinstance(err, journal_io.CarFolderMissing) else '')
            source_var.set(msg); lbl_source.config(fg='#C00000'); preview_var.set(''); return False
        if state['key'] != (car, d): state['names'] = None
        state['sources'], state['key'] = src, (car, d)
        s, from_same = journal_io.header_source(src)               # 작성 날짜에 일지가 있으면 그 일지, 없으면(빈 문서) 바로 앞 일지
        if s is None:
            source_var.set(f"기준이 될 일지가 없습니다. (차량 폴더: {src['folder']})"); lbl_source.config(fg='#C00000'); preview_var.set(''); return False
        if force or state['loaded'] != s['path']:
            try: hdr = journal_io.read_header(s['path'])
            except fillup_io.FillupError as e: source_var.set(str(e)); lbl_source.config(fg='#C00000'); return False
            car_text = journal_io.fit_loaded(hdr['car'], 'car') if hdr['car'] else ''
            rider_text = journal_io.fit_loaded(hdr['rider'], 'rider') if hdr['rider'] else ''
            driver_text = journal_io.fit_loaded(hdr.get('driver', ''), 'driver') if hdr.get('driver') else ''
            tset(t_car, car_text); tset(t_rider, rider_text); tset(t_driver, driver_text); state['loaded'] = s['path']
            note = ("작성 날짜 일지의 " if from_same else "바로 앞 일지의 ") + "기본 내용을 불러왔습니다."
            if car_text != hdr['car'] or rider_text != hdr['rider'] or driver_text != hdr.get('driver', ''):
                note += "\n※ 칸 폭보다 긴 줄은 엑셀에서 자동 줄 바꿈으로 보이던 모양대로 나눠 보여 줍니다."
            over = [p for p in (journal_io.field_problem(car_text, 'car') if car_text else None, journal_io.field_problem(rider_text, 'rider') if rider_text else None, journal_io.field_problem(driver_text, 'driver') if driver_text else None) if p]
            if over: note += "\n※ 불러온 값이 칸 제한을 넘습니다. 줄 수를 줄여 주세요: " + " / ".join(over)
        else:
            note = "입력한 차량번호·승차자·운전원을 그대로 둡니다."
        extra = ''
        if src['same']:
            names = journal_io.same_names(src['same'])
            names_text = ', '.join(names)
            do_load = rows_empty() or force
            if do_load:
                rows_raw = journal_io.read_same_rows(src['same'])
                rows_loaded = journal_io.fit_loaded_rows(rows_raw)
                times_loaded = journal_io.read_same_row_times(src['same'])
                state['names'] = names                                               # 기존 파일 이름을 기억해 같은 이름으로 덮어쓴다
                load_rows(rows_loaded); load_times(times_loaded)
                extra = f"\n※ 같은 날짜({d}) 일지({names_text})에서 용무·목적지를 불러왔습니다."
                errs, _w = journal_io.check_rows(all_rows())
                if errs: extra += "\n※ 불러온 내용 중 칸 제한을 넘는 줄이 있습니다. 저장 전에 고쳐 주세요: " + " / ".join(errs[:3])
            else:
                extra = f"\n※ 같은 날짜({d}) 일지({names_text})가 있습니다. 저장하면 같은 이름으로 덮어씁니다."
        source_var.set(("작성 날짜 일지: " if from_same else "기준 일지(바로 앞): ") + f"{s['filename']} ({s['date']}) - {note}{extra}")
        lbl_source.config(fg='#B26A00' if src['same'] else '#333333')
        refresh_preview()
        return True

    def set_next_date():
        """작성 날짜 = 이 차량의 마지막 작성 일지 날짜의 다음날."""
        car = cb_car.get().strip()
        if not car: return
        try: last_d = journal_io.last_journal_date(car)
        except Exception: last_d = None
        if last_d:
            set_entry(e_date, (last_d + timedelta(days=1)).strftime('%Y-%m-%d'))
    def _dk_log(msg):
        """날짜 변경 처리 기록(journal_datekeep.log, 이 파일과 같은 폴더). 확인창이 왜 안 뜨는지 알아낼 때만 쓰며, 실패해도 무시한다."""
        try:
            with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'journal_datekeep.log'), 'a', encoding='utf-8') as f:
                f.write(time.strftime('%Y-%m-%d %H:%M:%S ') + msg + '\n')
        except Exception:
            pass
    def snap():
        """지금 입력 내용의 지문(행 + 차량·승차자·운전원 + 시간 입력). 저장·불러오기 직후의 지문과 비교해 '손댄 내용'이 있는지 알아낸다."""
        return (tuple(all_rows()), tget(t_car), tget(t_rider), tget(t_driver), repr(tman), repr(tdef))
    def mark_clean():
        """지금 상태를 '저장했거나 불러온 그대로'로 기록하고, 이 내용이 속한 (차량, 날짜)(shown)도 기억한다.
        차량번호가 아직 비어 있어도(직접 입력할 예정) 날짜는 기억한다. (기준 일지를 못 찾아 state['key'] 가 비어 있어도 '어느 날짜의 내용인지' 알 수 있게)"""
        try:
            state['ack'] = False                                      # 저장하거나 불러온 그대로가 됐으니, 날짜 변경 확인을 다시 처음부터 한다
            state['clean'] = snap()
            sd = cur_date()
            if sd is not None: state['shown'] = (cb_car.get().strip(), sd)
        except tk.TclError: pass
    def has_unsaved():
        """저장하거나 불러온 뒤 손댄 입력(행)이 남아 있는가. 행이 모두 비어 있으면 False."""
        if rows_empty(): return False
        base = state.get('clean')
        return base is None or snap() != base
    asking = {'on': False}                                          # 확인창이 떠 있는 동안 날짜 칸의 포커스 이동 등으로 같은 확인창이 또 뜨지 않게
    def apply_date_change():
        """차량번호·날짜가 바뀌면 그 날짜의 일지 내용(있으면)으로 자동 갱신한다.
        단, 저장하지 않은 입력이 있으면 지우기 전에 묻는다: [예] 입력한 내용을 두고 날짜만 바꿈 / [아니오] 지우고 새 날짜 내용 불러오기 / [취소] 원래대로.
        기준 일지가 없어서(일지 파일 없음, 차량 폴더 없음) state['key'] 가 비어 있는 때, 차량번호를 직접 입력해 고른 이벤트가 없던 때에도 같은 방식으로 지킨다."""
        if asking['on']: return
        try:
            car, d = cb_car.get().strip(), normalize_date()
            if not car or d is None or state['key'] == (car, d):
                _dk_log(f"건너뜀 car={car!r} date={d} key={state['key']} shown={state.get('shown')}"); return
            if state['key'] is None and state.get('shown') == (car, d) and has_unsaved():   # 같은 날짜를 다시 확인하는 것뿐이면 입력을 지우지도 다시 읽지도 않는다
                _dk_log(f"같은 날짜 재확인: 입력 보호 car={car!r} date={d}"); return
            base = state['key'] or state.get('shown')                # 지금 입력 내용이 속한 (차량, 날짜)
            unsaved = has_unsaved()
            _dk_log(f"처리 car={car!r} date={d} key={state['key']} shown={state.get('shown')} base={base} unsaved={unsaved} rows_empty={rows_empty()}")
            keep = False
            if not unsaved:
                state['ack'] = False                                  # 입력이 없어졌으면(지웠거나 저장했으면) 다음 입력부터 다시 묻는다
            if unsaved and base != (car, d) and state.get('ack'):
                keep = True                                           # 이 입력은 이미 [예] 로 확인했다: 같은 건은 다시 묻지 않고 그대로 두고 날짜만 바꾼다
                _dk_log(f"이미 확인한 입력: 묻지 않고 그대로 둠 car={car!r} date={d}")
            elif unsaved and base != (car, d):
                old_car, old_d = base if base is not None else ('', d)
                old_txt, new_txt = old_d.strftime('%Y-%m-%d'), d.strftime('%Y-%m-%d')
                what = (f"날짜를 {old_txt} -> {new_txt} 로 바꾸려고 합니다." if car == old_car
                        else f"차량번호 {old_car or '(비어 있음)'} -> {car}, 날짜 {old_txt} -> {new_txt} 로 바꾸려고 합니다.")
                asking['on'] = True
                try:
                    ans = messagebox.askyesnocancel("일지작성 - 날짜 변경",
                        f"입력해 둔 내용이 있고, 아직 저장하지 않았습니다.\n{what}\n\n"
                        f"[예]  입력한 내용을 그대로 두고 {new_txt} 로 바꿉니다. (이 날짜로 저장할 수 있음)\n"
                        f"[아니오]  입력한 내용을 지우고 {new_txt} 일지 내용을 불러옵니다.\n"
                        f"[취소]  {old_txt} 로 되돌립니다.", icon='warning', parent=dlg)
                finally:
                    asking['on'] = False
                _dk_log(f"확인창 답={ans}")
                if ans is None:
                    if old_car: cb_car.set(old_car)                 # 원래 차량번호가 비어 있었다면(직접 입력 중) 입력한 차량번호는 그대로 둔다
                    set_entry(e_date, old_txt)
                    status_var.set(f"날짜 변경을 취소하고 {old_txt} 로 되돌렸습니다.")
                    return
                keep = bool(ans)
                if keep:
                    state['ack'] = True                               # 저장하거나 지우거나 불러올 때까지 이 입력에 대해서는 다시 묻지 않는다
            if keep:
                hdr = (tget(t_car), tget(t_rider), tget(t_driver)) if (base is None or car == base[0] or not base[0]) else None
                state['shown'] = (car, d)
                refresh_sources()                                   # 입력한 행은 그대로 두고 새 날짜의 기준 일지·같은 이름 파일 여부만 확인
                if hdr:                                             # 같은 차량이면 입력해 둔 차량·승차자·운전원 칸도 그대로 둔다
                    tset(t_car, hdr[0]); tset(t_rider, hdr[1]); tset(t_driver, hdr[2])
                refresh_time_cells(); refresh_preview()
                status_var.set(f"입력한 내용을 그대로 두고 {d.strftime('%Y-%m-%d')} 로 바꿨습니다. 저장하면 이 날짜 일지로 저장됩니다.")
                return
            pages[:] = [[('', '')] * n]
            state['names'] = None
            tdef['dep'], tdef['arr'] = journal_io.cfg('JOURNAL_DEP_DEFAULT'), journal_io.cfg('JOURNAL_ARR_DEFAULT')
            tman['dep'] = tman['arr'] = None
            show_page(0)
            status_var.set('')
            refresh_sources(force=True)
            mark_clean()
        except tk.TclError as e:
            _dk_log(f"TclError: {e}")
        except Exception:
            import traceback
            _dk_log("오류: " + traceback.format_exc())
            raise
    date_job = {'id': None}
    def on_date_typing(_ev=None):
        if date_job['id']: dlg.after_cancel(date_job['id'])
        if re.fullmatch(r'\d{4}-\d{2}-\d{2}', e_date.get().strip()):
            date_job['id'] = dlg.after(500, apply_date_change)
    def existing_dates(car):
        """이 차량 폴더에 일지가 있는 날짜 목록(오름차순, 중복 없음). 폴더를 못 찾거나 읽지 못하면 None."""
        try:
            folder = engine.find_car_folder(car)
            if not folder:
                return None
            items = engine.collect_log_files(folder, car, str(date.today().year))
            return sorted({date(*(int(x) for x in it['date'].split('-'))) for it in items})
        except Exception:
            return None
    def shift_day(delta):
        """날짜를 하루씩 앞(-1)·뒤(+1)로 옮기고 그 날짜 내용으로 갱신한다.
        [일지 없는날 제외]에 v 표시가 있으면 일지가 없는 날짜는 건너뛰고, 그 방향에서 가장 가까운 '일지가 있는 날짜'로 바로 이동한다. (없으면 이동하지 않고 알려 준다)"""
        d = cur_date() or date.today()
        if only_exist_var.get():
            car = cb_car.get().strip()
            if not car:
                status_var.set("[일지 없는날 제외]를 쓰려면 먼저 차량번호를 고르세요.")
                return
            ds = existing_dates(car)
            if ds is None:
                status_var.set("차량 일지 폴더를 읽지 못해 하루씩 이동합니다.")
            else:
                cand = [x for x in ds if x > d] if delta > 0 else [x for x in ds if x < d]
                if not cand:
                    status_var.set(f"{d.strftime('%Y-%m-%d')} {'이후' if delta > 0 else '이전'}에 일지가 있는 날짜가 없습니다.")
                    return
                nd = min(cand) if delta > 0 else max(cand)
                status_var.set('')
                set_entry(e_date, nd.strftime('%Y-%m-%d'))
                apply_date_change()
                return
        try: nd = d + timedelta(days=delta)
        except OverflowError: return
        set_entry(e_date, nd.strftime('%Y-%m-%d'))
        apply_date_change()

    def on_calendar():
        picked = pick_date(tk, dlg, cur_date())
        if picked:
            set_entry(e_date, picked.strftime('%Y-%m-%d')); apply_date_change()

    def on_save(_ev=None):
        car, d = cb_car.get().strip(), normalize_date()
        declined.discard(car)                                      # 저장하려는 것이니 차량 폴더가 없으면 만들지 다시 묻는다
        if not car:
            messagebox.showwarning("일지작성", "차량번호를 입력하거나 고르세요.", parent=dlg); return
        if d is None:
            messagebox.showwarning("일지작성", f"날짜 '{e_date.get().strip()}' 형식이 올바르지 않습니다. (예: 2026-10-30 / 10-30)", parent=dlg); return
        if state['key'] != (car, d) or state['sources'] is None:
            if not refresh_sources():
                messagebox.showerror("일지작성", source_var.get() or "기준 일지를 찾지 못했습니다.", parent=dlg); return
        try: state['sources'] = journal_io.find_sources(car, d)   # 저장 직전에 같은 날짜 일지를 다시 찾아 그 파일에 덮어쓴다
        except fillup_io.FillupError: pass
        plan = make_plan(car, d)
        if plan['errors']:
            messagebox.showerror("일지작성 - 저장할 수 없습니다", "\n".join(plan['errors']), parent=dlg); return
        blocked = [(f['target_path'], _save_blocker(f['target_path'])) for f in plan['files']]      # 저장할 파일(경로+파일명)이 열려 있는지만 본다
        blocked = [(p, why) for p, why in blocked if why]
        if blocked:
            messagebox.showwarning("일지작성 - 저장할 수 없습니다", _blocked_text(blocked), parent=dlg); return
        msg = journal_io.plan_text(plan)
        if plan['warnings']: msg += "\n\n[주의]\n" + "\n".join("· " + w for w in plan['warnings'])
        msg += "\n\n이대로 저장할까요?"
        if not messagebox.askyesno("일지 저장 확인", msg, parent=dlg, icon='warning' if plan['warnings'] else 'question'): return
        # (예전의 '엑셀이 켜져 있으면 막는' 점검은 일지 저장에서 뺐다: 위에서 저장할 파일이 열려 있는지만 본다)
        t0 = time.monotonic(); busy(f"일지 {plan['n_files']}개를 저장하는 중..." + ("" if holder.alive else " (처음에는 엑셀을 준비하느라 몇 초 걸립니다)"))
        try: paths, backups = journal_io.create_journal(plan, holder=holder)
        except fillup_io.FillupError as e:
            idle(); messagebox.showerror("일지작성 - 저장 실패", str(e), parent=dlg); return
        except Exception as e:
            idle(); messagebox.showerror("일지작성 - 저장 실패", f"저장 중 오류가 났습니다.\n{e}", parent=dlg); return
        t_made = time.monotonic()
        state['sources'], state['key'] = None, None
        refresh_sources()
        state['names'] = [os.path.basename(p) for p in paths]                      # 방금 저장한 파일을 이어서 고치면 같은 이름으로 덮어쓴다
        refresh_preview()
        mark_clean()                                                               # 저장한 그대로 기록: 이후 손대지 않으면 날짜를 바꿀 때 묻지 않는다
        t_done = time.monotonic()
        idle()
        timing_text = f"걸린 시간 {t_done - t0:.1f}초 (확인 창을 기다린 시간 제외)"
        print(f"[안내] 일지작성: {car} {d} -> {len(paths)}개 저장 " + ' / '.join(paths) + f" / {timing_text}")
        messagebox.showinfo("일지작성", f"저장했습니다. ({len(paths)}개)\n\n" + "\n".join(paths) + (f"\n\n옛 파일 백업:\n" + "\n".join(backups) if backups else '') + "\n\n" + timing_text, parent=dlg)

    btn_cal.config(command=on_calendar)
    btn_save.config(command=on_save)
    btn_clear.config(command=on_clear_rows)
    btn_prev.config(command=on_prev)
    btn_next.config(command=on_next)
    btn_times.config(command=on_times_default)
    def go_purpose():
        """차량번호를 고른 뒤 1번 줄 용무 칸으로 커서를 옮겨 바로 글자를 칠 수 있게 대기한다. (확인 창이 떠 있거나 창이 닫혔으면 아무것도 하지 않는다)"""
        try:
            if asking['on']:
                return
            w = row_entries[0][0]
            w.focus_set()
            w.mark_set('insert', 'end-1c')
            w.see('insert')
        except Exception:
            pass
    def on_car_selected(_ev=None):
        declined.clear(); set_next_date(); apply_date_change()
        dlg.after(80, go_purpose)                                              # 목록이 닫히고 일지를 불러온 뒤에 옮긴다 (닫히는 목록이 포커스를 되가져가지 않게)
    cb_car.bind('<<ComboboxSelected>>', on_car_selected)
    e_date.bind('<Return>', lambda ev: apply_date_change())
    e_date.bind('<KeyRelease>', on_date_typing, add='+')
    btn_day_prev.config(command=lambda: shift_day(-1))
    btn_day_next.config(command=lambda: shift_day(1))

    def on_date_focus_out(_ev=None):
        try:
            d = normalize_date()
            if cb_car.get().strip() and d is not None and state['key'] != (cb_car.get().strip(), d): apply_date_change()
        except tk.TclError:
            pass
    e_date.bind('<FocusOut>', on_date_focus_out)
    def request_close(_ev=None):
        """닫기 버튼·Esc·창 오른쪽 위 X: 저장하지 않은 입력이 있으면 저장할지 묻고 닫는다.
        [예] 저장하고 닫기 (저장이 안 되면 닫지 않는다)  [아니오] 저장하지 않고 닫기  [취소] 닫지 않고 계속 작성. 입력이 없거나 저장한 그대로면 바로 닫는다."""
        if asking['on']:
            return 'break'
        try:
            dirty = has_unsaved()
        except tk.TclError:
            dirty = False
        if dirty:
            asking['on'] = True
            try:
                ans = messagebox.askyesnocancel("일지작성 - 닫기",
                    "저장하지 않은 입력이 있습니다.\n\n[예]  저장하고 닫습니다.\n[아니오]  저장하지 않고 닫습니다.\n[취소]  닫지 않고 계속 작성합니다.", icon='warning', parent=dlg)
            finally:
                asking['on'] = False
            if ans is None:
                return 'break'
            if ans:
                on_save()
                try:
                    if has_unsaved():                                      # 저장하지 않았거나(확인에서 아니오) 저장에 실패했으면 닫지 않는다
                        return 'break'
                except tk.TclError:
                    return 'break'
        try:
            dlg.destroy()
        except tk.TclError:
            pass
        return 'break'
    dlg.bind('<Escape>', request_close)
    dlg.protocol('WM_DELETE_WINDOW', request_close)                       # 창 오른쪽 위 X
    btn_close.config(command=request_close)
    page_var.set("1 / 1 장"); refresh_time_cells()
    dlg.update_idletasks()
    scroll_on = {'v': True}
    wrap_state = {'w': 0}
    def set_wrap():
        """안내문·미리보기·상태 줄의 줄바꿈 폭 = 표 덩어리의 폭. 글이 길어져도 그 줄들이 표보다 넓어지지 않으므로 창이 넓어지거나 표가 옆으로 밀리지 않는다."""
        try:
            w = max(500, int(main_row.winfo_reqwidth()))
            if w != wrap_state['w']:
                wrap_state['w'] = w
                for lb_ in (lbl_source, lbl_preview, lbl_status):
                    lb_.config(wraplength=w)
                schedule_refit()                                            # 줄바꿈 폭이 바뀌면 줄 수도 달라진다
        except tk.TclError:
            pass
    def layout_chrome():
        """표(캔버스) 말고 다른 것들(아래 버튼 포함)이 차지하는 높이."""
        others = dlg.winfo_reqheight() - main_row.winfo_reqheight()
        overhead = area.winfo_reqheight() - canvas.winfo_reqheight()
        return others, overhead
    def fit_table(_ev=None):
        """표 높이를 창 높이에 맞춘다. 12줄이 모두 들어가면 스크롤바 없이 전부 보이고, 창을 줄여 모자랄 때만 스크롤바가 나타난다.
        스크롤바가 없을 때도 그 자리는 비워 두므로(spacer) 스크롤바가 나타나고 사라져도 표의 폭과 위치는 그대로다."""
        try:
            table_h = grid.winfo_reqheight()
            others, overhead = layout_chrome()
            shown = dlg.winfo_ismapped() and dlg.winfo_height() > 50
            if shown:
                win_h = dlg.winfo_height()
            elif ui['win']:
                win_h = ui['win'][1]
            else:
                win_h = dlg.winfo_screenheight() - 100
            avail = max(120, win_h - others - overhead)
            h = min(table_h, avail)
            if int(canvas.cget('height')) != h or int(canvas.cget('width')) != grid.winfo_reqwidth():
                canvas.configure(width=grid.winfo_reqwidth(), height=h)
            need = table_h > avail
            if need and not scroll_on['v']:
                spacer.pack_forget(); scroll.pack(side='left', fill='y'); scroll_on['v'] = True
            elif not need:
                if scroll_on['v']:
                    scroll.pack_forget(); scroll_on['v'] = False
                    canvas.yview_moveto(0)
                try: spacer.configure(width=max(1, int(scroll.winfo_reqwidth())))
                except tk.TclError: pass
                spacer.pack(side='left', fill='y')
            set_wrap()
            sync_head()
        except tk.TclError:
            pass
    if ui['win']:
        dlg.geometry(f"{ui['win'][0]}x{ui['win'][1]}")
    dlg.update_idletasks()
    fit_table()
    dlg.update_idletasks()
    try:
        _o, _h = layout_chrome()
        dlg.minsize(min(dlg.winfo_reqwidth(), dlg.winfo_screenwidth()), _o + max(side.winfo_reqheight() + 44, _h + 120))
    except tk.TclError:
        pass
    dlg.bind('<Configure>', lambda ev: fit_table() if ev.widget is dlg else None, add='+')
    def _poll_fit():
        try:
            fit_table(); dlg.after(300, _poll_fit)
        except tk.TclError:
            pass
    dlg.after(300, _poll_fit)
    def keep_on_screen():
        """창이 화면 아래로 나가지 않도록 위로 올린다 (12줄이 모두 보이는 높이를 최대한 확보)."""
        try:
            m = re.match(r'(\d+)x(\d+)\+(-?\d+)\+(-?\d+)', dlg.geometry())
            if not m: return
            x, y = int(m.group(3)), int(m.group(4))
            hh = int(m.group(2)) if ui['win'] else dlg.winfo_reqheight()
            ny = max(0, min(y, dlg.winfo_screenheight() - hh - 100))
            if ny != y:
                dlg.geometry(f'+{x}+{ny}')
        except tk.TclError:
            pass

    # ---- 저장된 일지 확인: 저장 폴더 열기 / 저장 파일 열기 (지금 화면의 차량·날짜 기준)
    def _open_path(p):
        if hasattr(os, 'startfile'):
            os.startfile(p)                                              # Windows: 폴더는 탐색기, xlsx 는 엑셀로 열림
        else:
            subprocess.Popen(['xdg-open', p])
    def saved_info():
        """지금 화면의 차량·날짜에 저장된 일지 -> (날짜, 찾은 정보, 파일 경로 목록(장 순서)). 차량·날짜가 올바르지 않거나 폴더를 못 찾으면 None."""
        car, d = cb_car.get().strip(), normalize_date()
        if not car:
            messagebox.showwarning("일지작성", "차량번호를 입력하거나 고르세요.", parent=dlg); return None
        if d is None:
            messagebox.showwarning("일지작성", f"날짜 '{e_date.get().strip()}' 형식이 올바르지 않습니다. (예: 2026-10-30 / 10-30)", parent=dlg); return None
        try: src = journal_io.find_sources(car, d)
        except fillup_io.FillupError as e:
            messagebox.showerror("일지작성", str(e), parent=dlg); return None
        return d, src, [i['path'] for i in journal_io._sorted_same(src['same'])]
    def open_save_folder():
        """저장된 일지가 있는 폴더를 연다 (윈도우에서는 그 파일이 선택된 상태로). 이 날짜에 저장된 일지가 없으면 차량 일지 폴더를 연다."""
        r = saved_info()
        if r is None: return
        d, src, files = r
        try:
            if files and sys.platform == 'win32':
                subprocess.Popen(f'explorer /select,"{os.path.normpath(files[0])}"')   # 탐색기는 성공해도 종료 코드가 1이라 결과는 확인하지 않는다
            elif files:
                _open_path(os.path.dirname(files[0]))
            elif src.get('folder') and os.path.isdir(src['folder']):
                status_var.set(f"{d.strftime('%Y-%m-%d')} 에 저장된 일지가 없어 차량 일지 폴더를 열었습니다.")
                _open_path(src['folder'])
            else:
                messagebox.showinfo("일지작성", "열 수 있는 폴더가 없습니다.", parent=dlg)
        except OSError as e:
            messagebox.showerror("일지작성", f"폴더를 열지 못했습니다.\n{e}", parent=dlg)
    def open_save_files():
        """이 날짜에 저장된 일지 파일(여러 장이면 장 순서대로 모두)을 엑셀로 연다. 저장된 일지가 없으면 알려 준다."""
        r = saved_info()
        if r is None: return
        d, src, files = r
        if not files:
            messagebox.showinfo("일지작성", f"{d.strftime('%Y-%m-%d')} 에 저장된 일지가 없습니다. 먼저 [일지 저장]을 눌러 저장하세요.", parent=dlg); return
        if open_all_var.get():
            if len(files) > 3 and not messagebox.askyesno("일지작성", f"일지가 {len(files)}장입니다. 모두 여시겠습니까?", parent=dlg): return
        else:                                                                       # '모든 파일열기' 꺼짐: 지금 화면에 보이는 장(예: 2 / 3 장)의 파일만 연다
            pg = state['page']
            if pg >= len(files):
                messagebox.showinfo("일지작성", f"{pg + 1}장은 아직 저장되지 않았습니다. (저장된 일지: {len(files)}장) 먼저 [일지 저장]을 눌러 저장하세요.", parent=dlg); return
            files = [files[pg]]
        try:
            for p in files:
                _open_path(p)
        except OSError as e:
            messagebox.showerror("일지작성", f"파일을 열지 못했습니다.\n{p}\n{e}", parent=dlg); return
        status_var.set(f"일지 {len(files)}개를 열었습니다. 수정해서 저장하려면 엑셀에서 먼저 닫아 주세요.")

    # ---- 설정 창: 창 크기(자동/직접 지정)와 글자 크기. 저장해 두면 다음에 열 때도 적용된다.
    def apply_font(sz):
        edit_font.configure(size=sz)
        head_font.configure(size=sz)
        for t_, fld_ in all_texts:
            t_.configure(width=text_width_units(fld_))
            align_text(t_)
        dlg.update_idletasks()
        fit_table()
    def apply_window():
        if ui['win']:
            dlg.geometry(f"{ui['win'][0]}x{ui['win'][1]}")
        else:
            dlg.geometry('')
        dlg.update_idletasks()
        fit_table()
        keep_on_screen()
    def save_ui():
        try:
            cfg = storage._read_config()
            data = {}
            if ui['win']: data['width'], data['height'] = ui['win']
            if ui['font'] != 10: data['font'] = ui['font']
            if data: cfg['_journal_ui'] = data
            else: cfg.pop('_journal_ui', None)
            storage._write_config(cfg)
            return '저장했습니다. 다음에 일지 작성을 열 때도 적용됩니다.'
        except Exception as e:
            return f'이번 실행에만 적용했습니다. (저장 실패: {e})'
    def open_settings():
        st = tk.Toplevel(dlg)
        st.title("일지 작성 설정")
        st.transient(dlg)
        st.resizable(False, False)
        cur_w, cur_h = dlg.winfo_width(), dlg.winfo_height()
        mode_var = tk.StringVar(value='manual' if ui['win'] else 'auto')
        w_var = tk.StringVar(value=str((ui['win'] or (cur_w, cur_h))[0]))
        h_var = tk.StringVar(value=str((ui['win'] or (cur_w, cur_h))[1]))
        f_var = tk.StringVar(value=str(ui['font']))
        msg_var = tk.StringVar(value='')
        sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
        tk.Label(st, text="창 크기", font=head_font, anchor='w').grid(row=0, column=0, columnspan=4, padx=14, pady=(12, 2), sticky='w')
        tk.Radiobutton(st, text="자동 (표 12줄이 보이는 크기)", variable=mode_var, value='auto').grid(row=1, column=0, columnspan=4, padx=24, sticky='w')
        tk.Radiobutton(st, text="직접 지정", variable=mode_var, value='manual').grid(row=2, column=0, padx=(24, 4), sticky='w')
        tk.Label(st, text="가로").grid(row=2, column=1, sticky='e')
        sp_w = tk.Spinbox(st, from_=700, to=sw, increment=20, width=6, textvariable=w_var, justify='center')
        sp_w.grid(row=2, column=2, padx=(4, 8))
        tk.Label(st, text="세로").grid(row=3, column=1, sticky='e')
        sp_h = tk.Spinbox(st, from_=450, to=sh, increment=20, width=6, textvariable=h_var, justify='center')
        sp_h.grid(row=3, column=2, padx=(4, 8), pady=2)
        tk.Label(st, text=f"(px, 화면 {sw}x{sh})", fg='gray').grid(row=2, column=3, rowspan=2, sticky='w')
        def take_current():
            w_var.set(str(dlg.winfo_width())); h_var.set(str(dlg.winfo_height())); mode_var.set('manual')
        tk.Button(st, text="현재 크기 가져오기", command=take_current).grid(row=4, column=0, columnspan=3, padx=24, pady=(2, 6), sticky='w')
        tk.Label(st, text="글자 크기", font=head_font, anchor='w').grid(row=5, column=0, columnspan=4, padx=14, pady=(8, 2), sticky='w')
        tk.Label(st, text="입력 칸·표 글자 (8 ~ 16)").grid(row=6, column=0, columnspan=2, padx=(24, 4), sticky='w')
        tk.Spinbox(st, from_=8, to=16, width=4, textvariable=f_var, justify='center').grid(row=6, column=2, padx=(4, 8))
        tk.Label(st, textvariable=msg_var, fg='#1F6FEB', wraplength=380, justify='left').grid(row=7, column=0, columnspan=4, padx=14, pady=(8, 0), sticky='w')
        def do_apply(_ev=None):
            try:
                fsz = int(f_var.get())
                if not 8 <= fsz <= 16: raise ValueError('글자 크기는 8 ~ 16 사이로 입력하세요.')
                if mode_var.get() == 'manual':
                    ww, hh = int(w_var.get()), int(h_var.get())
                    if not (700 <= ww <= sw and 450 <= hh <= sh): raise ValueError(f'창 크기는 가로 700 ~ {sw}, 세로 450 ~ {sh} 사이로 입력하세요.')
                    ui['win'] = (ww, hh)
                else:
                    ui['win'] = None
            except ValueError as e:
                msg_var.set(str(e) if '입력' in str(e) else '숫자로 입력하세요.'); return
            if fsz != ui['font']:
                ui['font'] = fsz
                apply_font(fsz)
            apply_window()
            msg_var.set(save_ui())
        def do_reset():
            mode_var.set('auto'); f_var.set('10'); do_apply()
        bb = tk.Frame(st); bb.grid(row=8, column=0, columnspan=4, padx=14, pady=12, sticky='ew')
        tk.Button(bb, text="적용·저장", width=10, command=do_apply).pack(side='left')
        tk.Button(bb, text="기본값으로", width=10, command=do_reset).pack(side='left', padx=8)
        tk.Button(bb, text="닫기", width=8, command=st.destroy).pack(side='right')
        st.bind('<Escape>', lambda ev: st.destroy())
        _center_on_parent(st, dlg)
        try: st.grab_set()
        except tk.TclError: pass
        dlg.wait_window(st)
        try: dlg.grab_set()
        except tk.TclError: pass
    _center_on_parent(dlg, parent); keep_on_screen(); _schedule_fade_in(dlg)
    if cb_car.get(): set_next_date(); refresh_sources()
    mark_clean()                                                              # 처음 불러온 내용을 '불러온 그대로'로 기록
    (row_entries[0][0] if cb_car.get() else cb_car).focus_set()
    try: parent.wait_window(dlg)
    finally: holder.close()
