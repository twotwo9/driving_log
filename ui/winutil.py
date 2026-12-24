# -*- coding: utf-8 -*-
"""winutil.py - 화면 공통 도우미 (창 위치, 투명→나타나기, 글자 비율, 제목줄 색, 창 아이콘, 배너)

[역할] - 창 배치: 주 모니터 정중앙 배치(_place_on_primary), 메인 화면 정중앙 배치(_center_on_parent), 서브 모니터 지원
       - 부드럽게 나타내기/사라지기(_hide_until_ready, _schedule_fade_in, _fade_out), 그리는 동안 화면 고정(_FrozenRedraw)
       - 창 크기에 맞춰 글자 비율 조정(_fit_window_content), 비율 연동 글꼴(_sfont)
       - Windows 전용 꾸미기: 제목줄 색(_style_titlebar), 최소화 단추(_ensure_minimizable), 고해상도(_enable_dpi_awareness)
       - 화면 색(_apply_theme/_refresh_theme): 다크 모드·창 배경색 (화면 설정 > 다크모드)
       - 창 아이콘(_set_app_icon): 제목줄 왼쪽과 작업 표시줄(최소화했을 때 포함)에 🚗 아이콘 표시
       - 창 제목 글자(_title_text): 제목줄에는 이모지 없이 프로그램 이름만 (TITLE_WITH_EMOJI 로 바꿀 수 있음)
       - 제목 배너(🚗 프로그램 이름), 배너 그림·제목·부제목 꾸미기(_build_banner), 첫 화면 기억(_SETTINGS_UI), 마지막 창 위치(_LAST_WIN_POS)
[이 파일을 고치는 경우] 창이 뜨는 위치·방식, 부드러운 전환, 글자 크기 맞춤, 제목줄 모양·글자, 창 아이콘을 바꿀 때.
[불러다 쓰는 파일] widgets.py, 화면 파일들(ui_*.py), main.py
[이 파일이 부르는 파일] settings.py 만
"""
import os
import re
import sys
import time
import settings


# ========================================================================
# 14-0. 창 위치 도우미: 모든 창/메시지 박스를 "메인(주) 모니터"에 띄우고 활성화
# ========================================================================
def _primary_screen_size(root):
    """주 모니터 해상도(px). Windows 에서는 주 모니터가 항상 좌표 (0,0) 에서 시작한다."""
    try:
        import ctypes
        u = ctypes.windll.user32
        return int(u.GetSystemMetrics(0)), int(u.GetSystemMetrics(1))
    except Exception:
        return root.winfo_screenwidth(), root.winfo_screenheight()


def _enable_dpi_awareness():
    """고해상도(배율) 환경에서 좌표/크기를 실제 픽셀로 맞춤. 첫 Tk 창을 만들기 전에 한 번 호출."""
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


def _make_anchor_root(tk):
    """보이지 않는 1x1 기준 창을 주 모니터 한가운데에 만든다.
    messagebox(parent=root) 가 이 창을 기준으로 뜨므로 항상 주 모니터 가운데에서 활성화된다."""
    _enable_dpi_awareness()
    root = tk.Tk()
    sw, sh = _primary_screen_size(root)
    root.overrideredirect(True)
    root.attributes('-alpha', 0.0)
    root.attributes('-topmost', True)
    if _LAST_WIN_POS:
        root.geometry(f"1x1+{_LAST_WIN_POS[0] + 200}+{_LAST_WIN_POS[1] + 100}")
    else:
        root.geometry(f"1x1+{sw // 2}+{sh // 2}")
    root.update()
    root.lift()
    root.focus_force()
    return root


_LAST_WIN_POS = []             # [x, y] 마지막으로 열려 있던 창의 위치 (창을 옮기면 계속 갱신됨)


def _xy_int(token):
    """geometry 의 좌표 조각('+321', '+-1500', '-5')을 정수로 바꾼다."""
    return int(token.replace('+-', '-').replace('+', ''))


def _geometry_pos(win):
    """win.geometry() 문자열('WxH+X+Y')에서 (X, Y)를 읽는다. (모니터가 왼쪽/위에 있어 음수 좌표여도 동작)"""
    m = re.search(r'([+-]-?\d+)([+-]-?\d+)$', win.geometry())
    return (_xy_int(m.group(1)), _xy_int(m.group(2))) if m else None


def _hide_until_ready(win):
    """창을 만드는 동안 투명하게 두어, 크기·위치·글자가 조정되는 모습이 보이지 않게 한다."""
    try:
        _init_theme(win)                      # 다크 모드/창 색: 이 창에 새로 만드는 위젯이 처음부터 그 색이 되게
    except Exception:
        pass
    if settings.SMOOTH_WINDOW_OPEN:
        try:
            win.attributes('-alpha', 0.0)
        except Exception:
            pass


def _schedule_fade_in(win, delay=60, steps=6, interval=16):
    """창이 화면에 그려진 뒤(delay ms 후) 서서히 보이게 한다. 안전장치로 2초 뒤에는 반드시 완전히 보이게 한다."""
    if not settings.SMOOTH_WINDOW_OPEN:
        return

    def step(i):
        try:
            win.attributes('-alpha', i / steps)
            if i < steps:
                win.after(interval, lambda: step(i + 1))
        except Exception:                          # 그 사이 창이 닫혔으면 무시
            pass

    def force_visible():
        try:
            win.attributes('-alpha', 1.0)
        except Exception:
            pass
    try:
        win.after(delay, lambda: step(1))
        win.after(2000, force_visible)
    except Exception:
        force_visible()


USE_WINDOW_ICON = True      # True: 창 제목줄·작업 표시줄에 🚗 아이콘을 표시. False: 기본 아이콘
TITLE_WITH_EMOJI = False    # False: 창 제목줄에는 이모지 없이 프로그램 이름만 표시.  True: "🚗 프로그램 이름" (예전 모양)
_APP_ICON_CACHE = {}        # 그린 아이콘 그림을 한 번만 만들기 위한 보관 (PIL 그림 또는 False=그릴 수 없음)


def _keep_original_ui():
    """시험 전용 스위치. 환경변수 DRIVINGLOG_ORIGINAL_UI (또는 DRIVINGLOG_NO_ICON) 가 켜져 있으면 창 아이콘·제목 변경 기능을 끄고
    분리 전 원본과 똑같이 동작한다. (run_all_tests.py 가 자동으로 켠다. 평소에는 설정하지 않는다)"""
    return bool(os.environ.get('DRIVINGLOG_ORIGINAL_UI') or os.environ.get('DRIVINGLOG_NO_ICON'))


def _set_app_icon(win):
    """창(제목줄 왼쪽, 작업 표시줄, 최소화했을 때의 아이콘)의 아이콘을 🚗 로 바꾼다. 성공하면 True, 못 바꾸면 False(원래 아이콘 그대로).
    1) 프로그램 옆(또는 exe 안)에 car.ico 가 있으면 그것을 쓴다.  (make_car_icon.py 로 만든 파일)
    2) 없으면 settings.PROGRAM_EMOJI 를 컬러 그림으로 그려서 쓴다. (Pillow 와 Windows 의 컬러 이모지 글꼴 필요)
    한 번 성공하면 이 프로그램의 이후 창들(Toplevel)도 같은 아이콘을 기본으로 쓴다. 어떤 이유로든 실패해도 프로그램은 그대로 동작한다."""
    if not USE_WINDOW_ICON or _keep_original_ui():
        return False
    if getattr(win, '_app_icon_done', False):
        return True
    try:
        dirs = [getattr(sys, '_MEIPASS', None), settings._app_dir(), os.path.dirname(os.path.abspath(__file__))]
        ico = next((p for p in (os.path.join(d, 'car.ico') for d in dirs if d) if os.path.isfile(p)), None)
        if ico:
            try:
                win.iconbitmap(default=ico)
                win._app_icon_done = True
                return True
            except Exception:
                pass                                                            # car.ico 를 못 쓰면 아래의 이모지 그림으로 넘어간다
        img = _APP_ICON_CACHE.get('img')
        if img is None:
            from PIL import Image
            im, _why = _render_emoji_pil(settings.PROGRAM_EMOJI, 64)
            if im is None:
                img = False
            else:
                side = max(im.size)
                img = Image.new('RGBA', (side, side), (0, 0, 0, 0))             # 정사각형으로 맞춤 (가운데 정렬)
                img.paste(im, ((side - im.width) // 2, (side - im.height) // 2))
            _APP_ICON_CACHE['img'] = img
        if not img:
            return False
        from PIL import ImageTk
        photo = ImageTk.PhotoImage(img, master=win)
        win.iconphoto(True, photo)                                              # True: 이후에 만드는 창에도 같은 아이콘
        win._app_icon_ref = photo                                               # 그림이 사라지지 않도록 참조 유지
        win._app_icon_done = True
        return True
    except Exception:
        return False


def _style_titlebar(win):
    """Windows 의 창 제목줄을 검은 바탕 + 회색 글씨로 바꾼다. (운영체제가 그리는 부분이라 DWM 설정을 이용)
    - Windows 11: 바탕/글씨/테두리 색을 지정한 대로 적용
    - Windows 10(1809 이상): 어두운 제목줄(검정 계열, 글씨는 흰색)만 적용 - 글씨 색 지정은 지원되지 않음
    - 그 밖의 환경/실패: 아무것도 바꾸지 않음. 적용되면 True."""
    try:
        _apply_theme(win)                     # 다크 모드/창 색 (모든 창이 이 함수를 거치므로 여기서 한 번에 처리)
    except Exception:
        pass
    _set_app_icon(win)                        # 창 아이콘: 🚗 (모든 창이 이 함수를 거치므로 여기서 한 번에 처리)
    import sys
    if not settings.USE_DARK_TITLEBAR or sys.platform != 'win32':
        return False
    try:
        import ctypes
        from ctypes import wintypes
        win.update_idletasks()
        user32, dwmapi = ctypes.windll.user32, ctypes.windll.dwmapi
        user32.GetParent.restype = ctypes.c_void_p
        user32.GetParent.argtypes = [ctypes.c_void_p]
        hwnd = user32.GetParent(win.winfo_id()) or win.winfo_id()      # Tk 의 안쪽 창 -> 테두리/제목줄을 가진 바깥 창
        dwmapi.DwmSetWindowAttribute.argtypes = [ctypes.c_void_p, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]

        def set_attr(attr, value):
            v = ctypes.c_int(value)
            return dwmapi.DwmSetWindowAttribute(ctypes.c_void_p(hwnd), attr, ctypes.byref(v), ctypes.sizeof(v)) == 0

        colorref = lambda c: c[0] | (c[1] << 8) | (c[2] << 16)            # COLORREF = 0x00BBGGRR
        dark = set_attr(20, 1) or set_attr(19, 1)                         # 어두운 제목줄 (Windows 10/11)
        bg_ok = set_attr(35, colorref(settings.TITLEBAR_BG))                       # 제목줄 바탕색 (Windows 11)
        set_attr(36, colorref(settings.TITLEBAR_FG))                               # 제목줄 글씨색 (Windows 11)
        set_attr(34, colorref(settings.TITLEBAR_BORDER))                           # 테두리색 (Windows 11)
        user32.SetWindowPos.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_int, ctypes.c_int,
                                        ctypes.c_int, ctypes.c_int, ctypes.c_uint]
        user32.SetWindowPos(ctypes.c_void_p(hwnd), None, 0, 0, 0, 0, 0x0037)   # 제목줄 다시 그리기(FRAMECHANGED)
        return bool(dark or bg_ok)
    except Exception:
        return False


def _ensure_minimizable(win):
    """제목줄에 [최소화] 단추가 있고, 작업 표시줄에 버튼이 생기도록 창 속성을 보강한다. (Windows 전용, 실패해도 무시)
    최소화하면 작업 표시줄로 내려가고, 작업 표시줄 버튼을 누르면 다시 올라온다."""
    import sys
    if sys.platform != 'win32':
        return False
    try:
        import ctypes
        win.update_idletasks()
        user32 = ctypes.windll.user32
        user32.GetParent.restype = ctypes.c_void_p
        user32.GetParent.argtypes = [ctypes.c_void_p]
        user32.GetWindowLongW.restype = ctypes.c_long
        user32.GetWindowLongW.argtypes = [ctypes.c_void_p, ctypes.c_int]
        user32.SetWindowLongW.restype = ctypes.c_long
        user32.SetWindowLongW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_long]
        hwnd = ctypes.c_void_p(user32.GetParent(win.winfo_id()) or win.winfo_id())
        GWL_STYLE, GWL_EXSTYLE = -16, -20
        WS_MINIMIZEBOX, WS_SYSMENU = 0x00020000, 0x00080000
        WS_EX_APPWINDOW, WS_EX_TOOLWINDOW = 0x00040000, 0x00000080
        style = user32.GetWindowLongW(hwnd, GWL_STYLE)
        user32.SetWindowLongW(hwnd, GWL_STYLE, style | WS_MINIMIZEBOX | WS_SYSMENU)            # 최소화 단추 + 시스템 메뉴
        ex = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
        user32.SetWindowLongW(hwnd, GWL_EXSTYLE, (ex | WS_EX_APPWINDOW) & ~WS_EX_TOOLWINDOW)   # 작업 표시줄에 버튼 표시
        user32.SetWindowPos.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_int, ctypes.c_int,
                                        ctypes.c_int, ctypes.c_int, ctypes.c_uint]
        user32.SetWindowPos(hwnd, None, 0, 0, 0, 0, 0x0037)                                    # 제목줄 다시 그리기
        return True
    except Exception:
        return False


_INPUT_CLASSES = ('Entry', 'TEntry', 'TCombobox', 'Text', 'Spinbox', 'TSpinbox', 'Listbox')   # 글자를 입력하는 위젯


def _blur_on_background_click(win):
    """입력칸이 아닌 곳(배경·글자·버튼 등)을 클릭하면 입력 커서를 없앤다. (오타 방지)
    입력칸을 클릭하면 그대로 커서가 생긴다."""
    if getattr(win, '_blur_bound', False):
        return

    def _handler(event):
        try:
            if event.widget.winfo_class() in _INPUT_CLASSES:
                return
            win.focus_set()                    # 포커스를 창 자체로 옮기면 입력칸의 깜박이는 커서가 사라진다
        except Exception:
            pass
    win.bind('<Button-1>', _handler, add='+')
    win._blur_bound = True


def _sfont(widget, family, size, weight='normal'):
    """창 크기에 맞춰 함께 커지고 작아지는 글꼴. 만들어 두면 _fit_window_content 가 배율에 맞춰 크기를 바꿔 준다."""
    import tkinter.font as tkfont
    f = tkfont.Font(root=widget, family=family, size=size, weight=weight)
    widget.winfo_toplevel().__dict__.setdefault('_scaled_fonts', []).append((f, int(size)))
    return f


class _FrozenRedraw:
    """with 블록 안에서 일어나는 화면 갱신을 그리지 않고 있다가, 블록이 끝나면 완성된 모습을 한 번에 그린다. (Windows)
    글자 크기를 여러 번 바꿔 가며 맞춰 보는 중간 과정이 눈에 보이지 않게 한다. 창은 사라지지 않는다. 다른 환경에서는 아무 일도 하지 않는다."""

    def __init__(self, win):
        self.win, self.hwnd, self.user32 = win, None, None

    def __enter__(self):
        if sys.platform == 'win32':
            try:
                import ctypes
                u = ctypes.windll.user32
                u.GetParent.restype = ctypes.c_void_p
                u.GetParent.argtypes = [ctypes.c_void_p]
                u.LockWindowUpdate.argtypes = [ctypes.c_void_p]
                u.RedrawWindow.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint]
                hwnd = u.GetParent(self.win.winfo_id()) or self.win.winfo_id()
                if u.LockWindowUpdate(hwnd):
                    self.hwnd, self.user32 = hwnd, u
            except Exception:
                self.hwnd = None
        return self

    def __exit__(self, *exc):
        if self.hwnd:
            try:
                self.user32.LockWindowUpdate(None)
                self.user32.RedrawWindow(self.hwnd, None, None, 0x0001 | 0x0080 | 0x0100)   # INVALIDATE | ALLCHILDREN | UPDATENOW
            except Exception:
                pass
        return False


def _fade_out(win, steps=5, interval=14):
    """창을 닫기 전에 서서히 사라지게 한다. (화면 설정 변경 후 메인 화면을 다시 만들 때 깜박임 방지)"""
    if not settings.SMOOTH_WINDOW_OPEN:
        return
    for i in range(steps - 1, -1, -1):
        try:
            win.attributes('-alpha', i / steps)
            win.update_idletasks()
            time.sleep(interval / 1000.0)
        except Exception:
            return


def _walk_widgets(w):
    """w 아래의 모든 위젯을 차례로 돌려준다. (다른 Toplevel 창 안은 제외)"""
    for child in w.winfo_children():
        if child.winfo_class() in ('Toplevel', 'Tk'):
            continue
        yield child
        yield from _walk_widgets(child)


def _fit_window_content(win, W, H, table_rows=()):
    """창 크기(W x H)에 내용이 상하좌우로 딱 맞게 들어가도록 조절한다. (창이 뜨기 전에 한 번만 실행)
    1) 긴 글이 창을 밀어내지 않도록 줄바꿈 폭·콤보박스 최소 폭을 줄이고
    2) 내용이 창 안에 들어가는 가장 큰 글자 크기를 찾아 적용하고(FIT_FONT_SCALE_RANGE)
    3) 남는 공간은 칸(열)과 줄(행)을 늘려 채운다."""
    import tkinter.font as tkfont
    win.update_idletasks()
    usable = max(W - 40, 200)
    for w in _walk_widgets(win):
        try:
            cls = w.winfo_class()
            if cls == 'Label':
                info = w.grid_info()
                if info:                                                     # 격자에 놓인 글자만 (배너 안쪽은 제외)
                    span = int(info.get('columnspan', 1) or 1)
                    col = int(info.get('column', 0) or 0)
                    w.configure(wraplength=int(usable * (1.0 if span >= 3 else (0.40 if col == 0 else 0.22))))
            elif cls == 'TCombobox':
                w.configure(width=8)                                         # 칸 폭은 아래 열 가중치로 늘어나므로 최소 폭만 작게
        except Exception:
            pass
    names = ('TkDefaultFont', 'TkTextFont')
    base = win.__dict__.get('_font_base')
    if not base:
        base = {n: int(tkfont.nametofont(n).cget('size')) for n in names}
        win._font_base = base

    extra = list(win.__dict__.get('_scaled_fonts', []))                      # 제목·머리글처럼 크기를 따로 정한 글꼴도 같은 비율로

    def apply(scale):
        for n, b in base.items():
            tkfont.nametofont(n).configure(size=(1 if b > 0 else -1) * max(6, int(round(abs(b) * scale))))
        for f, b in extra:
            f.configure(size=max(7, int(round(b * scale))))

    def fits():
        win.update_idletasks()
        return win.winfo_reqwidth() <= W and win.winfo_reqheight() <= H

    lo, hi = settings.FIT_FONT_SCALE_RANGE
    if not settings.FONT_FOLLOW_WINDOW_SIZE:                                          # 글자 크기를 창 크기에 맞추지 않음: 항상 기본 크기
        best = 1.0
    else:
        apply(lo)
        best = lo
        if fits():                                                           # 가장 작은 글자로도 안 들어가면 그대로 둔다(잘릴 수 있음)
            for _ in range(8):                                               # 들어가는 가장 큰 글자 크기를 이분 탐색
                mid = (lo + hi) / 2
                apply(mid)
                if fits():
                    lo = best = mid
                else:
                    hi = mid
    apply(best)
    for c, wt in enumerate((3, 4, 2)):                                       # 남는 가로 공간은 세 열이 나눠 채움
        win.columnconfigure(c, weight=wt)
    for r in table_rows:                                                     # 남는 세로 공간은 설정 항목 줄들이 나눠 채움
        win.rowconfigure(r, weight=1)
    win.update_idletasks()
    return best


def _place_on_primary(win, y_ratio=0.33, offset=(0, 0), remember=True, minimizable=False, center=True, exact_center=False):
    """처음 여는 창은 주 모니터 가로 중앙(세로는 위쪽 1/3)에 놓는다. (exact_center=True 면 가로·세로 모두 정중앙)
    이미 창을 열었다가 옮긴 적이 있으면 그 마지막 위치(+offset)에 연다. 항상 맨 앞으로 가져와 활성화한다."""
    win.update_idletasks()
    _style_titlebar(win)                      # 제목줄: 검은 바탕 + 회색 글씨
    if minimizable:
        _ensure_minimizable(win)              # 최소화 단추 + 작업 표시줄 버튼
    _blur_on_background_click(win)            # 입력칸 밖을 클릭하면 입력 커서 제거
    if _LAST_WIN_POS:
        win.geometry(f"+{_LAST_WIN_POS[0] + offset[0]}+{_LAST_WIN_POS[1] + offset[1]}")
    elif center:                                  # 지정(또는 자동) 크기를 기준으로 모니터 좌우 중앙, 세로는 위쪽 1/3
        sw, sh = _primary_screen_size(win)
        w, h = win.__dict__.get('_forced_size') or (win.winfo_reqwidth(), win.winfo_reqheight())
        if exact_center:                          # 주 모니터 작업 영역(작업 표시줄 제외)의 정중앙
            area = _monitor_work_area(0, 0) or (0, 0, sw, sh)      # (0, 0) 은 항상 주 모니터 안

            def _recenter(_e=None):               # 창이 실제로 뜬 뒤의 바깥 크기(테두리·제목줄 포함)로 한 번 더 정확히 맞춘다 (투명한 상태라 보이지 않음)
                try:
                    win.update_idletasks()
                    _x, _y, ow, oh = _outer_box(win)
                    win.geometry(f"+{area[0] + (area[2] - area[0] - ow) // 2}+{area[1] + (area[3] - area[1] - oh) // 2}")
                except Exception:
                    pass
            win.geometry(f"+{max(area[0] + (area[2] - area[0] - w) // 2, area[0])}+{max(area[1] + (area[3] - area[1] - h) // 2, area[1])}")
            win.bind('<Map>', lambda e: (_recenter(), win.unbind('<Map>')) if e.widget is win else None)
            win.after(30, _recenter)
        else:
            win.geometry(f"+{max((sw - w) // 2, 0)}+{max(int((sh - h) * y_ratio), 0)}")

    def _remember(event):
        if event.widget is win:
            pos = _geometry_pos(win)
            if pos:
                _LAST_WIN_POS[:] = list(pos)
    if remember:
        win.bind('<Configure>', _remember, add='+')
    win.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    win.lift()
    win.focus_force()


_SETTINGS_UI = {}              # 실행으로 넘어간 뒤에도 뒤에 남겨 두는 설정 창 {'root': 기준 창, 'win': 설정 창}


def _title_text(widget):
    """창 제목줄 등 '글자'로 쓰는 타이틀. 기본은 이모지 없이 프로그램 이름만 (TITLE_WITH_EMOJI = True 로 하면 "🚗 이름").
    이모지를 Tcl/Tk 가 못 받는 아주 오래된 파이썬이면 이모지를 뺀 문구로 대체."""
    if not TITLE_WITH_EMOJI and not _keep_original_ui():
        return settings.PROGRAM_NAME
    try:
        widget.tk.call('string', 'length', settings.PROGRAM_TITLE)
        return settings.PROGRAM_TITLE
    except Exception:
        return settings.PROGRAM_NAME


def _render_emoji_pil(char, height, font_path=None):
    """컬러 이모지 글꼴로 이모지(🚗)를 원래 색 그대로 RGBA 그림(PIL)으로 그린다. 반환: (그림 또는 None, 실패 이유)."""
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        return None, "Pillow 가 설치되어 있지 않습니다"
    font = None
    for path in ([font_path] if font_path else list(settings.EMOJI_FONT_PATHS)):
        size = 109 if 'Noto' in path else (160 if 'Apple' in path else 128)     # 비트맵 글꼴은 고정 크기만 허용
        try:
            font = ImageFont.truetype(path, size)
            break
        except Exception:
            continue
    if font is None:
        return None, "컬러 이모지 글꼴(Segoe UI Emoji 등)을 찾지 못했습니다"
    try:
        canvas = Image.new('RGBA', (size * 2, size * 2), (0, 0, 0, 0))
        ImageDraw.Draw(canvas).text((size // 2, size // 2), char, font=font, embedded_color=True)   # 원래 색 유지
        box = canvas.getbbox()
        if not box:
            return None, "이모지를 그리지 못했습니다"
        img = canvas.crop(box)
        scale = height / img.height
        return img.resize((max(1, int(img.width * scale)), height), Image.LANCZOS), ''
    except Exception as e:
        return None, f"이모지를 그리지 못했습니다({e})"


def _emoji_photo(widget, height):
    """tkinter 에 표시할 컬러 이모지 그림(PhotoImage)과 실패 이유를 반환한다."""
    img, why = _render_emoji_pil(settings.PROGRAM_EMOJI, height)
    if img is None:
        return None, why
    try:
        from PIL import ImageTk
        return ImageTk.PhotoImage(img, master=widget), ''
    except Exception as e:
        return None, f"Pillow 의 ImageTk 를 쓸 수 없습니다({e})"


#--------------------------------
# 메인 화면 타이틀 수정 (폰트 설정)
#--------------------------------
def _make_title_banner(tk, parent, font_size=35, fg="#151516"):   # 메인 타이틀 "운행거리 자동화 프로그램" 크기, 색상 지정 
    """[🚗] + 프로그램 이름 한 줄. 🚗는 컬러 그림으로 표시하고, 불가능하면 글자 이모지로 표시한다."""
    try:
        bg = parent.cget('bg')
    except Exception:
        bg = '#F0F0F0'
    row = tk.Frame(parent, bg=bg)
    photo, why = _emoji_photo(row, int(font_size * 2.8)) if settings.USE_COLOR_EMOJI_IMAGE else (None, "USE_COLOR_EMOJI_IMAGE=False")  # 이모지(자동차 모양) 크기 설정
    if photo is not None:
        lbl = tk.Label(row, image=photo, bg=bg)
        lbl.image = photo                      # 그림이 사라지지 않도록 참조 유지
        lbl.pack(side='left', padx=(0, 8))
    else:
        print(f"[안내] 타이틀 {settings.PROGRAM_EMOJI} 를 컬러 그림으로 만들지 못해 글자 이모지(단색)로 표시합니다: {why}. "
              f"컬러로 보려면 'pip install pillow' 후 다시 실행하세요.")
        try:
            tk.Label(row, text=settings.PROGRAM_EMOJI, font=('Segoe UI Emoji', font_size + 3), fg="#7529DA", bg=bg  # 이모지(자동차 모양)를 컬러로 만들지 못해 자동으로 단색으로 설정 할 경우
                     ).pack(side='left', padx=(0, 8))
        except Exception:
            pass                               # 이모지를 Tcl/Tk 가 못 받는 오래된 파이썬이면 이모지는 생략
    tk.Label(row, text=settings.PROGRAM_NAME, font=_sfont(row, '맑은 고딕', font_size, 'bold'), fg=fg, bg=bg).pack(side='left')  # 메인 타이틀 "운행거리 자동화 프로그램" 폰트, 굵기 지정
    return row


#--------------------------------
# 메인 화면 배너: 그림·제목·부제목 (화면 설정 > 메인 화면)
#   - '배너 그림 파일'(없으면 기존 🚗), 제목/부제목의 문구·글꼴·크기·굵기·색·위치·좌우 상하 이동. 창 제목줄·작업 표시줄 아이콘(car.ico)은 별개.
#   - 메인 화면(ui_main.py)은 _build_banner 를 부른다. 위의 _make_title_banner 는 예전 모양(그림 + 프로그램 이름)으로 그대로 둔다.
#--------------------------------
_FONT_WARNED = set()      # 이미 안내한 없는 글꼴 이름


def _font_family(widget, name, default='맑은 고딕'):
    """설정한 글꼴 이름이 이 컴퓨터에 설치되어 있으면 그대로, 없으면 기본 글꼴(맑은 고딕)을 돌려준다. (없는 글꼴 이름이라도 프로그램은 멈추지 않는다)"""
    name = str(name or '').strip() or default
    try:
        from tkinter import font as tkfont
        fams = {f.lower() for f in tkfont.families(widget)}
        if name.lower() in fams or name.lstrip('@').lower() in fams:
            return name
        if name not in _FONT_WARNED:
            _FONT_WARNED.add(name)
            print(f"[안내] 글꼴 '{name}' 이(가) 이 컴퓨터에 없어 '{default}' 으로 표시합니다.")
        return default
    except Exception:
        return name


def _resolve_image_path(path):
    """적은 경로를 실제 파일 경로로 바꾼다. 상대 경로면 프로그램 폴더 기준. 파일이 없으면 ''."""
    p = str(path or '').strip().strip('"')
    if not p:
        return ''
    if os.path.isfile(p):
        return p
    try:
        q = os.path.join(settings._app_dir(), p)
        return q if os.path.isfile(q) else ''
    except Exception:
        return ''


def _banner_photo(widget, path, height):
    """그림 파일을 높이 height(px)에 맞춰 tkinter 그림으로 만든다. 반환: (그림 또는 None, 실패 이유). 가로세로 비율은 유지한다."""
    real = _resolve_image_path(path)
    if not real:
        return None, f"파일을 찾을 수 없습니다: {path}"
    height = max(8, int(height))
    try:
        from PIL import Image, ImageTk
        with Image.open(real) as im:
            im = im.convert('RGBA')
        w = max(1, int(im.width * height / im.height))
        im = im.resize((min(w, height * 6), height), Image.LANCZOS)
        return ImageTk.PhotoImage(im, master=widget), ''
    except ImportError:
        pass                                                           # Pillow 가 없으면 tkinter 기본 방식(png/gif)으로
    except Exception as e:
        return None, f"그림을 열지 못했습니다({e})"
    try:
        import tkinter as tk
        img = tk.PhotoImage(file=real, master=widget)
        ratio = img.height() / height
        if ratio >= 1:
            img = img.subsample(max(1, round(ratio)))
        else:
            img = img.zoom(max(1, round(1 / ratio)))
        return img, ''
    except Exception as e:
        return None, f"그림을 열지 못했습니다({e}). Pillow 를 설치하면 jpg·ico 등도 쓸 수 있습니다"


def _make_banner(tk, parent, font_size=35, fg="#151516"):
    """[그림] + 배너 제목 한 줄. 그림은 화면 설정의 '배너 그림 파일'(없거나 못 읽으면 기존 🚗 그림), 제목은 '배너 제목 문구'.
    제목 문구를 비우면 그림만 보인다. (창 제목줄 글자는 settings.PROGRAM_NAME 그대로)"""
    try:
        bg = parent.cget('bg')
    except Exception:
        bg = '#F0F0F0'
    row = tk.Frame(parent, bg=bg)
    height = font_size * 2.8
    photo = None
    path = str(getattr(settings, 'BANNER_IMAGE', '') or '').strip()
    if path:
        scale = float(getattr(settings, 'BANNER_IMAGE_SCALE', 1.0) or 1.0)
        photo, why = _banner_photo(row, path, height * scale)
        if photo is None:
            print(f"[안내] 배너 그림을 쓰지 못해 기본 그림으로 표시합니다: {why}")
    if photo is None and settings.USE_COLOR_EMOJI_IMAGE:
        photo, why = _emoji_photo(row, int(height))                    # 기존 🚗 컬러 그림
        if photo is None:
            print(f"[안내] 타이틀 {settings.PROGRAM_EMOJI} 를 컬러 그림으로 만들지 못해 글자 이모지(단색)로 표시합니다: {why}.")
    if photo is not None:
        holder = tk.Frame(row, width=photo.width(), height=photo.height(), bg=bg)      # 그림 자리(크기만 차지): 그림을 옮겨도 제목 글자의 자리는 그대로
        holder.pack(side='left', padx=(0, 8))
        lbl = tk.Label(parent, image=photo, bg=bg, bd=0)               # 그림 칸은 배너 영역(parent)의 자식이라 자리 밖으로 옮겨도 잘리지 않는다
        lbl.image = photo                                              # 그림이 사라지지 않도록 참조 유지
        lbl.place(in_=holder, x=int(getattr(settings, 'BANNER_IMAGE_DX', 0)), y=int(getattr(settings, 'BANNER_IMAGE_DY', 0)), anchor='nw')
        row.pic = (holder, lbl)                                        # _build_banner 가 위치를 다시 맞출 때 쓴다
    else:
        try:
            tk.Label(row, text=settings.PROGRAM_EMOJI, font=('Segoe UI Emoji', font_size + 3), fg="#7529DA", bg=bg).pack(side='left', padx=(0, 8))
        except Exception:
            pass                                                       # 이모지를 Tcl/Tk 가 못 받는 오래된 파이썬이면 생략
    title = str(getattr(settings, 'BANNER_TITLE', settings.PROGRAM_NAME))
    if title.strip():
        size = int(getattr(settings, 'BANNER_TITLE_SIZE', font_size))
        weight = 'bold' if getattr(settings, 'BANNER_TITLE_BOLD', True) else 'normal'
        color = getattr(settings, 'BANNER_TITLE_COLOR', fg)
        tk.Label(row, text=title, font=_sfont(row, _font_family(row, getattr(settings, 'BANNER_TITLE_FONT', '맑은 고딕')), size, weight), fg=color, bg=bg).pack(side='left')
    return row


def _build_banner(tk, banner, font_size=21):
    """메인 화면 맨 위의 배너(그림 + 제목, 그 아래 부제목)를 banner 안에 만든다.
    제목·부제목은 각각 '위치'(왼쪽/가운데/오른쪽)에 좌우·상하로 더 옮기는 거리(px)를 더해 놓는다. (음수 = 왼쪽·위, 양수 = 오른쪽·아래)
    놓는 방식이 place 라서 서로 겹치게 옮길 수도 있고, 창 글자 크기가 바뀌면(_fit_window_content) 높이를 다시 맞춘다."""
    try:
        bg = banner.cget('bg')
    except Exception:
        bg = '#F0F0F0'
    stage = tk.Frame(banner, bg=bg)
    stage.pack(fill='x')
    title_row = _make_banner(tk, stage, font_size)
    sub_text = str(getattr(settings, 'BANNER_SUBTITLE', '') or '')
    sub = None
    if sub_text.strip():
        sub = tk.Label(stage, text=sub_text, bg=bg, fg=getattr(settings, 'BANNER_SUB_COLOR', '#272ADF'),
                       font=_sfont(stage, _font_family(stage, getattr(settings, 'BANNER_SUB_FONT', '맑은 고딕')), int(getattr(settings, 'BANNER_SUB_SIZE', 16)),
                                   'bold' if getattr(settings, 'BANNER_SUB_BOLD', True) else 'normal'))
    anchors = {'center': (0.5, 'n'), 'w': (0.0, 'nw'), 'e': (1.0, 'ne')}

    def put(w, align, dx, y):
        relx, anc = anchors.get(align, anchors['center'])
        w.place(relx=relx, x=int(dx), y=int(y), anchor=anc)

    def relayout(_e=None):
        try:
            h1, w1 = title_row.winfo_reqheight(), title_row.winfo_reqwidth()
            h2, w2 = (sub.winfo_reqheight(), sub.winfo_reqwidth()) if sub is not None else (0, 0)
            top, bottom = 4, 6
            ty = top + int(getattr(settings, 'BANNER_TITLE_DY', 0))
            sy = top + h1 + int(getattr(settings, 'BANNER_SUB_DY', 0))
            pic = getattr(title_row, 'pic', None)
            ys = [ty] + ([sy] if sub is not None else [])
            if pic is not None:
                ys.append(ty + pic[0].winfo_y() + int(getattr(settings, 'BANNER_IMAGE_DY', 0)))
            shift = max(0, -min(ys))                                   # 위쪽 밖으로 나가 잘리지 않게, 너무 올리면 배너 전체 윗 여백을 그만큼 늘린다
            stage.configure(height=top + h1 + h2 + bottom + shift, width=max(w1, w2) + 20)    # place 는 크기를 계산해 주지 않아 직접 맞춘다
            put(title_row, getattr(settings, 'BANNER_TITLE_ALIGN', 'center'), getattr(settings, 'BANNER_TITLE_DX', 0), ty + shift)
            if sub is not None:
                put(sub, getattr(settings, 'BANNER_SUB_ALIGN', 'center'), getattr(settings, 'BANNER_SUB_DX', 0), sy + shift)
            if pic is not None:
                pic[1].place(in_=pic[0], x=int(getattr(settings, 'BANNER_IMAGE_DX', 0)), y=int(getattr(settings, 'BANNER_IMAGE_DY', 0)), anchor='nw')
                pic[1].lift()
        except tk.TclError:
            pass                                                       # 창이 닫히는 중
    relayout()
    stage.after(120, relayout)                                         # 창이 다 만들어지고 글자 크기가 맞춰진 뒤 한 번 더 (높이를 최종 글자 크기에 맞춘다)
    stage.bind('<Map>', relayout, add='+')
    title_row.bind('<Configure>', relayout, add='+')
    if sub is not None:
        sub.bind('<Configure>', relayout, add='+')
    return stage


def _close_settings_ui():
    """뒤에 남겨 둔 설정 창(메인 화면)을 닫는다."""
    root = _SETTINGS_UI.pop('root', None)
    _SETTINGS_UI.pop('win', None)
    _SETTINGS_UI.pop('resume', None)
    if root is not None:
        try:
            root.destroy()
        except Exception:
            pass


def _disable_widgets(w, saved=None):
    """창 안의 모든 입력 요소를 비활성화(처리 중 실수로 누르지 않도록). 원래 상태는 saved 에 기억해 두었다가 복원한다."""
    for child in w.winfo_children():
        try:
            cur = str(child.cget('state'))
            child.configure(state='disabled')
            if saved is not None:
                saved[child] = cur
        except Exception:
            pass
        _disable_widgets(child, saved)


def _restore_widgets(saved):
    """_disable_widgets 로 끈 요소를 원래 상태(normal / readonly 등)로 되돌린다."""
    for child, state in saved.items():
        try:
            child.configure(state=state)
        except Exception:
            pass
    saved.clear()


def _outer_box(w):
    """창의 테두리·제목줄까지 포함한 화면상의 바깥 사각형 (왼쪽, 위, 가로, 세로). 아직 화면에 안 떴으면 안쪽 영역 기준."""
    if not w.winfo_ismapped():
        return w.winfo_rootx(), w.winfo_rooty(), w.winfo_reqwidth(), w.winfo_reqheight()
    bx = max(w.winfo_rootx() - w.winfo_x(), 0)                  # 좌우·아래 테두리 두께
    ty = max(w.winfo_rooty() - w.winfo_y(), 0)                  # 제목줄 포함 위쪽 두께
    return w.winfo_x(), w.winfo_y(), max(w.winfo_width(), 1) + 2 * bx, max(w.winfo_height(), 1) + ty + bx


def _monitor_work_area(x, y):
    """화면 좌표 (x, y) 가 있는 모니터의 작업 영역 (왼쪽, 위, 오른쪽, 아래). 서브 모니터(오른쪽·왼쪽·위·아래)도 지원.
    Windows 가 아니거나 실패하면 None (그러면 위치를 보정하지 않고 부모 창 가운데에 그대로 둔다)."""
    if sys.platform != 'win32':
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class _MONITORINFO(ctypes.Structure):
            _fields_ = [('cbSize', wintypes.DWORD), ('rcMonitor', wintypes.RECT),
                        ('rcWork', wintypes.RECT), ('dwFlags', wintypes.DWORD)]
        u = ctypes.windll.user32
        u.MonitorFromPoint.restype = ctypes.c_void_p
        u.MonitorFromPoint.argtypes = [wintypes.POINT, wintypes.DWORD]
        u.GetMonitorInfoW.argtypes = [ctypes.c_void_p, ctypes.POINTER(_MONITORINFO)]
        hmon = u.MonitorFromPoint(wintypes.POINT(int(x), int(y)), 2)     # 2 = 가장 가까운 모니터
        mi = _MONITORINFO()
        mi.cbSize = ctypes.sizeof(_MONITORINFO)
        if hmon and u.GetMonitorInfoW(hmon, ctypes.byref(mi)):
            r = mi.rcWork
            return r.left, r.top, r.right, r.bottom
    except Exception:
        pass
    return None


def _center_on_parent(win, parent):
    """win 을 parent(메인 화면) 창의 정중앙에 놓고 맨 앞으로 가져와 활성화한다.
    메인 화면이 어느 모니터에 있든 그 모니터 안에서 가운데에 놓는다. (서브 모니터로 옮겨도 따라간다)
    테두리·제목줄까지 포함한 바깥 크기를 기준으로 가운데를 계산하므로 창이 뜨기 전에 한 번에 정확한 자리가 정해진다.
    창을 투명하게 만들어 둔 경우(_hide_until_ready)에는 실제로 화면에 올라온 뒤의 크기로 한 번 더 맞춘다."""
    def centered(ow, oh):
        px, py, pw, ph = _outer_box(parent)
        nx, ny = px + (pw - ow) // 2, py + (ph - oh) // 2
        area = _monitor_work_area(px + pw // 2, py + ph // 2)            # 메인 화면이 있는 모니터 (주 모니터가 아닐 수 있음)
        if area:                                                          # 그 모니터 밖으로 나가지 않게
            nx = max(area[0], min(nx, area[2] - ow))
            ny = max(area[1], min(ny, area[3] - oh))
        return nx, ny

    win.update_idletasks()
    parent.update_idletasks()
    _style_titlebar(win)                      # 제목줄: 검은 바탕 + 회색 글씨
    _blur_on_background_click(win)            # 입력칸 밖을 클릭하면 입력 커서 제거
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    pbx = max(parent.winfo_rootx() - parent.winfo_x(), 0) if parent.winfo_ismapped() else 0
    pty = max(parent.winfo_rooty() - parent.winfo_y(), 0) if parent.winfo_ismapped() else 0
    nx, ny = centered(w + 2 * pbx, h + pty + pbx)               # 새 창의 바깥 크기 (부모와 같은 테두리·제목줄 두께로 계산)
    win.geometry(f"+{nx}+{ny}")
    win.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    win.lift()
    win.focus_force()
    try:
        hidden = float(win.attributes('-alpha')) < 0.05
    except Exception:
        hidden = False
    if hidden:                                                  # 투명한 상태의 창만: 실제 크기로 한 번 더 (보이지 않으므로 안전)
        def place(_e=None):
            try:
                win.update_idletasks()
                _x, _y, ow2, oh2 = _outer_box(win)
                x2, y2 = centered(ow2, oh2)
                win.geometry(f"+{x2}+{y2}")
            except Exception:
                pass
        win.bind('<Map>', lambda e: (place(), win.unbind('<Map>')) if e.widget is win else None)
        win.after(30, place)


# ========================================================================
# 14-5. 화면 색: 다크 모드 / 창 배경색  (화면 설정 > '메인 화면'·'다크모드' 메뉴)
#   - 다크 모드를 켜면 모든 창을 어두운 색으로, 끄면 '창 색' 설정값으로 칠한다. 밝은 색이 모두 기본값(시스템 기본색)이면 아무것도 바꾸지 않는다.
#   - 색을 따로 정해 둔 위젯(단추 색상, 제목 배너, 로그 창, 구간 조회의 단계별 색 등)은 건드리지 않고, 시스템 기본 색인 위젯만 칠한다.
#   - 새로 만드는 위젯은 옵션 데이터베이스(option_add)로, 이미 있는 위젯은 _apply_theme 이 훑어서 칠한다. (ttk 위젯은 스타일로)
#   - 모든 창이 거치는 _style_titlebar 에서 자동으로 불리므로 화면 파일들을 따로 고치지 않아도 된다.
#   - 위젯에 _theme_skip(그 위젯만) / _theme_skip_tree(그 안까지 통째로) 속성을 True 로 두면 칠하지 않는다. (색 미리보기용)
# ========================================================================
_THEME_LIGHT_DEFAULT = {'bg': '#F0F0F0', 'fg': '#000000', 'input_bg': '#FFFFFF', 'input_fg': '#000000',
                        'button_bg': '#F0F0F0', 'button_fg': '#000000', 'select_bg': '#0078D7'}
_THEME_DARK_DEFAULT = {'bg': '#2B2B2B', 'fg': '#E6E6E6', 'input_bg': '#3C3C3C', 'input_fg': '#F0F0F0',
                       'button_bg': '#4A4A4A', 'button_fg': '#F0F0F0', 'select_bg': '#3E6FB0',
                       # 다크 모드만 따로 세밀하게 정하는 색 (화면 설정 > 다크모드 메뉴)
                       'select_fg': '#FFFFFF', 'edge': '#606060', 'disabled_fg': '#808080',
                       'heading_bg': '#4A4A4A', 'heading_fg': '#F0F0F0',
                       'tab_bg': '#4A4A4A', 'tab_fg': '#F0F0F0', 'tab_select_bg': '#3C3C3C', 'tab_select_fg': '#F0F0F0',
                       'scroll_bg': '#4A4A4A'}
_THEME = {'sig': None, 'pal': None, 'light': None, 'prev': [], 'prev_fg': [], 'orig_theme': None}


def _theme_color(name, default):
    """settings 의 색 값('#RRGGBB')을 읽는다. 모양이 틀리면 기본값."""
    v = str(getattr(settings, name, default) or default).strip()
    return v.upper() if re.fullmatch(r'#[0-9A-Fa-f]{6}', v) else default


def _hex_rgb(h):
    h = str(h).lstrip('#')
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _rgb_hex(c):
    return '#%02X%02X%02X' % tuple(max(0, min(255, int(round(x)))) for x in c)


def _finish_light(pal):
    """밝은 색 설정에는 없는 세부 색(테두리·비활성 글자·표 머리글·탭·스크롤바)을 기본 색에서 정한다."""
    bg, fg = _hex_rgb(pal['bg']), _hex_rgb(pal['fg'])
    pal['edge'] = _rgb_hex(tuple(c * 0.75 for c in bg))
    pal['disabled_fg'] = _rgb_hex(tuple((a + b) / 2 for a, b in zip(bg, fg)))
    pal['select_fg'] = '#FFFFFF'
    pal['heading_bg'], pal['heading_fg'] = pal['button_bg'], pal['button_fg']
    pal['tab_bg'], pal['tab_fg'] = pal['button_bg'], pal['button_fg']
    pal['tab_select_bg'], pal['tab_select_fg'] = pal['input_bg'], pal['input_fg']
    pal['scroll_bg'] = pal['button_bg']
    return pal


def _theme_palette():
    """지금 설정에 맞는 색 사전. 다크 모드도 아니고 밝은 색이 모두 기본값이면 None (아무것도 바꾸지 않음)."""
    if getattr(settings, 'DARK_MODE', False):
        pal = {k: _theme_color('DARK_' + k.upper(), d) for k, d in _THEME_DARK_DEFAULT.items()}
        pal['dark'] = True
        return pal
    pal = {k: _theme_color('THEME_' + k.upper(), d) for k, d in _THEME_LIGHT_DEFAULT.items()}
    pal['dark'] = False
    if all(pal[k] == d.upper() for k, d in _THEME_LIGHT_DEFAULT.items()):
        return None
    return _finish_light(pal)


def _lum(c):
    def f(v):
        v /= 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = c
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def _contrast(a, b):
    la, lb = _lum(a), _lum(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def _fix_fg(fg_rgb, bg_rgb, base_fg):
    """글자색이 바탕색과 비슷해 안 보이면 같은 계열의 밝기로 바꾼다. (예: 다크 모드의 짙은 남색 글자 -> 연한 남색)"""
    if fg_rgb is None or _contrast(fg_rgb, bg_rgb) >= 3.0:
        return None
    target = (255, 255, 255) if _lum(bg_rgb) < 0.4 else (0, 0, 0)
    for k in (0.5, 0.65, 0.8):
        cand = tuple(c + (t - c) * k for c, t in zip(fg_rgb, target))
        if _contrast(cand, bg_rgb) >= 3.0:
            return _rgb_hex(cand)
    return base_fg


def _widget_rgb(w, color):
    """위젯이 쓰는 색 이름/코드를 (r, g, b) 0~255 로. 못 읽으면 None."""
    try:
        r, g, b = w.winfo_rgb(str(color))
        return (r // 257, g // 257, b // 257)
    except Exception:
        return None


def _init_theme(win):
    """색 설정이 바뀌었으면 옵션 데이터베이스와 ttk 스타일을 새로 맞춘다. 반환: 지금 칠할 색 사전(없으면 None)."""
    pal = _theme_palette()
    sig = tuple(sorted(pal.items())) if pal else None
    if sig == _THEME['sig']:
        return pal
    reverting = pal is None and _THEME['pal'] is not None
    eff = pal
    if reverting:                                                  # 켜져 있던 색을 껐다: 기본 색으로 되돌린다
        eff = _finish_light(dict(_THEME_LIGHT_DEFAULT, dark=False))
    if _THEME['pal']:                                              # 지난번에 우리가 칠한 색: 이번에 다시 칠할 때 '우리가 칠한 것'으로 알아본다
        _THEME['prev'] = [_THEME['pal'][k] for k in ('bg', 'input_bg', 'button_bg')]
        _THEME['prev_fg'] = [_THEME['pal'][k] for k in ('fg', 'input_fg', 'button_fg')]
    _THEME['sig'] = sig
    _THEME['pal'] = pal
    _THEME['light'] = eff
    if eff is None:
        return None
    try:
        _theme_options(win, eff)
        _theme_ttk(win, eff, reverting)
    except Exception:
        pass
    return eff


def _theme_options(win, p):
    """앞으로 만드는 tk 위젯의 기본 색 (생성할 때 색을 직접 준 위젯은 그 색이 우선)."""
    o = lambda pat, val: win.option_add(pat, val, 60)
    for cls in ('Toplevel', 'Frame', 'Canvas'):
        o(f'*{cls}.background', p['bg'])
    for cls in ('Label', 'Labelframe', 'Checkbutton', 'Radiobutton'):
        o(f'*{cls}.background', p['bg'])
        o(f'*{cls}.foreground', p['fg'])
    for cls in ('Checkbutton', 'Radiobutton'):
        o(f'*{cls}.activeBackground', p['bg'])
        o(f'*{cls}.activeForeground', p['fg'])
        o(f'*{cls}.selectColor', p['input_bg'])
    o('*Button.background', p['button_bg'])
    o('*Button.foreground', p['button_fg'])
    o('*Button.activeBackground', p['select_bg'])
    o('*Button.activeForeground', p['select_fg'])
    o('*Button.disabledForeground', p['disabled_fg'])
    for cls in ('Entry', 'Spinbox', 'Text', 'Listbox'):
        o(f'*{cls}.background', p['input_bg'])
        o(f'*{cls}.foreground', p['input_fg'])
        o(f'*{cls}.selectBackground', p['select_bg'])
        o(f'*{cls}.selectForeground', p['select_fg'])
    for cls in ('Entry', 'Spinbox', 'Text'):
        o(f'*{cls}.insertBackground', p['input_fg'])
    o('*TCombobox*Listbox.background', p['input_bg'])           # 콤보박스 펼침 목록
    o('*TCombobox*Listbox.foreground', p['input_fg'])
    o('*TCombobox*Listbox.selectBackground', p['select_bg'])
    o('*TCombobox*Listbox.selectForeground', p['select_fg'])


def _theme_ttk(win, p, reverting):
    from tkinter import ttk
    st = ttk.Style(win)
    if reverting:
        if _THEME['orig_theme']:
            st.theme_use(_THEME['orig_theme'])
        return
    if _THEME['orig_theme'] is None:
        _THEME['orig_theme'] = st.theme_use()
    st.theme_use('clam')                                           # 색을 바꿀 수 있는 테마 (기본 'vista' 는 입력칸·탭 색을 바꿀 수 없다)
    bg, fg, ib, ifg, bb, bfg, sel, sfg = (p[k] for k in ('bg', 'fg', 'input_bg', 'input_fg', 'button_bg', 'button_fg', 'select_bg', 'select_fg'))
    edge, dis = p['edge'], p['disabled_fg']
    st.configure('.', background=bg, foreground=fg, fieldbackground=ib, troughcolor=bg, bordercolor=edge,
                 lightcolor=edge, darkcolor=edge, selectbackground=sel, selectforeground=sfg, insertcolor=ifg)
    st.configure('TFrame', background=bg)
    st.configure('TLabel', background=bg, foreground=fg)
    st.configure('TLabelframe', background=bg, bordercolor=edge)
    st.configure('TLabelframe.Label', background=bg, foreground=fg)
    st.configure('TSeparator', background=edge)
    st.configure('TButton', background=bb, foreground=bfg, bordercolor=edge)
    st.map('TButton', background=[('active', sel), ('disabled', bg)], foreground=[('active', sfg), ('disabled', dis)])
    for name in ('TCheckbutton', 'TRadiobutton'):
        st.configure(name, background=bg, foreground=fg, indicatorbackground=ib, indicatorforeground=ifg)
        st.map(name, background=[('active', bg)], foreground=[('disabled', dis)],
               indicatorbackground=[('disabled', bg), ('selected', ib)])
    for name in ('TEntry', 'TSpinbox'):
        st.configure(name, fieldbackground=ib, foreground=ifg, insertcolor=ifg, bordercolor=edge)
        st.map(name, foreground=[('disabled', dis)], fieldbackground=[('disabled', bg), ('readonly', bg)])
    st.configure('TCombobox', fieldbackground=ib, background=bb, foreground=ifg, arrowcolor=ifg, bordercolor=edge,
                 selectbackground=ib, selectforeground=ifg)
    st.map('TCombobox', fieldbackground=[('readonly', ib), ('disabled', bg)], foreground=[('readonly', ifg), ('disabled', dis)],
           selectbackground=[('readonly', ib)], selectforeground=[('readonly', ifg)], background=[('active', sel)])
    st.configure('TNotebook', background=bg, bordercolor=edge)
    st.configure('TNotebook.Tab', background=p['tab_bg'], foreground=p['tab_fg'])
    st.map('TNotebook.Tab', background=[('selected', p['tab_select_bg'])], foreground=[('selected', p['tab_select_fg'])])
    st.configure('Treeview', background=ib, fieldbackground=ib, foreground=ifg, bordercolor=edge)
    st.map('Treeview', background=[('selected', sel)], foreground=[('selected', sfg)])
    st.configure('Treeview.Heading', background=p['heading_bg'], foreground=p['heading_fg'])
    st.configure('TScrollbar', background=p['scroll_bg'], troughcolor=bg, arrowcolor=bfg, bordercolor=edge)
    st.configure('TProgressbar', background=sel, troughcolor=ib, bordercolor=edge)


# tk 위젯 종류별 칠하는 방법: 바탕이 '시스템 기본 색'(또는 지난번에 우리가 칠한 색)일 때만 칠한다
_THEME_FACE = {'Tk', 'Toplevel', 'Frame', 'Labelframe', 'Label', 'Checkbutton', 'Radiobutton', 'Canvas'}
_THEME_INPUT = {'Entry', 'Spinbox', 'Text', 'Listbox'}


def _apply_theme(win):
    """win(과 그 안의 모든 위젯·보조 창)을 현재 색 설정으로 칠한다. 설정이 없으면(기본 색) 아무것도 하지 않는다."""
    try:
        p = _init_theme(win)
    except Exception:
        return
    if not p:
        return
    face_rgb, input_rgb, button_rgb = set(), set(), set()
    for c in ('SystemButtonFace', '#F0F0F0', '#D9D9D9'):
        v = _widget_rgb(win, c)
        if v:
            face_rgb.add(v)
            button_rgb.add(v)
    for c in ('SystemWindow', '#FFFFFF', 'white'):
        v = _widget_rgb(win, c)
        if v:
            input_rgb.add(v)
    prev = _THEME['prev']
    if prev:
        face_rgb.add(_hex_rgb(prev[0]))
        input_rgb.add(_hex_rgb(prev[1]))
        button_rgb.add(_hex_rgb(prev[2]))
    face_rgb.add(_hex_rgb(p['bg']))
    input_rgb.add(_hex_rgb(p['input_bg']))
    button_rgb.add(_hex_rgb(p['button_bg']))
    bg_rgb = _hex_rgb(p['bg'])
    fg_owned = {(0, 0, 0), _hex_rgb(p['fg'])} | {_hex_rgb(c) for c in _THEME['prev_fg']}
    v = _widget_rgb(win, 'SystemButtonText')
    if v:
        fg_owned.add(v)

    def fg_fix(w, opt, bg_c):
        """글자색(opt)이 바탕과 비슷해 안 보이면 같은 계열의 보이는 색으로. 원래 색은 기억해 두었다가 색 설정을 끄면 되돌린다."""
        try:
            now = str(w.cget(opt))
            base = w.__dict__.setdefault('_theme_orig_fg', {}).setdefault(opt, now)
            new = _fix_fg(_widget_rgb(w, base), bg_c, p['fg'])
            want = new or base
            if want != now:
                w.configure(**{opt: want})
        except Exception:
            pass

    def paint(w):
        if w.__dict__.get('_theme_skip'):                          # 색 미리보기처럼 색을 직접 칠하는 위젯은 건드리지 않는다
            return
        try:
            cls = w.winfo_class()
        except Exception:
            return
        try:
            if cls in _THEME_FACE:
                cur = _widget_rgb(w, w.cget('background'))
                if cur in face_rgb:
                    w.configure(background=p['bg'])
                    if cls in ('Label', 'Checkbutton', 'Radiobutton', 'Labelframe'):
                        fgc = _widget_rgb(w, w.cget('foreground'))
                        if fgc in fg_owned and 'foreground' not in w.__dict__.get('_theme_orig_fg', {}):
                            w.configure(foreground=p['fg'])
                        else:
                            fg_fix(w, 'foreground', bg_rgb)
                    if cls in ('Checkbutton', 'Radiobutton'):
                        w.configure(activebackground=p['bg'], activeforeground=p['fg'], selectcolor=p['input_bg'])
            elif cls in _THEME_INPUT:
                cur = _widget_rgb(w, w.cget('background'))
                if cur in input_rgb:
                    w.configure(background=p['input_bg'], foreground=p['input_fg'], selectbackground=p['select_bg'], selectforeground=p['select_fg'])
                    if cls != 'Listbox':
                        w.configure(insertbackground=p['input_fg'])
                    if cls == 'Entry' or cls == 'Spinbox':
                        try:
                            w.configure(disabledbackground=p['bg'], disabledforeground=p['disabled_fg'], readonlybackground=p['bg'])
                        except Exception:
                            pass
            elif cls == 'Button':
                cur = _widget_rgb(w, w.cget('background'))
                if cur in button_rgb:
                    w.configure(background=p['button_bg'], foreground=p['button_fg'], activebackground=p['select_bg'],
                                activeforeground=p['select_fg'], disabledforeground=p['disabled_fg'])
            elif cls == 'TLabel':                                   # ttk 라벨에 글자색을 직접 준 경우(안내 글 등)만 보이게 고친다
                fgv = str(w.cget('foreground'))
                if fgv:
                    fg_fix(w, 'foreground', bg_rgb)
        except Exception:
            pass

    def walk(w):
        if w.__dict__.get('_theme_skip_tree'):                     # 이 위젯과 그 안은 통째로 건너뛴다
            return
        paint(w)
        try:
            kids = w.winfo_children()
        except Exception:
            return
        for k in kids:
            walk(k)
    walk(win)


def _refresh_theme(root):
    """화면 설정을 바꾼 뒤: 열려 있는 모든 창(root 와 그 보조 창)에 새 색을 바로 입힌다."""
    _apply_theme(root)
