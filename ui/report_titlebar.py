# -*- coding: utf-8 -*-
"""설정 보조창이 준비된 뒤 한 번만 표시하여 초기 위치 노출을 줄인다."""
from winutil import _style_titlebar

def schedule_titlebar(win):
    try:
        win.attributes('-alpha', 0.0)
    except Exception:
        pass
    win.deiconify()
    def reveal():
        try:
            if not win.winfo_exists():
                return
            win.update_idletasks()
            _style_titlebar(win)
        finally:
            try:
                win.attributes('-alpha', 1.0)
                win.lift()
                win.grab_set()
                win.focus_set()
            except Exception:
                pass
    win.after_idle(reveal)
