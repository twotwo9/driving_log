# -*- coding: utf-8 -*-
"""journal_dialog.py - [일지 작성] 창의 안내·경고·확인 창: 다른 창들과 같은 제목줄(검은 바탕)을 쓰는 메시지 창

운영체제 기본 메시지 상자(tkinter.messagebox)는 제목줄 색을 바꿀 수 없어서, 일지 작성 창에서만 제목줄이 하얗게 보였다.
이 파일은 messagebox 와 같은 이름·같은 모양의 함수(showinfo / showwarning / showerror / askyesno / askyesnocancel)를 직접 만든 창으로 제공한다.
ui_journal.py 는 `import journal_dialog as messagebox` 로 불러 쓰므로 호출하는 코드는 바꾸지 않았다.

[역할] - showinfo, showwarning, showerror : 확인 단추 하나. 항상 'ok' 를 돌려준다.
       - askyesno          : [예] [아니오]. True / False (창을 닫거나 Esc 는 False).
       - askyesnocancel    : [예] [아니오] [취소]. True / False / None (창을 닫거나 Esc 는 None).
       - 공통              : title, message 와 parent=(부모 창), icon=('info'|'warning'|'error'|'question'), default=('yes'|'no'|'cancel') 를 받는다.
       - 창을 만들다 문제가 생기면(예: winutil 을 못 불러옴) 운영체제 기본 메시지 상자로 대신 보여 준다. 경고가 안 뜨는 일은 없다.
[이 파일을 고치는 경우] 일지 작성 창의 메시지 창 모양(글꼴·단추·아이콘·위치)을 바꿀 때.
[불러다 쓰는 파일] ui_journal.py
[이 파일이 부르는 파일] winutil.py (_center_on_parent, _hide_until_ready, _schedule_fade_in, _style_titlebar)
"""
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox as _native

WRAP = 520                                                         # 글이 이 폭(px)을 넘으면 줄을 바꾼다
ICONS = {                                                          # 아이콘 글자와 색
    'info': ('\u24D8', '#1F6FEB'),
    'warning': ('\u26A0', '#E0A100'),
    'error': ('\u2716', '#D32F2F'),
    'question': ('?', '#1F6FEB'),
}


def _run(title, message, parent, icon, buttons, default, cancel_value):
    """창을 띄우고 눌린 단추의 값을 돌려준다. buttons = [(글자, 값), ...] (왼쪽부터), default = 처음 포커스를 받을 단추의 값."""
    from winutil import _center_on_parent, _hide_until_ready, _schedule_fade_in, _style_titlebar
    top = parent.winfo_toplevel() if parent is not None else None
    dlg = tk.Toplevel(top)
    result = {'v': cancel_value}
    prev = None
    try:
        _hide_until_ready(dlg)
        dlg.title(title or '')
        dlg.resizable(False, False)
        if top is not None:
            dlg.transient(top)
            try:                                                   # 부모가 항상 위에 있는 창이면 이 창도 그 위에 뜬다
                if int(top.attributes('-topmost')):
                    dlg.attributes('-topmost', True)
            except Exception:
                pass
        body = ttk.Frame(dlg, padding=(20, 18, 20, 8))
        body.pack(fill='both', expand=True)
        glyph, color = ICONS.get(icon, ICONS['info'])
        ttk.Label(body, text=glyph, foreground=color, font=('Segoe UI Symbol', 22)).grid(row=0, column=0, sticky='n', padx=(0, 14))
        ttk.Label(body, text=message, justify='left', wraplength=WRAP).grid(row=0, column=1, sticky='w')
        bar = ttk.Frame(dlg, padding=(10, 0, 10, 12))
        bar.pack(fill='x')

        def finish(value):
            result['v'] = value
            dlg.destroy()
        made = {}
        for text, value in reversed(buttons):                      # 오른쪽부터 놓으면 왼쪽부터 [예] [아니오] [취소] 순서가 된다
            b = ttk.Button(bar, text=text, width=10, command=lambda v=value: finish(v))
            b.pack(side='right', padx=6)
            made[repr(value)] = b
        focus_btn = made.get(repr(default)) or next(iter(made.values()))
        dlg.bind('<Return>', lambda ev: focus_btn.invoke())
        dlg.bind('<Escape>', lambda ev: finish(cancel_value))
        dlg.protocol('WM_DELETE_WINDOW', lambda: finish(cancel_value))
        try:
            _center_on_parent(dlg, top)
        except Exception:
            pass
        try:
            prev = dlg.grab_current()                              # 지금 입력을 독차지한 창(일지 작성 창): 이 창이 닫히면 돌려준다
        except tk.TclError:
            prev = None
        try:
            dlg.grab_set()
        except tk.TclError:
            pass
        focus_btn.focus_set()
        _schedule_fade_in(dlg)

        def restyle():
            try:
                _style_titlebar(dlg)                               # 다른 창과 같은 제목줄 색
            except Exception:
                pass
        dlg.after(150, restyle)
    except Exception:
        try:
            dlg.destroy()
        except Exception:
            pass
        raise
    dlg.wait_window(dlg)
    if prev is not None:
        try:
            if prev.winfo_exists():
                prev.grab_set()
        except tk.TclError:
            pass
    return result['v']


def _call(native, title, message, parent, icon, buttons, default, cancel_value):
    try:
        return _run(title, message, parent, icon, buttons, default, cancel_value)
    except Exception:
        return native()                                            # 창을 못 만들면 기본 메시지 상자로 대신


def showinfo(title=None, message=None, **opts):
    parent = opts.get('parent')
    _call(lambda: _native.showinfo(title, message, **opts), title, message, parent, 'info', [('확인', 'ok')], 'ok', 'ok')
    return 'ok'


def showwarning(title=None, message=None, **opts):
    parent = opts.get('parent')
    _call(lambda: _native.showwarning(title, message, **opts), title, message, parent, 'warning', [('확인', 'ok')], 'ok', 'ok')
    return 'ok'


def showerror(title=None, message=None, **opts):
    parent = opts.get('parent')
    _call(lambda: _native.showerror(title, message, **opts), title, message, parent, 'error', [('확인', 'ok')], 'ok', 'ok')
    return 'ok'


def askyesno(title=None, message=None, **opts):
    parent, icon = opts.get('parent'), opts.get('icon', 'question')
    default = {'yes': True, 'no': False}.get(opts.get('default'), True)
    v = _call(lambda: _native.askyesno(title, message, **opts), title, message, parent, icon,
              [('예', True), ('아니오', False)], default, False)
    return bool(v)


def askyesnocancel(title=None, message=None, **opts):
    parent, icon = opts.get('parent'), opts.get('icon', 'question')
    default = {'yes': True, 'no': False, 'cancel': None}.get(opts.get('default'), True)
    return _call(lambda: _native.askyesnocancel(title, message, **opts), title, message, parent, icon,
                 [('예', True), ('아니오', False), ('취소', None)], default, None)
