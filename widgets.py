# -*- coding: utf-8 -*-
"""widgets.py - 재사용 화면 부품

[역할] - _CheckValue : v 표시(체크박스) 하나를 콤보박스처럼 get()/set() 으로 다루는 값 칸
       - _CarPicker  : 처리 차량 선택기 ([차량 선택 ▼] 버튼 → 체크박스 창)
       - _InlineCheck: 화면 설정 창에서 다른 줄 옆에 놓는 체크 표시
       - _make_color_tabs : 화면 설정 창 맨 위 파란 입체 메뉴 버튼 (색은 settings.SETTINGS_TAB_*)
       - _DarkProgress : 처리 현황 창의 진행 막대
[이 파일을 고치는 경우] 체크 표시, 차량 선택 창, 메뉴 버튼, 진행 막대의 모양이나 동작을 바꿀 때.
[불러다 쓰는 파일] 화면 파일들(ui_*.py)
[이 파일이 부르는 파일] settings.py, winutil.py
"""
import re
import settings
from winutil import _center_on_parent


class _CheckValue:
    """v 표시(체크박스) 한 개를 콤보박스처럼 get()/set() 으로 다루는 값 칸. 값 형식: 'True'(v 표시) / 'False'."""

    def __init__(self, tk, win, text="v 표시하면 사용", flush=False):
        """flush=True: 칸 안쪽 여백(4px)을 없애 v 표시가 칸의 왼쪽 끝에 딱 붙게 한다. (표 밖 '실행 전 엑셀 창…' 체크를 아래 체크와 시작점을 맞출 때)"""
        self.var = tk.BooleanVar(value=False)
        self.frame = tk.Frame(win)
        tk.Checkbutton(self.frame, variable=self.var, text=text, anchor='w').pack(side='left', padx=0 if flush else 4)

    def grid(self, **kw):
        self.frame.grid(**kw)

    def get(self):
        return 'True' if self.var.get() else 'False'

    def set(self, text):
        self.var.set(str(text).strip() == 'True')

    def config(self, **kw):               # 콤보박스 전용 옵션은 무시
        pass

    def __setitem__(self, key, value):
        pass


def _pick_run_date(tk, messagebox, parent, get_entries, delete_entries):
    """이전에 실행한 '실행구간 날짜' 이력 창. (운행거리 고정값의 [이전 입력 불러오기]·[이전 이력 지우기]와 같은 방식)
    - 날짜를 1개 체크하고 [선택한 날짜 불러오기] -> (차량, 날짜) 를 돌려준다.
    - 하나 이상 체크하고 [선택한 이력 지우기] -> 확인 후 이력에서 지우고 목록을 새로 보여 준다. (창은 그대로 열려 있음)
    - [닫기] 또는 이력이 없으면 None.
    get_entries(): [(차량, 날짜, 시각), ...] / delete_entries(항목들): 지운 개수 (파일을 못 쓰면 OSError)"""
    if not get_entries():
        messagebox.showinfo("안내", "저장된 이전 실행 날짜가 없습니다.", parent=parent)
        return None
    dlg = tk.Toplevel(parent)
    dlg.title("이전 실행 날짜")
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.grab_set()
    result = {'sel': None}
    tk.Label(dlg, justify='left', text="불러올 날짜를 1개 체크하세요. (여러 개를 체크해 [선택한 이력 지우기]로 지울 수도 있습니다)"
             ).grid(row=0, column=0, columnspan=2, padx=10, pady=(8, 4), sticky='w')
    canvas = tk.Canvas(dlg, width=400, height=230, highlightthickness=1, highlightbackground='#999999')
    sb = tk.Scrollbar(dlg, orient='vertical', command=canvas.yview)
    canvas.configure(yscrollcommand=sb.set)
    canvas.grid(row=1, column=0, padx=(10, 0), pady=6, sticky='nsew')
    sb.grid(row=1, column=1, padx=(0, 10), pady=6, sticky='ns')
    inner = tk.Frame(canvas)
    canvas.create_window((0, 0), window=inner, anchor='nw')
    inner.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
    canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-e.delta / 120), 'units'))
    count_var = tk.StringVar(value='')
    tk.Label(dlg, textvariable=count_var, fg='#555555').grid(row=2, column=0, columnspan=2, padx=10, sticky='w')
    checks = []                                                    # [(항목, BooleanVar, Checkbutton)]

    def render():
        for _e, _v, cb_ in checks:
            cb_.destroy()
        del checks[:]
        for r, e in enumerate(get_entries()):
            var = tk.BooleanVar(value=False)
            cb = tk.Checkbutton(inner, variable=var, anchor='w', justify='left', text=f"{e[0]}    {e[1]}    (최근 실행 {e[2]})")
            cb.bind('<MouseWheel>', lambda ev: canvas.yview_scroll(int(-ev.delta / 120), 'units'))
            cb.grid(row=r, column=0, sticky='w', padx=6, pady=1)
            checks.append((e, var, cb))
        count_var.set(f"전체 {len(checks)}건")

    def picked():
        return [e for e, var, _cb in checks if var.get()]

    def set_all(flag):
        for _e, var, _cb in checks:
            var.set(flag)

    def on_load():
        sel = picked()
        if len(sel) != 1:
            messagebox.showwarning("안내", "불러올 날짜를 정확히 1개만 체크하세요.", parent=dlg)
            return
        result['sel'] = (sel[0][0], sel[0][1])
        dlg.destroy()

    def on_delete():
        sel = picked()
        if not sel:
            messagebox.showwarning("안내", "지울 이력을 체크하세요.", parent=dlg)
            return
        if not messagebox.askyesno("이전 이력 지우기", f"선택한 {len(sel)}건을 이력에서 지울까요?\n\n"
                                   + "\n".join(f"{c}  {d}" for c, d, _w in sel[:15]) + (f"\n... 외 {len(sel) - 15}건" if len(sel) > 15 else "")
                                   + "\n\n※ 지운 이력은 되돌릴 수 없습니다.", parent=dlg):
            return
        try:
            n = delete_entries(sel)
        except OSError as e:
            messagebox.showerror("이전 이력 지우기", f"지우지 못했습니다.\n{e}", parent=dlg)
            return
        print(f"[안내] 실행 날짜 이력 {n}건을 지웠습니다.")
        render()

    render()
    bar = tk.Frame(dlg)
    bar.grid(row=3, column=0, columnspan=2, padx=10, pady=(6, 10), sticky='ew')
    tk.Button(bar, text="전체 선택", command=lambda: set_all(True)).pack(side='left', padx=2)
    tk.Button(bar, text="전체 해제", command=lambda: set_all(False)).pack(side='left', padx=2)
    tk.Button(bar, text="선택한 날짜 불러오기", command=on_load).pack(side='left', padx=(14, 2))
    tk.Button(bar, text="선택한 이력 지우기", command=on_delete).pack(side='left', padx=2)
    tk.Button(bar, text="닫기", width=8, command=dlg.destroy).pack(side='right')
    dlg.columnconfigure(0, weight=1)
    _center_on_parent(dlg, parent)
    parent.wait_window(dlg)
    return result['sel']


class _CarPicker:
    """처리 차량 선택기: 현재 선택을 보여 주는 칸 + [차량 선택 ▼] 버튼 -> 체크박스 창에서 여러 대를 고른다.
    콤보박스처럼 get()/set()/['values'] 를 지원하므로 설정 창의 나머지 코드는 그대로 쓴다.
    값 형식: '' (아무것도 고르지 않음) / '전체'(= ONLY_CARS=None) / '1799, 4474'.
    처음에는 비어 있고(안내 글자만 회색으로 보임), 체크박스 창에서 전부 고르면 '전체', 일부만 고르면 그 차량들, 하나도 안 고르면 다시 비어 있다."""

    _PLACEHOLDER = '차량을 선택하세요'

    def __init__(self, tk, win, cars):
        self.tk, self.win, self.cars, self._text = tk, win, cars, ''
        self.frame = tk.Frame(win)
        self.label = tk.Label(self.frame, text=self._PLACEHOLDER, fg='#999999', relief='sunken', bd=1, bg='white', anchor='center', padx=6, pady=2)
        self.label.pack(side='left', fill='x', expand=True)
        tk.Button(self.frame, text='차량 선택 ▼', command=self.open).pack(side='left', padx=(4, 0))

    def grid(self, **kw):
        self.frame.grid(**kw)

    def get(self):
        return self._text

    def set(self, text):
        self._text = (text or '').strip()
        if self._text:
            self.label.config(text=self._text, fg='#000000')
        else:
            self.label.config(text=self._PLACEHOLDER, fg='#999999')          # 비어 있으면 안내 글자(값은 '')

    def config(self, **kw):               # 콤보박스 전용 옵션(validate 등)은 무시
        pass

    def __setitem__(self, key, value):
        if key == 'values':               # 차량 목록 갱신 (맨 앞의 '전체'는 제외)
            self.cars = [c for c in value if c != '전체']

    def open(self):
        tk = self.tk
        from tkinter import messagebox
        cars = list(self.cars)
        if not cars:
            messagebox.showinfo("처리 차량", "차량 목록이 없습니다. [경로 입력]에서 운행거리 파일을 먼저 지정하세요.", parent=self.win)
            return
        cur = self._text
        chosen = set() if cur == '' else (set(cars) if cur == '전체' else {c for c in re.split(r'[,\s]+', cur) if c})
        top = tk.Toplevel(self.win)
        top.title("처리 차량 선택")
        top.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
        top.grab_set()
        tk.Label(top, text="적용할 차량을 체크하세요.",
                 justify='left').grid(row=0, column=0, columnspan=3, padx=12, pady=(10, 6), sticky='w')
        vars_ = {}
        for i, c in enumerate(cars):
            vars_[c] = tk.BooleanVar(value=(c in chosen))
            tk.Checkbutton(top, text=c, variable=vars_[c], anchor='w').grid(
                row=1 + i // 3, column=i % 3, padx=14, pady=2, sticky='w')
        last = 1 + (len(cars) - 1) // 3 + 1

        def set_all(flag):
            for v in vars_.values():
                v.set(flag)

        def on_ok():
            picked = [c for c in cars if vars_[c].get()]
            self.set('전체' if picked and len(picked) == len(cars) else ', '.join(picked))     # 전부 = 전체 / 일부 = 그 차량들 / 하나도 없음 = 비움
            top.destroy()

        bar = tk.Frame(top)
        bar.grid(row=last, column=0, columnspan=3, padx=10, pady=10, sticky='ew')
        tk.Button(bar, text="전체 선택", command=lambda: set_all(True)).pack(side='left', padx=4)
        tk.Button(bar, text="전체 해제", command=lambda: set_all(False)).pack(side='left', padx=4)
        tk.Button(bar, text="확인", width=8, command=on_ok).pack(side='left', padx=12)
        tk.Button(bar, text="취소", width=8, command=top.destroy).pack(side='right')
        _center_on_parent(top, self.win)
        self.win.wait_window(top)


class _DarkProgress:
    """검은 창에 어울리는 진행률 막대 (ttk 진행률 막대는 Windows 에서 색을 바꿀 수 없어 직접 그림)."""

    def __init__(self, tk, parent):
        self.canvas = tk.Canvas(parent, height=14, bg='#1A1A1A', highlightthickness=1, highlightbackground='#444444')
        self.value = 0.0
        self.bar = self.canvas.create_rectangle(0, 0, 0, 14, fill="#3EFF88", width=0) # 진행률 색상
        self.canvas.bind('<Configure>', lambda e: self._draw())

    def pack(self, **kw):
        self.canvas.pack(**kw)

    def __setitem__(self, key, value):
        if key == 'value':
            self.value = max(0.0, min(100.0, float(value)))
            self._draw()

    def __getitem__(self, key):
        return self.value if key == 'value' else None

    def _draw(self):
        self.canvas.coords(self.bar, 0, 0, self.canvas.winfo_width() * self.value / 100.0, 14)


class _InlineCheck:
    """화면 설정 창의 체크 표시(v) 하나를 콤보박스처럼 get()/set() 으로 다루는 값. 값은 'map' 종류의 이름('예'/'아니오')."""

    def __init__(self, var, kind):
        self.var, self.names = var, {True: kind[1][0][0], False: kind[1][1][0]}
        for lab, v in kind[1]:
            self.names[bool(v)] = lab

    def get(self):
        return self.names[bool(self.var.get())]

    def set(self, text):
        self.var.set(text == self.names[True])


def _make_color_tabs(tk, master):
    """윗부분에 메뉴 단추가 있고 아래에 선택한 메뉴의 내용이 보이는 위젯. ttk.Notebook 은 Windows 기본 모양에서
    탭 색과 음영을 바꿀 수 없어서, 메인 화면의 단추와 같은 입체 단추(tk.Button)로 직접 만들었다. 색·음영은 코드 상단 SETTINGS_TAB_* 값.
    - 열려 있지 않은 메뉴: 툭 튀어나온 단추 (raised)     - 열려 있는 메뉴: 음영으로 푹 눌린 단추 (sunken) + 굵은 글씨
    - 단추를 누르고 있는 동안에도 눌린 모양이 되고, 떼면 그 메뉴가 열린다.
    nb.add(프레임, text=이름) 으로 메뉴를 추가하고, 첫 번째 메뉴가 처음에 열린다."""
    import tkinter.font as tkfont

    class _Tabs(tk.Frame):
        def __init__(self, parent):
            super().__init__(parent)
            self.bar = tk.Frame(self)
            self.body = tk.Frame(self)
            self.bar.grid(row=0, column=0, sticky='ew', pady=(0, 3))
            self.body.grid(row=1, column=0, sticky='nsew')
            self.columnconfigure(0, weight=1)
            self.rowconfigure(1, weight=1)
            self.items = []                                          # [(메뉴 단추, 내용 프레임)]
            self.f_on = tkfont.nametofont('TkDefaultFont').copy()    # 열려 있는 메뉴는 굵게
            self.f_on.configure(weight='bold')

        def add(self, child, text=''):
            btn = tk.Button(self.bar, text=text, fg=settings.SETTINGS_TAB_FG, bg=settings.SETTINGS_TAB_BG, activeforeground=settings.SETTINGS_TAB_FG,
                            activebackground=settings.SETTINGS_TAB_BG_HOVER, bd=settings.SETTINGS_TAB_BORDER, relief='raised', padx=12, pady=4,
                            cursor='hand2', takefocus=0, command=lambda c=child: self.select(c))
            btn.pack(side='left', padx=2)
            child.grid(in_=self.body, row=0, column=0, sticky='nsew')
            self.items.append((btn, child))
            self.select(self.items[0][1])

        def select(self, child):
            for btn, fr in self.items:
                on = fr is child
                btn.configure(bg=settings.SETTINGS_TAB_BG_ACTIVE if on else settings.SETTINGS_TAB_BG, fg=settings.SETTINGS_TAB_FG,
                              activebackground=settings.SETTINGS_TAB_BG_ACTIVE if on else settings.SETTINGS_TAB_BG_HOVER,
                              relief='sunken' if on else 'raised', font=self.f_on if on else 'TkDefaultFont')
                if on:
                    fr.grid()
                else:
                    fr.grid_remove()
    return _Tabs(master)
