# -*- coding: utf-8 -*-
"""ui_screen.py - 화면 설정 창 (창 크기·위치·현황 창 색상 옵션)

[역할] - ask_screen_options : 메인 화면/다크모드/현황 화면/구간 조회 화면/단추 색상 메뉴로 나뉜 화면 설정 창. 창 크기를 늘리고 줄일 수 있고(메뉴 내용이 그에 맞춰 늘고 줄며, 길면 세로 스크롤), 아래 단추 줄은 항상 창 맨 아래에 있다.
       '단추 색상' 메뉴는 '메인 화면' / '운행거리 고정'(운행거리 고정값 입력 창) / '구간 조회로 입력'(구간 조회로 고정값 입력 창) 묶음으로 나뉜다. 확인하면 값을 적용하고 저장.
[이 파일을 고치는 경우] 화면 설정 창의 모양과 동작을 바꿀 때. 항목 표(UI_SPECS)는 specs.py, 색은 settings.py.
[불러다 쓰는 파일] ui_main.py
[이 파일이 부르는 파일] settings.py, specs.py, storage.py, winutil.py, widgets.py, ui_env_tab.py
"""
import os
import re
import settings
from specs import BTN_DEFAULT_BG, BTN_DEFAULT_FG, MAIN_BUTTONS, PERIOD_BUTTONS, PIN_BUTTONS, REPORT_BUTTONS, UI_INLINE, UI_SEPARATORS, UI_SPECS, _UI_DEFAULTS, _color_to_text, _text_to_color, _ui_from_text, _ui_get, _ui_set, _ui_to_text, _ui_values
from storage import _save_ui
from ui_env_tab import add_env_tab
from widgets import _InlineCheck, _make_color_tabs
from winutil import _center_on_parent, _hide_until_ready, _refresh_theme, _schedule_fade_in


def ask_screen_options(parent):
    """화면 설정 창(풀다운 메뉴). [확인]이면 값을 적용(+체크 시 저장)하고 True, 취소/닫기는 False."""
    import tkinter as tk
    from tkinter import ttk, messagebox
    if not _UI_DEFAULTS:
        _UI_DEFAULTS.update({k: _ui_get(k) for k, _l, _kind, _t in UI_SPECS})
    dlg = tk.Toplevel(parent)
    dlg.title("화면 설정")
    dlg.resizable(True, True)                                             # 창 크기 조절 가능: 메뉴 내용이 창 크기에 맞춰 늘고 줄고, 아래 단추 줄은 맨 아래에 붙어 있다
    _hide_until_ready(dlg)
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.grab_set()
    result = {'ok': False}
    tk.Label(dlg, justify='left', fg='#1F2F5C', font=('맑은 고딕', 10, 'bold'),
             text="창 크기·위치·표시 방식과 현황 창 색상을 목록에서 고르세요. (숫자·색상은 직접 입력도 가능)"
             ).grid(row=0, column=0, columnspan=2, padx=12, pady=(10, 4), sticky='w')
    nb = _make_color_tabs(tk, dlg)                                        # 위쪽 메뉴: 메인 화면의 단추와 같은 입체 단추 (글자 회색 / 바탕 파랑 / 코드 상단 SETTINGS_TAB_*)
    nb.grid(row=1, column=0, columnspan=2, padx=10, pady=4, sticky='nsew')
    try:                                                                  # 메뉴 내용 칸이 창 크기를 따라 늘고 줄게 한다
        nb.body.rowconfigure(0, weight=1)
        nb.body.columnconfigure(0, weight=1)
    except AttributeError:
        pass
    frames, rows, boxes, swatches, row_of = {}, {}, {}, {}, {}
    scroll_cvs = {}                                                       # 메뉴마다 있는 스크롤 판 {Canvas: (안쪽 Frame, 스크롤바 상태)}

    def make_tab_frame(tab):
        """메뉴 하나의 내용 칸. 안쪽 칸이 보이는 칸보다 길어지면 오른쪽에 스크롤바가 생겨 세로로 내릴 수 있다. 반환: 항목을 놓을 안쪽 칸."""
        outer = tk.Frame(nb)
        cv = tk.Canvas(outer, highlightthickness=0, bd=0, yscrollincrement=20)
        sb = ttk.Scrollbar(outer, orient='vertical', command=cv.yview)
        cv.configure(yscrollcommand=sb.set)
        inner = tk.Frame(cv)
        wid = cv.create_window((0, 0), window=inner, anchor='nw')
        cv.pack(side='left', fill='both', expand=True)
        state = {'sb': False}

        def sync(_e=None):
            cv.configure(scrollregion=(0, 0, inner.winfo_reqwidth(), inner.winfo_reqheight()))
            cv.itemconfigure(wid, width=max(cv.winfo_width(), inner.winfo_reqwidth()))
            need = inner.winfo_reqheight() > cv.winfo_height() + 1
            if need and not state['sb']:
                sb.pack(side='right', fill='y')
                state['sb'] = True
            elif not need and state['sb']:
                sb.pack_forget()
                state['sb'] = False
                cv.yview_moveto(0)
        inner.bind('<Configure>', sync)
        cv.bind('<Configure>', sync)
        scroll_cvs[cv] = (inner, state)
        nb.add(outer, text=f"  {tab}  ")
        return inner

    for _k, _l, _kind, tab in UI_SPECS:
        if tab not in frames:
            frames[tab] = make_tab_frame(tab)
            rows[tab] = 1 if tab == '다크모드' else 0                      # 다크모드 메뉴는 맨 윗줄(0)에 색 미리보기를 놓는다
            frames[tab].columnconfigure(1, weight=1)

    def refresh_swatch(key, kind):
        try:
            swatches[key].configure(bg=_text_to_color(boxes[key].get()))
        except Exception:
            pass

    def pick_color(key, title, after=None):
        """[선택] 단추: Windows 색 선택 창을 열어 고른 색을 그 줄의 색 칸에 넣는다. 취소하면 그대로. after = 고른 뒤 따로 할 일(미리보기 갱신 등)"""
        from tkinter import colorchooser
        try:
            init = _text_to_color(boxes[key].get())
        except ValueError:
            init = '#FFFFFF'
        _rgb, hexv = colorchooser.askcolor(color=init, parent=dlg, title=title)
        if hexv:
            boxes[key].set(_color_to_text(hexv.upper()))
            if key in swatches:
                refresh_swatch(key, None)
            if after:
                after()

    def pick_image(key):
        """[찾아보기] 단추: 그림 파일을 골라 그 줄의 칸에 넣는다. 취소하면 그대로."""
        from tkinter import filedialog
        p = filedialog.askopenfilename(parent=dlg, title="배너 그림 파일 선택",
                                       filetypes=[("그림 파일", "*.png *.jpg *.jpeg *.gif *.bmp *.ico *.webp"), ("모든 파일", "*.*")])
        if p:
            boxes[key].set(p.replace('/', os.sep))

    for key, label, kind, tab in UI_SPECS:
        if key in UI_INLINE or key.startswith(('BTN_', 'PBTN_', 'QBTN_', 'RBTN_')):               # 다른 줄 오른쪽에 체크로 놓을 항목 / '단추 색상' 메뉴의 항목은 아래에서 따로 만든다
            continue
        fr, r = frames[tab], rows[tab]
        if key in UI_SEPARATORS:                                     # 같은 메뉴 안에서 항목 묶음을 가르는 작은 제목 줄 (specs.UI_SEPARATORS)
            tk.Label(fr, text=UI_SEPARATORS[key], anchor='w', font=('맑은 고딕', 9, 'bold'), fg='#1F2F5C', bg='#DCE6F5', relief='ridge', bd=1, pady=2
                     ).grid(row=r, column=0, columnspan=4, padx=8, pady=(10, 4), sticky='ew')
            r += 1
        rows[tab] = r + 1
        row_of[key] = (tab, r)
        tk.Label(fr, text=label, anchor='w', relief='groove', bd=1, padx=6, pady=3
                 ).grid(row=r, column=0, padx=(8, 0), pady=2, sticky='ew')
        cb = ttk.Combobox(fr, values=_ui_values(kind), width=24, justify='center',
                          state='readonly' if kind[0] == 'map' else 'normal')
        cb.set(_ui_to_text(kind, _ui_get(key)))
        cb.grid(row=r, column=1, padx=6, pady=2, sticky='ew')
        if kind[0] in ('px', 'fontsize'):                            # 숫자 칸: 숫자 이외 입력 차단
            cb.config(validate='key', validatecommand=(dlg.register(lambda P: re.fullmatch(r'[0-9]*', P) is not None), '%P'))
        elif kind[0] == 'float':
            cb.config(validate='key', validatecommand=(dlg.register(lambda P: re.fullmatch(r'[0-9]*\.?[0-9]*', P) is not None), '%P'))
        elif kind[0] == 'color':                                     # 색상 칸: 오른쪽에 색 견본
            sw = tk.Label(fr, width=4, relief='sunken', bd=1, bg=_ui_get(key))
            sw.grid(row=r, column=2, padx=(0, 2), pady=2)
            swatches[key] = sw
            tk.Button(fr, text="선택", command=lambda k=key, t=label: pick_color(k, t, after=(refresh_dark_preview if k.startswith('DARK_') else None))
                      ).grid(row=r, column=3, padx=(0, 8), pady=2)     # Windows 색 선택 창
            cb.bind('<<ComboboxSelected>>', lambda e, k=key, kd=kind: refresh_swatch(k, kd))
            cb.bind('<KeyRelease>', lambda e, k=key, kd=kind: refresh_swatch(k, kd))
        elif kind[0] == 'path':                                      # 그림 파일 칸: 오른쪽에 [찾아보기] [기본 그림]
            tk.Button(fr, text="찾아보기", command=lambda k=key: pick_image(k)).grid(row=r, column=2, padx=(0, 2), pady=2)
            tk.Button(fr, text="기본 그림", command=lambda k=key: boxes[k].set('')).grid(row=r, column=3, padx=(0, 8), pady=2)
        boxes[key] = cb

    # ---- '다크모드' 메뉴 맨 위: 다크 모드 색 미리보기 (아래 다크 모드 색을 바꾸면 바로 바뀐다) ----
    dark_pv = {}

    def refresh_dark_preview():
        def g(k):
            try:
                return _text_to_color(boxes['DARK_' + k].get())
            except Exception:                                        # 입력 도중의 잘못된 색은 건너뛴다 (확인을 누를 때 오류로 알려 준다)
                return '#808080'
        try:
            dark_pv['area'].configure(bg=g('BG'))
            dark_pv['edge'].configure(bg=g('EDGE'))
            dark_pv['text'].configure(bg=g('BG'), fg=g('FG'))
            dark_pv['dis'].configure(bg=g('BG'), fg=g('DISABLED_FG'))
            dark_pv['entry'].configure(bg=g('INPUT_BG'), fg=g('INPUT_FG'), insertbackground=g('INPUT_FG'))
            dark_pv['btn'].configure(bg=g('BUTTON_BG'), fg=g('BUTTON_FG'), activebackground=g('SELECT_BG'), activeforeground=g('SELECT_FG'))
            dark_pv['sel'].configure(bg=g('SELECT_BG'), fg=g('SELECT_FG'))
            dark_pv['head'].configure(bg=g('HEADING_BG'), fg=g('HEADING_FG'))
            dark_pv['tab1'].configure(bg=g('TAB_SELECT_BG'), fg=g('TAB_SELECT_FG'))
            dark_pv['tab2'].configure(bg=g('TAB_BG'), fg=g('TAB_FG'))
            dark_pv['scroll'].configure(bg=g('SCROLL_BG'))
        except tk.TclError:
            pass

    if '다크모드' in frames:
        pbox = tk.LabelFrame(frames['다크모드'], text="다크 모드 미리보기  (아래 '다크 모드' 색을 바꾸면 바로 바뀝니다)")
        pbox.grid(row=0, column=0, columnspan=4, padx=8, pady=(6, 4), sticky='ew')
        area = tk.Frame(pbox, padx=10, pady=8)
        area.__dict__['_theme_skip_tree'] = True                     # 색 미리보기는 다크 모드/창 색 적용에서 제외 (설정한 색 그대로 보이게)
        area.pack(fill='x', padx=6, pady=6)
        dark_pv['area'] = area
        dark_pv['tab1'] = tk.Label(area, text="  선택한 탭  ", padx=4, pady=2)
        dark_pv['tab2'] = tk.Label(area, text="  다른 탭  ", padx=4, pady=2)
        dark_pv['edge'] = tk.Frame(area, height=2)
        dark_pv['text'] = tk.Label(area, text="일반 글자", anchor='w')
        dark_pv['dis'] = tk.Label(area, text="비활성 글자", anchor='w')
        dark_pv['entry'] = tk.Entry(area, width=16)
        dark_pv['entry'].insert(0, "입력한 글자")
        dark_pv['btn'] = tk.Button(area, text="단추", width=8, command=lambda: None, takefocus=0)
        dark_pv['sel'] = tk.Label(area, text="  선택한 칸  ", padx=4, pady=2)
        dark_pv['head'] = tk.Label(area, text="  표 머리글  ", padx=4, pady=2)
        dark_pv['scroll'] = tk.Frame(area, height=10)
        for w_ in dark_pv.values():
            if w_ is not area:
                w_.__dict__['_theme_skip'] = True
        dark_pv['tab1'].grid(row=0, column=0, sticky='w')
        dark_pv['tab2'].grid(row=0, column=1, sticky='w', padx=(2, 0))
        dark_pv['edge'].grid(row=1, column=0, columnspan=6, sticky='ew', pady=(0, 6))
        dark_pv['text'].grid(row=2, column=0, sticky='w')
        dark_pv['dis'].grid(row=2, column=1, sticky='w', padx=(8, 0))
        dark_pv['entry'].grid(row=2, column=2, padx=8)
        dark_pv['btn'].grid(row=2, column=3, padx=(0, 8))
        dark_pv['sel'].grid(row=3, column=0, sticky='w', pady=(6, 0))
        dark_pv['head'].grid(row=3, column=1, sticky='w', pady=(6, 0), padx=(8, 0))
        dark_pv['scroll'].grid(row=4, column=0, columnspan=6, sticky='ew', pady=(8, 0))
        for k_ in [k for k in boxes if k.startswith('DARK_') and k != 'DARK_MODE']:
            boxes[k_].bind('<<ComboboxSelected>>', lambda e: refresh_dark_preview(), add='+')
            boxes[k_].bind('<KeyRelease>', lambda e: refresh_dark_preview(), add='+')
        refresh_dark_preview()

    for key, host in UI_INLINE.items():                              # 예) "창 크기 조절" 줄 오른쪽에 "글자 크기도 비율에 맞게" 체크
        _spec = next(sp for sp in UI_SPECS if sp[0] == key)
        _tab, _r = row_of[host]
        _var = tk.BooleanVar(value=bool(_ui_get(key)))
        tk.Checkbutton(frames[_tab], variable=_var, text=_spec[1], anchor='w'
                       ).grid(row=_r, column=2, padx=(0, 8), pady=2, sticky='w')
        boxes[key] = _InlineCheck(_var, _spec[2])

    # ---- '단추 색상' 메뉴: 묶음(메인 화면 / 운행거리 고정 / 구간 조회로 입력)마다 단추를 한 줄에 하나씩, 배경색·글자색과 미리보기 ----
    previews = {}                                                    # 배경색 항목 키 -> 미리보기 단추
    preview_pairs = []                                               # [(배경색 키, 글자색 키)]

    def refresh_preview(bg_key, fg_key):
        try:
            bg, fg = _text_to_color(boxes[bg_key].get()), _text_to_color(boxes[fg_key].get())
            previews[bg_key].configure(bg=bg, fg=fg, activebackground=bg, activeforeground=fg)
        except Exception:                                            # 입력 도중의 잘못된 색은 미리보기만 건너뛴다 (확인을 누를 때 오류로 알려 준다)
            pass

    def choose_color(key, bg_key, fg_key, title):
        pick_color(key, title, after=lambda: refresh_preview(bg_key, fg_key))

    def build_button_group(fr, r0, title, names, pre_bg, pre_fg, note):
        """'단추 색상' 메뉴의 묶음 하나(제목 줄 + 안내 + '모든 단추에 같은 색' + 단추별 줄)를 r0 줄부터 만든다. 반환: 다음 빈 줄 번호."""
        tk.Label(fr, text=title, anchor='w', font=('맑은 고딕', 9, 'bold'), fg='#1F2F5C', bg='#DCE6F5', relief='ridge', bd=1, pady=2
                 ).grid(row=r0, column=0, columnspan=6, padx=8, pady=(10, 4), sticky='ew')
        tk.Label(fr, justify='left', fg='gray', anchor='w', text=note, wraplength=640         # 안내 글이 길어도 창이 옆으로 늘어나지 않게 줄을 바꾼다
                 ).grid(row=r0 + 1, column=0, columnspan=6, padx=8, pady=(0, 6), sticky='w')
        tk.Label(fr, text="모든 단추에 같은 색", anchor='w', relief='groove', bd=1, padx=6, pady=3
                 ).grid(row=r0 + 2, column=0, padx=(8, 0), pady=2, sticky='ew')
        all_bg = ttk.Combobox(fr, values=_ui_values(('color',)), width=16, justify='center')
        all_fg = ttk.Combobox(fr, values=_ui_values(('color',)), width=16, justify='center')
        all_bg.set(_color_to_text(BTN_DEFAULT_BG))
        all_fg.set(_color_to_text(BTN_DEFAULT_FG))
        all_bg.grid(row=r0 + 2, column=1, padx=6, pady=2, sticky='ew')
        all_fg.grid(row=r0 + 2, column=3, padx=6, pady=2, sticky='ew')

        def apply_all():
            try:
                bg, fg = _text_to_color(all_bg.get()), _text_to_color(all_fg.get())
            except ValueError as e:
                messagebox.showerror("입력 오류", f"[단추 색상] {title} - 모든 단추에 같은 색: {e}", parent=dlg)
                return
            for b in names:
                boxes[f'{pre_bg}{b}'].set(_color_to_text(bg))
                boxes[f'{pre_fg}{b}'].set(_color_to_text(fg))
                refresh_preview(f'{pre_bg}{b}', f'{pre_fg}{b}')
        tk.Button(fr, text="모두 적용", command=apply_all).grid(row=r0 + 2, column=5, padx=(0, 8), pady=2, sticky='ew')
        for c_, h_ in ((0, "단추"), (1, "배경색"), (3, "글자색"), (5, "미리보기")):
            tk.Label(fr, text=h_, font=('맑은 고딕', 9, 'bold'), bg='#DCE6F5', fg='#1F2F5C', relief='ridge', bd=2, pady=2
                     ).grid(row=r0 + 3, column=c_, columnspan=2 if c_ in (1, 3) else 1, padx=(8 if c_ == 0 else 0, 8 if c_ == 5 else 0), pady=(4, 2), sticky='ew')
        for i_, b in enumerate(names):
            r = r0 + 4 + i_
            bg_key, fg_key = f'{pre_bg}{b}', f'{pre_fg}{b}'
            tk.Label(fr, text=b, anchor='w', relief='groove', bd=1, padx=6, pady=3).grid(row=r, column=0, padx=(8, 0), pady=1, sticky='ew')
            for col, key in ((1, bg_key), (3, fg_key)):
                cb = ttk.Combobox(fr, values=_ui_values(('color',)), width=16, justify='center')
                cb.set(_ui_to_text(('color',), _ui_get(key)))
                cb.grid(row=r, column=col, padx=(6, 0), pady=1, sticky='ew')
                cb.bind('<<ComboboxSelected>>', lambda e, bk=bg_key, fk=fg_key: refresh_preview(bk, fk))
                cb.bind('<KeyRelease>', lambda e, bk=bg_key, fk=fg_key: refresh_preview(bk, fk))
                tk.Button(fr, text="선택", command=lambda k=key, bk=bg_key, fk=fg_key, b_=b: choose_color(
                    k, bk, fk, f"{title} - {b_} {'배경색' if k == bk else '글자색'}")).grid(row=r, column=col + 1, padx=(2, 4), pady=1)
                boxes[key] = cb
            pv = tk.Button(fr, text=b, padx=10, command=lambda: None, takefocus=0)      # 폭을 정해 두지 않아 글자가 잘리지 않는다 (칸은 가장 긴 글자의 단추에 맞춰진다)
            pv.grid(row=r, column=5, padx=(0, 8), pady=1, sticky='ew')
            previews[bg_key] = pv
            preview_pairs.append((bg_key, fg_key))
            refresh_preview(bg_key, fg_key)
        return r0 + 4 + len(names)

    if '단추 색상' in frames:
        nxt = build_button_group(
            frames['단추 색상'], 0, "메인 화면", MAIN_BUTTONS, 'BTN_BG:', 'BTN_FG:',
            "메인 화면의 단추마다 배경색·글자색을 정합니다. 색은 목록에서 고르거나 #RRGGBB 로 입력하고, [선택]으로 색 선택 창을 열 수도 있습니다.\n"
            f"기본값({BTN_DEFAULT_BG} / {BTN_DEFAULT_FG})으로 두면 그 단추는 색을 바꾸지 않습니다. 바꾼 색은 [확인] 뒤 메인 화면에 바로 적용됩니다.")
        nxt = build_button_group(
            frames['단추 색상'], nxt, "운행거리 고정", PIN_BUTTONS, 'PBTN_BG:', 'PBTN_FG:',
            "메인 화면의 [운행거리 고정] 단추로 여는 '운행거리 고정값 입력' 창의 단추마다 배경색·글자색을 정합니다. (다른 묶음과는 따로 저장됩니다)\n"
            "'삭제'는 입력 줄마다 있는 단추라 정하면 모든 줄에 같은 색이 입혀집니다. 기본값으로 두면 색을 바꾸지 않고, 바꾼 색은 그 창을 다음에 열 때부터 적용됩니다.")
        nxt = build_button_group(
            frames['단추 색상'], nxt, "구간 조회로 입력", PERIOD_BUTTONS, 'QBTN_BG:', 'QBTN_FG:',
            "[구간 조회로 입력] 단추로 여는 '구간 조회로 고정값 입력' 창의 단추마다 배경색·글자색을 정합니다. (다른 묶음과는 따로 저장됩니다)\n"
            "이 창에서 여는 조회 이력·설명 같은 작은 창의 단추는 포함하지 않습니다. 기본값으로 두면 색을 바꾸지 않고, 바꾼 색은 그 창을 다음에 열 때부터 적용됩니다.")
        build_button_group(
            frames['단추 색상'], nxt, "통합 출력", REPORT_BUTTONS, 'RBTN_BG:', 'RBTN_FG:',
            "메인 화면의 [통합 출력] 단추로 여는 '차량운행일지 통합 출력' 창의 단추마다 배경색·글자색을 정합니다. (다른 묶음과는 따로 저장됩니다)\n"
            "기본값으로 두면 단추 모양을 그대로 두고, 색을 바꾼 단추만 색이 있는 단추 모양으로 바뀝니다. 이 창에서 여는 설정 창·안내 창의 단추는 포함하지 않으며, 바꾼 색은 그 창을 다음에 열 때부터 적용됩니다.")

    # ---- 처음 창 크기: 가장 긴 메뉴가 들어가되 화면을 넘지 않게. 그 뒤에는 창을 늘리고 줄이는 대로 메뉴 칸이 따라 움직인다 ----
    dlg.update_idletasks()
    sb_w = 20                                                        # 스크롤바가 생겨도 오른쪽 단추가 가려지지 않게 남겨 두는 폭
    tallest = max((inner.winfo_reqheight() for inner, _s in scroll_cvs.values()), default=300)
    widest = max((inner.winfo_reqwidth() for inner, _s in scroll_cvs.values()), default=600)
    cap = max(320, int(dlg.winfo_screenheight() * 0.78) - 260)       # 제목·저장 체크·단추 줄 자리를 뺀 높이
    start_h = min(tallest, cap)
    for cv_ in scroll_cvs:
        cv_.configure(width=widest + sb_w, height=start_h)
    min_cv_h = 160                                                   # 창을 줄일 때 메뉴 칸이 이보다 작아지지 않게
    dlg.update_idletasks()
    dlg.minsize(min(dlg.winfo_reqwidth(), dlg.winfo_screenwidth()), max(dlg.winfo_reqheight() - max(start_h - min_cv_h, 0), 300))

    def on_wheel(e):
        w_ = dlg.winfo_containing(e.x_root, e.y_root)
        while w_ is not None and w_ not in scroll_cvs:
            w_ = getattr(w_, 'master', None)
        if w_ is not None and scroll_cvs[w_][1]['sb']:
            w_.yview_scroll(int(-e.delta / 120) * 3, 'units')
    dlg.bind('<MouseWheel>', on_wheel)

    def bind_combo_wheel(w_):                                        # 콤보박스 위에서 휠을 돌려도 값이 바뀌지 않고 메뉴가 스크롤되게
        for k_ in w_.winfo_children():
            if k_.winfo_class() == 'TCombobox':
                k_.bind('<MouseWheel>', lambda e: (on_wheel(e), 'break')[1])
            bind_combo_wheel(k_)
    for inner_, _s in scroll_cvs.values():
        bind_combo_wheel(inner_)

    add_env_tab(tk, ttk, messagebox, nb, dlg, dlg.destroy)             # 맨 오른쪽 메뉴: 환경설정 저장/불러오기 (불러오면 이 창은 저장 없이 닫힘)

    save_var = tk.BooleanVar(value=True)
    tk.Checkbutton(dlg, variable=save_var, anchor='w', justify='left',
                   text="이 화면 설정을 다음에도 계속 사용 (체크 해제 시 한번만 적용)"
                   ).grid(row=2, column=0, columnspan=2, padx=10, pady=(6, 0), sticky='w')
    tk.Label(dlg, fg='gray', anchor='w', text=f"저장 위치: {settings.PATH_CONFIG_FILE}"
             ).grid(row=3, column=0, columnspan=2, padx=12, sticky='w')

    def reset():
        for key, _l, kind, _t in UI_SPECS:
            boxes[key].set(_ui_to_text(kind, _UI_DEFAULTS[key]))
            if key in swatches:
                refresh_swatch(key, kind)
        for pair_ in preview_pairs:
            refresh_preview(*pair_)
        if dark_pv:
            refresh_dark_preview()

    def on_ok():
        new, errors = {}, []
        for key, label, kind, tab in UI_SPECS:
            try:
                new[key] = _ui_from_text(kind, boxes[key].get())
            except ValueError as e:
                errors.append(f"[{tab}] {label}: {e}")
        if not errors and new['FIT_FONT_SCALE_RANGE[0]'] > new['FIT_FONT_SCALE_RANGE[1]']:
            errors.append("[메인 화면] 글자 크기 최소 배율이 최대 배율보다 클 수 없습니다.")
        if errors:
            messagebox.showerror("입력 오류", "\n".join(errors), parent=dlg)
            return
        for key, val in new.items():
            _ui_set(key, val)
        print(f"[안내] {_save_ui(new)}" if save_var.get() else "[안내] 화면 설정은 이번 실행에만 적용합니다. (저장된 설정은 그대로)")
        try:
            _refresh_theme(parent)                                   # 다크 모드·창 배경색: 열려 있는 모든 창에 바로 적용
        except Exception:
            pass
        result['ok'] = True
        dlg.destroy()

    bar = tk.Frame(dlg)
    bar.grid(row=4, column=0, columnspan=2, padx=10, pady=10, sticky='ew')
    tk.Button(bar, text="기본값 복원", command=reset).pack(side='left')
    tk.Button(bar, text="확인", width=8, command=on_ok).pack(side='left', padx=12)
    tk.Button(bar, text="취소", width=8, command=dlg.destroy).pack(side='right')
    dlg.columnconfigure(0, weight=1)
    dlg.rowconfigure(1, weight=1)                                       # 세로로 늘어나는 것은 메뉴 칸(1행)뿐 — 저장 체크·저장 위치·단추 줄(2~4행)은 항상 맨 아래
    _center_on_parent(dlg, parent)
    _schedule_fade_in(dlg)
    parent.wait_window(dlg)
    return result['ok']
