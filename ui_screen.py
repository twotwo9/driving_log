# -*- coding: utf-8 -*-
"""ui_screen.py - 화면 설정 창 (창 크기·위치·현황 창 색상 옵션)

[역할] - ask_screen_options : 메인 화면/현황 창/색상·글자 메뉴로 나뉜 화면 설정 창. 확인하면 값을 적용하고 저장.
[이 파일을 고치는 경우] 화면 설정 창의 모양과 동작을 바꿀 때. 항목 표(UI_SPECS)는 specs.py, 색은 settings.py.
[불러다 쓰는 파일] ui_main.py
[이 파일이 부르는 파일] settings.py, specs.py, storage.py, winutil.py, widgets.py
"""
import re
import settings
from specs import BTN_DEFAULT_BG, BTN_DEFAULT_FG, MAIN_BUTTONS, UI_INLINE, UI_SPECS, _UI_DEFAULTS, _color_to_text, _text_to_color, _ui_from_text, _ui_get, _ui_set, _ui_to_text, _ui_values
from storage import _save_ui
from widgets import _InlineCheck, _make_color_tabs
from winutil import _center_on_parent, _hide_until_ready, _schedule_fade_in


def ask_screen_options(parent):
    """화면 설정 창(풀다운 메뉴). [확인]이면 값을 적용(+체크 시 저장)하고 True, 취소/닫기는 False."""
    import tkinter as tk
    from tkinter import ttk, messagebox
    if not _UI_DEFAULTS:
        _UI_DEFAULTS.update({k: _ui_get(k) for k, _l, _kind, _t in UI_SPECS})
    dlg = tk.Toplevel(parent)
    dlg.title("화면 설정")
    _hide_until_ready(dlg)
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.grab_set()
    result = {'ok': False}
    tk.Label(dlg, justify='left', fg='#1F2F5C', font=('맑은 고딕', 10, 'bold'),
             text="창 크기·위치·표시 방식과 현황 창 색상을 목록에서 고르세요. (숫자·색상은 직접 입력도 가능)"
             ).grid(row=0, column=0, columnspan=2, padx=12, pady=(10, 4), sticky='w')
    nb = _make_color_tabs(tk, dlg)                                        # 위쪽 메뉴: 메인 화면의 단추와 같은 입체 단추 (글자 회색 / 바탕 파랑 / 코드 상단 SETTINGS_TAB_*)
    nb.grid(row=1, column=0, columnspan=2, padx=10, pady=4, sticky='nsew')
    frames, rows, boxes, swatches, row_of = {}, {}, {}, {}, {}
    for _k, _l, _kind, tab in UI_SPECS:
        if tab not in frames:
            frames[tab] = tk.Frame(nb)
            rows[tab] = 0
            nb.add(frames[tab], text=f"  {tab}  ")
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

    for key, label, kind, tab in UI_SPECS:
        if key in UI_INLINE or key.startswith('BTN_'):               # 다른 줄 오른쪽에 체크로 놓을 항목 / '단추 색상' 메뉴의 항목은 아래에서 따로 만든다
            continue
        fr, r = frames[tab], rows[tab]
        rows[tab] += 1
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
            tk.Button(fr, text="선택", command=lambda k=key, t=label: pick_color(k, t)).grid(row=r, column=3, padx=(0, 8), pady=2)     # Windows 색 선택 창
            cb.bind('<<ComboboxSelected>>', lambda e, k=key, kd=kind: refresh_swatch(k, kd))
            cb.bind('<KeyRelease>', lambda e, k=key, kd=kind: refresh_swatch(k, kd))
        boxes[key] = cb

    for key, host in UI_INLINE.items():                              # 예) "창 크기 조절" 줄 오른쪽에 "글자 크기도 비율에 맞게" 체크
        _spec = next(sp for sp in UI_SPECS if sp[0] == key)
        _tab, _r = row_of[host]
        _var = tk.BooleanVar(value=bool(_ui_get(key)))
        tk.Checkbutton(frames[_tab], variable=_var, text=_spec[1], anchor='w'
                       ).grid(row=_r, column=2, padx=(0, 8), pady=2, sticky='w')
        boxes[key] = _InlineCheck(_var, _spec[2])

    # ---- '단추 색상' 메뉴: 메인 화면의 모든 단추를 한 줄에 하나씩, 배경색·글자색과 미리보기 ----
    previews = {}                                                    # 단추 이름 -> 미리보기 단추

    def refresh_preview(b):
        try:
            bg, fg = _text_to_color(boxes[f'BTN_BG:{b}'].get()), _text_to_color(boxes[f'BTN_FG:{b}'].get())
            previews[b].configure(bg=bg, fg=fg, activebackground=bg, activeforeground=fg)
        except Exception:                                            # 입력 도중의 잘못된 색은 미리보기만 건너뛴다 (확인을 누를 때 오류로 알려 준다)
            pass

    def choose_color(key, b):
        pick_color(key, f"{b} {'배경색' if key.startswith('BTN_BG:') else '글자색'}", after=lambda: refresh_preview(b))

    if '단추 색상' in frames:
        fr = frames['단추 색상']
        tk.Label(fr, justify='left', fg='gray', anchor='w',
                 text="메인 화면의 단추마다 배경색·글자색을 정합니다. 색은 목록에서 고르거나 #RRGGBB 로 입력하고, [선택]으로 색 선택 창을 열 수도 있습니다.\n"
                      f"기본값({BTN_DEFAULT_BG} / {BTN_DEFAULT_FG})으로 두면 그 단추는 색을 바꾸지 않습니다. 바꾼 색은 [확인] 뒤 메인 화면에 바로 적용됩니다."
                 ).grid(row=0, column=0, columnspan=6, padx=8, pady=(4, 6), sticky='w')
        tk.Label(fr, text="모든 단추에 같은 색", anchor='w', relief='groove', bd=1, padx=6, pady=3).grid(row=1, column=0, padx=(8, 0), pady=2, sticky='ew')
        all_bg = ttk.Combobox(fr, values=_ui_values(('color',)), width=22, justify='center')
        all_fg = ttk.Combobox(fr, values=_ui_values(('color',)), width=22, justify='center')
        all_bg.set(_color_to_text(BTN_DEFAULT_BG))
        all_fg.set(_color_to_text(BTN_DEFAULT_FG))
        all_bg.grid(row=1, column=1, padx=6, pady=2, sticky='ew')
        all_fg.grid(row=1, column=3, padx=6, pady=2, sticky='ew')

        def apply_all():
            try:
                bg, fg = _text_to_color(all_bg.get()), _text_to_color(all_fg.get())
            except ValueError as e:
                messagebox.showerror("입력 오류", f"[단추 색상] 모든 단추에 같은 색: {e}", parent=dlg)
                return
            for b in MAIN_BUTTONS:
                boxes[f'BTN_BG:{b}'].set(_color_to_text(bg))
                boxes[f'BTN_FG:{b}'].set(_color_to_text(fg))
                refresh_preview(b)
        tk.Button(fr, text="모두 적용", command=apply_all).grid(row=1, column=5, padx=(0, 8), pady=2, sticky='ew')
        for c_, h_ in ((0, "단추"), (1, "배경색"), (3, "글자색"), (5, "미리보기")):
            tk.Label(fr, text=h_, font=('맑은 고딕', 9, 'bold'), bg='#DCE6F5', fg='#1F2F5C', relief='ridge', bd=2, pady=2
                     ).grid(row=2, column=c_, columnspan=2 if c_ in (1, 3) else 1, padx=(8 if c_ == 0 else 0, 8 if c_ == 5 else 0), pady=(4, 2), sticky='ew')
        for i, b in enumerate(MAIN_BUTTONS):
            r = 3 + i
            tk.Label(fr, text=b, anchor='w', relief='groove', bd=1, padx=6, pady=3).grid(row=r, column=0, padx=(8, 0), pady=1, sticky='ew')
            for col, key in ((1, f'BTN_BG:{b}'), (3, f'BTN_FG:{b}')):
                cb = ttk.Combobox(fr, values=_ui_values(('color',)), width=22, justify='center')
                cb.set(_ui_to_text(('color',), _ui_get(key)))
                cb.grid(row=r, column=col, padx=(6, 0), pady=1, sticky='ew')
                cb.bind('<<ComboboxSelected>>', lambda e, b_=b: refresh_preview(b_))
                cb.bind('<KeyRelease>', lambda e, b_=b: refresh_preview(b_))
                tk.Button(fr, text="선택", command=lambda k=key, b_=b: choose_color(k, b_)).grid(row=r, column=col + 1, padx=(2, 4), pady=1)
                boxes[key] = cb
            pv = tk.Button(fr, text=b, width=14, command=lambda: None, takefocus=0)
            pv.grid(row=r, column=5, padx=(0, 8), pady=1, sticky='ew')
            previews[b] = pv
            refresh_preview(b)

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
        for b in MAIN_BUTTONS:
            refresh_preview(b)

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
        result['ok'] = True
        dlg.destroy()

    bar = tk.Frame(dlg)
    bar.grid(row=4, column=0, columnspan=2, padx=10, pady=10, sticky='ew')
    tk.Button(bar, text="기본값 복원", command=reset).pack(side='left')
    tk.Button(bar, text="확인", width=8, command=on_ok).pack(side='left', padx=12)
    tk.Button(bar, text="취소", width=8, command=dlg.destroy).pack(side='right')
    dlg.columnconfigure(0, weight=1)
    _center_on_parent(dlg, parent)
    _schedule_fade_in(dlg)
    parent.wait_window(dlg)
    return result['ok']
