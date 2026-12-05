# -*- coding: utf-8 -*-
"""ui_paths.py - 경로 입력 창

[역할] - ask_paths : 운행거리 파일, 목적지 거리표, 처리 로그, 일지 폴더의 경로를 입력/찾아보기로 정하고 저장.
         [저장] 단추: 입력한 경로를 검사해 바로 저장한다 (창은 그대로 열려 있음, '다음에도 계속 사용' 체크와 상관없이 저장).
         [저장]을 누른 뒤 [취소]/닫기로 나가도 저장한 경로는 그대로 적용해서 돌려준다 (저장된 파일과 실행 중인 값이 어긋나지 않게).
         줄마다 [찾아보기] 오른쪽에 [폴더 열기](그 경로가 있는 폴더를 탐색기로)·[파일 열기](그 파일을 연결된 프로그램으로) 단추가 있다.
[이 파일을 고치는 경우] 경로 입력 창의 항목(PATH_SPECS), 문구, 확인 방식을 바꿀 때.
[불러다 쓰는 파일] ui_main.py
[이 파일이 부르는 파일] settings.py, storage.py, winutil.py
"""
import os
import subprocess
import sys
import settings
from storage import _clean_path, _get_path, _save_paths
from winutil import _center_on_parent


# ---- 경로 입력 창 -------------------------------------------------------
_XLSX_TYPES = [('엑셀 파일', '*.xlsx *.xlsm *.xls'), ('모든 파일', '*.*')]


PATH_SPECS = [
    ('mileage_file',   '운행거리 파일 (.xlsx)',   'open', _XLSX_TYPES),
    ('distance_table', '목적지 거리표 (.xlsx)',   'open', _XLSX_TYPES),
    ('log_file',       '처리 로그 (.json)',       'save', [('JSON 파일', '*.json'), ('모든 파일', '*.*')]),
    ('TARGET_BASE_DIR', '일지 최상위 폴더',       'dir',  None),
]


_PATH_DEFAULTS = settings._CODE_PATHS   # 코드 상단에 적힌 원래 경로


_PATH_SAVE_MSG = []            # 마지막 저장 결과 문구 (설정 창 안내용)


def _path_status(mode, p):
    if not p:
        return '✖ 비어 있음', '#C00000'
    if mode == 'open':
        return ('✔ 파일 확인됨', '#1B7F1B') if os.path.isfile(p) else ('✖ 파일 없음', '#C00000')
    if mode == 'dir':
        return ('✔ 폴더 확인됨', '#1B7F1B') if os.path.isdir(p) else ('✖ 폴더 없음', '#C00000')
    if os.path.isfile(p):
        return '✔ 파일 확인됨', '#1B7F1B'
    return '△ 새로 만듦', '#B26A00'


def _open_path(p):
    """폴더는 탐색기로, 파일은 연결된 프로그램으로 연다. (Windows 는 os.startfile, 그 밖은 xdg-open)"""
    if hasattr(os, 'startfile'):
        os.startfile(p)
    else:
        subprocess.Popen(['xdg-open', p])


def ask_paths(parent):
    """경로 입력 창. 확인 시 {키: 경로} 반환(저장 체크 시 영구 저장도 함), 종료/닫기는 None."""
    import tkinter as tk
    from tkinter import filedialog, messagebox

    dlg = tk.Toplevel(parent)
    dlg.title("경로 입력")
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.grab_set()
    result = {'paths': None, 'saved': None}                             # saved = [저장]으로 저장한 경로 (창을 취소로 닫아도 적용하려고 기억)
    NC = 6                                                              # 열: 항목 / 경로 / 찾아보기 / 폴더 열기 / 파일 열기 / 상태
    tk.Label(dlg, justify='left', text="파일/폴더 경로를 직접 입력하거나 [찾아보기]로 선택하세요. (따옴표가 붙어 있어도 괜찮습니다)"
             ).grid(row=0, column=0, columnspan=NC, padx=10, pady=(10, 6), sticky='w')
    for c, h in enumerate(("항목", "경로", "", "", "", "상태")):
        tk.Label(dlg, text=h, font=('맑은 고딕', 10, 'bold'), bg='#DCE6F5', fg='#1F2F5C', relief='ridge', bd=2, pady=3
                 ).grid(row=1, column=c, sticky='ew', padx=(10 if c == 0 else 0, 10 if c == NC - 1 else 0))

    vars_, stats = {}, {}

    def refresh(key, mode):
        txt, color = _path_status(mode, _clean_path(vars_[key].get()))
        stats[key].config(text=txt, fg=color)

    def browse(key, mode, types, title):
        cur = _clean_path(vars_[key].get())
        base = cur if mode == 'dir' else os.path.dirname(cur)
        init = base if base and os.path.isdir(base) else None
        if mode == 'open':
            r = filedialog.askopenfilename(parent=dlg, title=title, initialdir=init, filetypes=types)
        elif mode == 'save':
            r = filedialog.asksaveasfilename(parent=dlg, title=title, initialdir=init, filetypes=types,
                                             defaultextension='.json', confirmoverwrite=False)
        else:
            r = filedialog.askdirectory(parent=dlg, title=title, initialdir=init, mustexist=True)
        if r:
            vars_[key].set(os.path.normpath(r))
        dlg.lift()
        dlg.focus_force()

    def external(open_fn):
        """탐색기·엑셀 같은 다른 프로그램 창이 이 창 뒤에 가려지지 않도록, 열기 직전에 '항상 위'를 잠깐 풀고 이 창으로 돌아오면 다시 건다."""
        try:
            dlg.attributes('-topmost', False)
        except tk.TclError:
            pass
        try:
            open_fn()
        except OSError as e:
            messagebox.showerror("열기", f"열지 못했습니다.\n{e}", parent=dlg)

        def arm():
            def back(ev):
                if ev.widget is not dlg:
                    return
                try:
                    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
                except tk.TclError:
                    pass
                dlg.unbind('<FocusIn>', fid[0])
            fid[0] = dlg.bind('<FocusIn>', back, add='+')
        fid = [None]
        dlg.after(800, arm)

    def open_folder(key, mode, label):
        """[폴더 열기]: 그 경로가 있는 폴더를 탐색기로 연다 (파일이 있으면 그 파일이 선택된 채로). 폴더 줄은 그 폴더 자체를 연다."""
        p = _clean_path(vars_[key].get())
        if not p:
            messagebox.showwarning("폴더 열기", f"{label}: 경로가 비어 있습니다.", parent=dlg)
            return
        target = p if mode == 'dir' else os.path.dirname(p)
        if not target or not os.path.isdir(target):
            messagebox.showwarning("폴더 열기", f"{label}: 폴더를 찾을 수 없습니다.\n   {target or p}", parent=dlg)
            return
        if mode != 'dir' and os.path.isfile(p) and sys.platform == 'win32':
            external(lambda: subprocess.Popen(f'explorer /select,"{os.path.normpath(p)}"'))     # 탐색기는 성공해도 종료 코드가 1이라 결과는 확인하지 않는다
        else:
            external(lambda: _open_path(target))

    def open_file(key, mode, label):
        """[파일 열기]: 그 파일을 연결된 프로그램(엑셀·메모장 등)으로 연다. 파일이 아직 없으면 알려 준다."""
        p = _clean_path(vars_[key].get())
        if not p:
            messagebox.showwarning("파일 열기", f"{label}: 경로가 비어 있습니다.", parent=dlg)
            return
        if not os.path.isfile(p):
            extra = "\n(처리 로그는 처리를 한 번 실행하면 만들어집니다.)" if mode == 'save' else ''
            messagebox.showwarning("파일 열기", f"{label}: 파일을 찾을 수 없습니다.\n   {p}{extra}", parent=dlg)
            return
        external(lambda: _open_path(p))

    for r, (key, label, mode, types) in enumerate(PATH_SPECS, start=2):
        vars_[key] = tk.StringVar(value=_get_path(key))
        tk.Label(dlg, text=label, anchor='w', relief='groove', bd=1, padx=6, pady=3
                 ).grid(row=r, column=0, padx=(10, 0), pady=2, sticky='ew')
        tk.Entry(dlg, textvariable=vars_[key], width=80).grid(row=r, column=1, padx=4, pady=2, sticky='ew')
        tk.Button(dlg, text="찾아보기",
                  command=lambda k=key, m=mode, t=types, l=label: browse(k, m, t, l)).grid(row=r, column=2, padx=4)
        tk.Button(dlg, text="폴더 열기",
                  command=lambda k=key, m=mode, l=label: open_folder(k, m, l)).grid(row=r, column=3, padx=(0, 4))            # [찾아보기]와 상태 사이
        btn_file = tk.Button(dlg, text="파일 열기",
                             command=lambda k=key, m=mode, l=label: open_file(k, m, l))
        btn_file.grid(row=r, column=4, padx=(0, 4))
        if mode == 'dir':                                                                       # 폴더 줄에는 열 파일이 없으므로 쓸 수 없게 둔다
            btn_file.config(state='disabled')
        stats[key] = tk.Label(dlg, width=14, anchor='w')
        stats[key].grid(row=r, column=5, padx=(0, 10))
        vars_[key].trace_add('write', lambda *_a, k=key, m=mode: refresh(k, m))
        refresh(key, mode)

    save_var = tk.BooleanVar(value=True)
    tk.Checkbutton(dlg, variable=save_var, anchor='w', justify='left',
                   text="이 경로를 다음 실행에도 계속 사용 (체크 해제 시 한번만 적용)"
                   ).grid(row=len(PATH_SPECS) + 2, column=0, columnspan=NC, padx=10, pady=(8, 0), sticky='w')
    tk.Label(dlg, fg='gray', anchor='w', text=f"저장 위치: {settings.PATH_CONFIG_FILE}"
             ).grid(row=len(PATH_SPECS) + 3, column=0, columnspan=NC, padx=12, sticky='w')

    def reset():
        for k, _l, _m, _t in PATH_SPECS:
            vars_[k].set(settings._CODE_PATHS[k])

    status_var = tk.StringVar(value='')

    def collect():
        """입력한 경로를 검사한다. (새 경로 {키: 경로}, 오류 문구 목록)"""
        new, errors = {}, []
        for key, label, mode, _t in PATH_SPECS:
            p = _clean_path(vars_[key].get())
            if not p:
                errors.append(f"{label}: 경로가 비어 있습니다.")
            elif mode == 'open' and not os.path.isfile(p):
                errors.append(f"{label}: 파일을 찾을 수 없습니다.\n   {p}")
            elif mode == 'dir' and not os.path.isdir(p):
                errors.append(f"{label}: 폴더를 찾을 수 없습니다.\n   {p}")
            elif mode == 'save' and not p.lower().endswith('.json'):
                errors.append(f"{label}: .json 파일 경로여야 합니다.")
            new[key] = p
        return new, errors

    def on_save():
        """[저장]: 검사 후 바로 저장한다. 창은 닫지 않는다. 오류가 있으면 저장하지 않는다."""
        new, errors = collect()
        if errors:
            messagebox.showerror("경로 확인", "\n".join(errors), parent=dlg)
            return
        msg = _save_paths(new)
        _PATH_SAVE_MSG[:] = [msg]
        if not msg.startswith('[경고]'):
            result['saved'] = new
        status_var.set(msg.replace('\n', ' '))

    def on_ok():
        new, errors = collect()
        if errors:
            messagebox.showerror("경로 확인", "\n".join(errors), parent=dlg)
            return
        if save_var.get():
            msg = _save_paths(new)
        elif result['saved'] is None:
            msg = "이번 실행에만 적용됩니다."
        elif result['saved'] == new:
            msg = "[저장]한 경로 그대로 적용합니다. (다음 실행에도 쓰입니다)"
        else:
            msg = "[저장]한 경로는 다음 실행에도 쓰이고, 지금 입력한 경로는 이번 실행에만 적용됩니다."
        _PATH_SAVE_MSG[:] = [msg]
        result['paths'] = new
        dlg.destroy()

    bar = tk.Frame(dlg)
    bar.grid(row=len(PATH_SPECS) + 4, column=0, columnspan=NC, padx=10, pady=10, sticky='ew')
    tk.Button(bar, text="기본 경로 복원", command=reset).pack(side='left')
    tk.Button(bar, text="저장", width=8, command=on_save).pack(side='left', padx=(12, 0))
    tk.Button(bar, text="확인", width=8, command=on_ok).pack(side='left', padx=12)
    tk.Button(bar, text="취소", width=8, command=dlg.destroy).pack(side='right')
    tk.Label(dlg, textvariable=status_var, fg='#1F2F5C', anchor='w', justify='left', wraplength=900
             ).grid(row=len(PATH_SPECS) + 5, column=0, columnspan=NC, padx=12, pady=(0, 8), sticky='w')
    dlg.columnconfigure(1, weight=1)
    _center_on_parent(dlg, parent)                                  # 메인 화면의 정중앙에 (다른 창과 같은 방식)
    parent.wait_window(dlg)
    return result['paths'] or result['saved']                      # 확인 = 입력한 경로 / [저장] 후 취소·닫기 = 저장한 경로 / 그 밖의 취소 = None
