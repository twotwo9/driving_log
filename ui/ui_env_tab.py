# -*- coding: utf-8 -*-
"""ui_env_tab.py - 화면 설정 창의 맨 오른쪽 메뉴: 환경설정 저장/불러오기

[역할] - add_env_tab : 화면 설정 창(ui_screen.py)에 [환경설정 저장/불러오기] 메뉴를 하나 더 붙인다.
         현재 저장돼 있는 설정 전체에 이름을 붙여 보관하고(최대 3개, 가장 최근 것이 맨 위), 보관한 것을 골라 불러오거나 지운다.
         [파일 선택해서 불러오기]로는 저장본 폴더 밖의 파일(다른 PC에서 가져온 저장본, 설정 파일 사본)도 직접 골라 불러온다.
       - 이 메뉴의 단추는 화면 설정의 [확인]을 누르지 않아도 바로 실행된다.
       - 불러오면 설정 파일이 바뀌므로 화면 설정 창을 저장 없이 닫는다. (창에 남은 예전 값이 불러온 값을 덮어쓰지 않도록)
         불러오기 전에 지금 설정을 따로 보관하지 않는다.
[이 파일을 고치는 경우] 이 메뉴의 모양과 문구를 바꿀 때. 저장·불러오기·보관 개수 규칙은 env_store.py.
[불러다 쓰는 파일] ui_screen.py
[이 파일이 부르는 파일] env_store.py
"""
import os
import subprocess
import sys

import env_store

TAB_TITLE = "  환경설정 저장/불러오기  "
_INTRO = ("지금 저장돼 있는 환경설정 전체(경로, 실행 설정값, 화면 설정, 통합 출력·일지 입력 화면 설정 등 설정 파일의 모든 내용)에 이름을 붙여 보관하고, "
          "나중에 불러옵니다. 이 메뉴의 단추는 [확인]을 누르지 않아도 바로 실행됩니다.\n"
          "※ 저장본은 최근 {keep}개까지만 보관합니다. 새로 저장해서 넘으면 가장 오래된 것부터 지웁니다(지우기 전에 물어봅니다). 목록은 가장 최근에 저장한 것이 맨 위입니다.\n"
          "※ [현재 환경설정 저장]: 목록에서 저장본을 체크하지 않고 누르면 새 저장본을 만들고, 저장본 하나를 체크하고 누르면 그 저장본을 덮어씁니다. (저장본은 하나만 체크할 수 있고, 덮어쓴 저장본은 목록 맨 위로 올라옵니다)\n"
          "※ 아직 저장하지 않은 값(이 창에 입력만 한 값, '이번 실행에만 적용'한 값)과 고정값·실행 날짜 같은 이력 파일, 처리 로그는 포함되지 않습니다.\n"
          "※ 불러오기는 설정 파일만 바꿉니다. 불러온 뒤에는 프로그램을 종료하고 다시 실행해야 적용됩니다.\n"
          "※ [저장 폴더 열기]로 연 폴더에 다른 PC의 저장본 파일을 넣고 [목록 새로고침]을 누르면 목록에 나옵니다. "
          "[파일 선택해서 불러오기]로는 폴더 밖의 파일도 직접 고를 수 있습니다.")
_WARN = ("· 지금 설정은 따로 보관하지 않고 바로 바뀝니다. (되돌리려면 불러오기 전에 [현재 환경설정 저장]을 먼저 하세요)\n"
         "· 불러온 뒤에는 이 화면 설정 창이 저장 없이 닫힙니다.\n"
         "· 프로그램을 종료하고 다시 실행해야 적용됩니다. (다시 실행하기 전에는 설정을 바꾸거나 저장하지 마세요)")


def add_env_tab(tk, ttk, messagebox, nb, dlg, close_dialog):
    """nb(화면 설정의 메뉴 묶음)에 메뉴 하나를 더 붙인다. close_dialog() = 화면 설정 창을 저장 없이 닫는 함수."""
    fr = tk.Frame(nb)
    nb.add(fr, text=TAB_TITLE)
    fr.columnconfigure(1, weight=1)
    tk.Label(fr, justify='left', fg='gray', anchor='w', wraplength=640, text=_INTRO.format(keep=env_store.max_keep())
             ).grid(row=0, column=0, columnspan=4, padx=8, pady=(4, 6), sticky='w')

    name_var = tk.StringVar(value=env_store.default_name())
    status = tk.StringVar(value='')
    tk.Label(fr, text="저장 이름", anchor='w', relief='groove', bd=1, padx=6, pady=3).grid(row=1, column=0, padx=(8, 0), pady=2, sticky='ew')
    tk.Entry(fr, textvariable=name_var, width=36).grid(row=1, column=1, padx=6, pady=2, sticky='ew')

    canvas = tk.Canvas(fr, width=620, height=100, highlightthickness=1, highlightbackground='#999999')
    sb = tk.Scrollbar(fr, orient='vertical', command=canvas.yview)
    canvas.configure(yscrollcommand=sb.set)
    canvas.grid(row=2, column=0, columnspan=3, padx=(8, 0), pady=6, sticky='nsew')
    sb.grid(row=2, column=3, padx=(0, 8), pady=6, sticky='ns')
    inner = tk.Frame(canvas)
    win_id = canvas.create_window((0, 0), window=inner, anchor='nw')
    inner.columnconfigure(0, weight=1)
    canvas.bind('<Configure>', lambda e: canvas.itemconfigure(win_id, width=e.width))     # 한 줄이 칸 너비만큼 넓어져서 글자 옆 빈 곳을 눌러도 체크된다
    inner.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
    canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-e.delta / 120), 'units'))
    count_var = tk.StringVar(value='')
    tk.Label(fr, textvariable=count_var, fg='#555555', anchor='w').grid(row=3, column=0, columnspan=4, padx=10, sticky='w')
    tk.Label(fr, textvariable=status, fg='#1F2F5C', anchor='w', justify='left', wraplength=640
             ).grid(row=4, column=0, columnspan=4, padx=10, pady=(2, 0), sticky='w')
    checks = []                                              # [(저장본 정보, BooleanVar, Checkbutton)]  위에서부터 최근 저장 순

    def render():
        for _i, _v, cb_ in checks:
            cb_.destroy()
        del checks[:]
        try:
            items = env_store.list_snapshots()
        except OSError as e:
            items = []
            status.set(f"저장본 목록을 읽지 못했습니다: {e}")
        for r, it in enumerate(items):
            var = tk.BooleanVar(value=False)

            def on_change(*_, v=var):                        # 하나를 체크하면 나머지 체크는 풀린다 (덮어쓸 저장본은 1개)
                if v.get():
                    for _i2, v2, _c2 in checks:
                        if v2 is not v and v2.get():
                            v2.set(False)
                refresh_save_btn()
            var.trace_add('write', on_change)
            cb = tk.Checkbutton(inner, variable=var, anchor='w', justify='left',
                                text=f"{it['name']}    (저장 {it['saved']} · 항목 {it['count']}개)")
            cb.bind('<MouseWheel>', lambda ev: canvas.yview_scroll(int(-ev.delta / 120), 'units'))
            cb.grid(row=r, column=0, sticky='ew', padx=6, pady=1)
            checks.append((it, var, cb))
        count_var.set(f"저장본 {len(checks)}개 / 최대 {env_store.max_keep()}개  (저장 위치: {env_store.store_dir()})")
        canvas.yview_moveto(0)                               # 목록 맨 위(가장 최근 저장·덮어쓴 저장본)가 보이게
        refresh_save_btn()

    def picked():
        return [it for it, var, _cb in checks if var.get()]

    def refresh_save_btn(*_):
        """저장본을 하나 체크하면 단추 글자를 '덮어쓰기'로, 체크하지 않으면 '저장'(새로 만들기)으로 바꿔 무엇을 하는지 알려 준다."""
        try:
            n = len(picked())
            save_btn.config(text="선택한 저장본에 덮어쓰기" if n == 1 else "현재 환경설정 저장")
        except Exception:
            pass

    def on_save():
        sel = picked()
        if len(sel) > 1:
            messagebox.showwarning("환경설정 저장", "덮어쓸 저장본은 1개만 체크하세요. (새로 저장하려면 체크를 모두 해제하세요)", parent=dlg)
            return
        if len(sel) == 1:                                    # 저장본 하나를 체크하고 눌렀다 -> 그 저장본에 덮어쓴다
            target = sel[0]['name']
            if not messagebox.askyesno("환경설정 덮어쓰기", f"'{target}' 저장본을 현재 환경설정으로 덮어쓸까요?\n(저장 {sel[0]['saved']} · 항목 {sel[0]['count']}개)\n\n※ 덮어쓴 내용은 되돌릴 수 없습니다.", parent=dlg):
                return
            try:
                msg = env_store.save_snapshot(target, overwrite=True)
            except env_store.EnvStoreError as e:
                messagebox.showerror("환경설정 저장", str(e), parent=dlg)
                return
            status.set(f"[덮어쓰기] {msg}  (목록 맨 위로 올렸습니다)")
            render()
            return
        try:
            name = env_store.clean_name(name_var.get())
            drop = env_store.would_delete(name)
        except env_store.EnvStoreError as e:
            messagebox.showwarning("환경설정 저장", str(e), parent=dlg)
            return
        overwrite = False
        if any(it['name'] == name for it, _v, _c in checks):
            if not messagebox.askyesno("환경설정 저장", f"'{name}' 저장본이 이미 있습니다. 덮어쓸까요?\n\n※ 덮어쓴 내용은 되돌릴 수 없습니다.", parent=dlg):
                return
            overwrite = True
        elif drop and not messagebox.askyesno(
                "환경설정 저장",
                f"저장본은 최대 {env_store.max_keep()}개까지만 보관합니다.\n저장하면 가장 오래된 저장본 {len(drop)}개가 지워집니다.\n\n"
                + "\n".join(drop) + "\n\n계속할까요?\n※ 지운 저장본은 되돌릴 수 없습니다.", parent=dlg):
            return
        try:
            status.set(("[덮어쓰기] " if overwrite else "[새로 저장] ") + env_store.save_snapshot(name, overwrite=overwrite))
        except env_store.EnvStoreError as e:
            messagebox.showerror("환경설정 저장", str(e), parent=dlg)
            return
        name_var.set(env_store.default_name())
        render()

    def finish_load(msg):
        """불러온 뒤 공통: 안내하고 화면 설정 창을 저장 없이 닫는다."""
        print(f"[안내] {msg}")
        messagebox.showinfo(
            "환경설정 불러오기",
            msg + "\n\n프로그램을 종료하고 다시 실행하면 적용됩니다.\n(다시 실행하기 전에는 설정을 바꾸거나 저장하지 마세요)", parent=dlg)
        close_dialog()

    def on_load():
        sel = picked()
        if len(sel) != 1:
            messagebox.showwarning("환경설정 불러오기", "불러올 저장본을 정확히 1개만 체크하세요.", parent=dlg)
            return
        name = sel[0]['name']
        if not messagebox.askyesno("환경설정 불러오기", f"'{name}' 환경설정을 불러올까요?\n\n{_WARN}", parent=dlg):
            return
        try:
            msg = env_store.load_snapshot(name)
        except env_store.EnvStoreError as e:
            messagebox.showerror("환경설정 불러오기", str(e), parent=dlg)
            return
        finish_load(msg)

    def on_load_file():
        """파일 선택 창에서 저장본(또는 설정 파일 사본)을 직접 골라 불러온다. 저장본 폴더 밖의 파일도 된다."""
        from tkinter import filedialog
        start = env_store.store_dir()
        if not os.path.isdir(start):
            start = os.path.dirname(start)
        path = filedialog.askopenfilename(title="불러올 환경설정 파일 선택", initialdir=start, parent=dlg,
                                          filetypes=[("환경설정 파일 (*.json)", "*.json"), ("모든 파일", "*.*")])
        if not path:
            return
        path = os.path.normpath(path)
        if not messagebox.askyesno("환경설정 불러오기", f"선택한 파일의 환경설정을 불러올까요?\n\n{path}\n\n{_WARN}", parent=dlg):
            return
        try:
            msg = env_store.load_file(path)
        except env_store.EnvStoreError as e:
            messagebox.showerror("환경설정 불러오기", str(e), parent=dlg)
            return
        finish_load(msg)

    def on_delete():
        sel = picked()
        if not sel:
            messagebox.showwarning("환경설정 삭제", "지울 저장본을 체크하세요.", parent=dlg)
            return
        if not messagebox.askyesno("환경설정 삭제", f"선택한 {len(sel)}개를 지울까요?\n\n" + "\n".join(it['name'] for it in sel[:15])
                                   + (f"\n... 외 {len(sel) - 15}개" if len(sel) > 15 else "") + "\n\n※ 지운 저장본은 되돌릴 수 없습니다.", parent=dlg):
            return
        try:
            n = env_store.delete_snapshots([it['name'] for it in sel])
        except env_store.EnvStoreError as e:
            messagebox.showerror("환경설정 삭제", str(e), parent=dlg)
            return
        status.set(f"저장본 {n}개를 지웠습니다.")
        render()

    def on_open_folder():
        d = env_store.store_dir()
        if not os.path.isdir(d):
            messagebox.showinfo("안내", "아직 저장본 폴더가 없습니다. 먼저 저장하세요.", parent=dlg)
            return
        try:
            if sys.platform.startswith('win'):
                os.startfile(d)
            elif sys.platform == 'darwin':
                subprocess.Popen(['open', d])
            else:
                subprocess.Popen(['xdg-open', d])
        except OSError as e:
            messagebox.showerror("열기 실패", str(e), parent=dlg)

    save_btn = tk.Button(fr, text="현재 환경설정 저장", command=on_save)
    save_btn.grid(row=1, column=2, columnspan=2, padx=(0, 8), pady=2, sticky='ew')
    refresh_save_btn()
    bar = tk.Frame(fr)
    bar.grid(row=5, column=0, columnspan=4, padx=8, pady=(6, 4), sticky='ew')
    tk.Button(bar, text="선택한 저장본 불러오기", command=on_load).pack(side='left', padx=2)
    tk.Button(bar, text="파일 선택해서 불러오기", command=on_load_file).pack(side='left', padx=2)
    tk.Button(bar, text="선택한 저장본 지우기", command=on_delete).pack(side='left', padx=2)
    tk.Button(bar, text="목록 새로고침", command=render).pack(side='left', padx=(14, 2))
    tk.Button(bar, text="저장 폴더 열기", command=on_open_folder).pack(side='left', padx=2)
    render()
    return fr
