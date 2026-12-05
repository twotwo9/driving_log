# -*- coding: utf-8 -*-
"""ui_log.py - 처리 현황 창과 로그 수집

[역할] - _LogHub : 프로그램 시작부터 출력된 모든 글을 보관 (현황 창이 열리면 지금까지의 내용을 넘겨줌)
       - _Tee   : 콘솔 출력은 그대로 두고 같은 글을 _LogHub 에도 보냄 (main.py 가 sys.stdout / sys.stderr 에 연결)
       - _LogWindow / _open_log_window : 실행 중 출력되는 로그를 실시간으로 보여 주는 처리 현황 창
[이 파일을 고치는 경우] 현황 창의 모양(단추, 줄 색 규칙, 진행 막대 표시)을 바꿀 때. 색 값 자체는 settings.py.
[불러다 쓰는 파일] main.py
       ([중단] 단추: 누르면 지금 처리 중인 구간이 끝난 뒤 멈추고, 창은 [닫기]를 누를 때까지 그대로 남는다 - stop_run.py)
[이 파일이 부르는 파일] settings.py, winutil.py, widgets.py, stop_run.py
"""
import re
import time
from datetime import datetime
import settings
import stop_run
from widgets import _DarkProgress
from winutil import _SETTINGS_UI, _hide_until_ready, _primary_screen_size, _schedule_fade_in, _style_titlebar, _title_text, _xy_int


class _LogHub:
    """프로그램 시작부터 출력된 모든 내용을 보관한다. 처리 현황 창이 열리면 지금까지의 내용을 넘겨준다."""

    def __init__(self):
        self.buffer = []
        self.sink = None

    def add(self, text):
        self.buffer.append(text)
        if self.sink is not None:
            self.sink.feed(text)

    def attach(self, sink):
        self.sink = sink
        sink.feed(''.join(self.buffer))


class _Tee:
    """콘솔 출력은 그대로 유지하면서 같은 내용을 _LogHub 에도 보낸다. (stdout / stderr 공용)"""

    def __init__(self, stream, hub):
        self.stream, self.hub = stream, hub
        self.encoding = getattr(stream, 'encoding', None) or 'utf-8'

    def write(self, text):
        try:
            if self.stream is not None:
                self.stream.write(text)
        except Exception:
            pass
        self.hub.add(text)
        return len(text)

    def flush(self):
        try:
            if self.stream is not None:
                self.stream.flush()
        except Exception:
            pass

    def isatty(self):
        return False


class _LogWindow:
    """처리 현황 창: 전체 로그(스크롤), 진행률, 로그 저장, 닫기. 별도 스레드 없이 출력이 있을 때마다 화면을 갱신한다.
    설정 창(메인 화면)이 남아 있으면 그 창과 같은 위치·크기로 그 자리에서 열린다."""

    PCT_RE = re.compile(r'\[\s*(\d+(?:\.\d+)?)%\]\s*\((\d+)/(\d+)\)')

    def __init__(self, tk, ttk, messagebox, filedialog, parent=None, anchor_win=None):
        self.tk, self.messagebox, self.filedialog = tk, messagebox, filedialog
        self.running, self._pending, self._last_update, self.lines = True, '', 0.0, []
        root = self.root = tk.Toplevel(parent) if parent is not None else tk.Tk()
        _hide_until_ready(root)                                    # 다 만들 때까지 투명하게
        root.title(f"처리 현황 - {_title_text(root)}")
        root.configure(bg=settings.LOG_BG)                                  # 창 자체도 검은색
        sw, sh = _primary_screen_size(root)
        geo = None
        if anchor_win is not None:                                 # 메인 화면(설정 창)의 크기·위치 문자열 'WxH+X+Y' 를 그대로 복사
            anchor_win.update_idletasks()
            g_ = anchor_win.geometry()
            if re.fullmatch(r'\d+x\d+[+-]-?\d+[+-]-?\d+', g_ or ''):
                geo = g_
        if geo is None:                                            # 메인 화면이 없으면 주 모니터 중앙
            w, h = min(1000, sw - 100), min(660, sh - 120)
            geo = f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 3}"
        if settings.LOG_WINDOW_WIDTH > 0 and settings.LOG_WINDOW_HEIGHT > 0:         # 코드 상단에서 현황 창 크기를 지정했다면
            m_ = re.fullmatch(r'(\d+)x\d+([+-]-?\d+)([+-]-?\d+)', geo)
            if m_:
                lw_, lh_ = int(settings.LOG_WINDOW_WIDTH), int(settings.LOG_WINDOW_HEIGHT)
                fx_, fy_ = _xy_int(m_.group(2)), _xy_int(m_.group(3))
                if settings.CENTER_LOG_WINDOW:                              # 메인 화면의 좌우 중앙에 맞춤 (메인 화면이 어느 모니터에 있어도 동작)
                    fx_ = fx_ + int(m_.group(1)) // 2 - lw_ // 2
                geo = f"{lw_}x{lh_}+{fx_}+{fy_}"                   # 음수 좌표는 '+-100' 형태 (Tk 에서 '-100' 은 오른쪽 기준)
        root.geometry(geo)                                         # 메인 화면과 같은 자리에서 열림
        _style_titlebar(root)                                      # 제목줄: 검은 바탕 + 회색 글씨
        root.minsize(*settings.LOG_WINDOW_MIN_SIZE)                         # 현황 창 최소 크기 (코드 상단 LOG_WINDOW_MIN_SIZE)
        if not settings.LOG_WINDOW_RESIZABLE:
            root.resizable(False, False)                           # 현황 창도 크기 고정
        root.attributes('-topmost', True)
        root.after(800, lambda: root.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True))))   # 처음에만 맨 앞으로, 이후엔 다른 창을 가리지 않음
        root.lift()
        root.focus_force()
        root.protocol("WM_DELETE_WINDOW", self._on_close)

        tk.Label(root, text="처리 현황", font=('맑은 고딕', 15, 'bold'), fg='#4F9DFF', bg=settings.LOG_BG, pady=6).pack(fill='x', padx=10)
        tk.Frame(root, height=3, bg='#4F9DFF').pack(fill='x', padx=10)
        self.status = tk.StringVar(value="처리 중입니다... (창을 닫지 마세요)")
        tk.Label(root, textvariable=self.status, anchor='w', font=('맑은 고딕', 10, 'bold'), fg='#E6E6E6', bg=settings.LOG_BG).pack(fill='x', padx=12, pady=(8, 2))
        self.progress = _DarkProgress(tk, root)
        self.progress.pack(fill='x', padx=12, pady=(0, 6))

        box = tk.Frame(root, bg=settings.LOG_BG)
        box.pack(fill='both', expand=True, padx=12)
        self.text = tk.Text(box, wrap='none', font=('Consolas', 10), state='disabled',
                            bg=settings.LOG_BG, fg=settings.LOG_FG, insertbackground=settings.LOG_FG, selectbackground='#3A3D41', selectforeground='#FFFFFF')
        ys = tk.Scrollbar(box, orient='vertical', command=self.text.yview)
        xs = tk.Scrollbar(box, orient='horizontal', command=self.text.xview)
        self.text.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side='right', fill='y')
        xs.pack(side='bottom', fill='x')
        self.text.pack(side='left', fill='both', expand=True)
        for tag, opts in settings.LOG_TAG_COLORS.items():
            self.text.tag_configure(tag, **opts)

        bar = tk.Frame(root, bg=settings.LOG_BG)
        bar.pack(fill='x', padx=12, pady=8)
        btn = dict(bg='#2B2B2B', fg='#E6E6E6', activebackground='#3C3C3C', activeforeground='#FFFFFF',
                   disabledforeground='#777777', relief='flat', bd=0, padx=10, pady=3)
        self.auto = tk.BooleanVar(value=True)
        tk.Checkbutton(bar, text="자동 스크롤", variable=self.auto, bg=settings.LOG_BG, fg='#E6E6E6', selectcolor='#1A1A1A',
                       activebackground=settings.LOG_BG, activeforeground='#FFFFFF').pack(side='left')
        tk.Button(bar, text="로그 저장", command=self._save, **btn).pack(side='left', padx=8)
        tk.Button(bar, text="전체 복사", command=self._copy, **btn).pack(side='left')
        self.close_btn = tk.Button(bar, text="닫기", width=10, state='disabled', command=self._on_close, **btn)
        self.close_btn.pack(side='right')
        self.stop_btn = tk.Button(bar, text="중단", width=10, command=self._on_stop,            # [닫기] 왼쪽 옆: 현재 구간이 끝나면 멈춤
                                  **dict(btn, bg='#8B2E2E', activebackground='#A33A3A'))
        self.stop_btn.pack(side='right', padx=(0, 8))
        root.update()                                               # (투명 상태로) 한 번 그려 둔 뒤
        _schedule_fade_in(root)                                     # 서서히 나타남

    # ---- 출력 받기 ----
    def feed(self, text):
        self._pending += text
        parts = self._pending.split('\n')
        self._pending = parts.pop()                 # 줄바꿈이 아직 없는 마지막 조각은 보류
        for line in parts:
            self._add_line(line.rstrip('\r'))
        now = time.monotonic()
        if now - self._last_update > 0.05:           # 너무 자주 갱신하지 않도록 제한
            self._last_update = now
            self.root.update()

    @staticmethod
    def _tag_of(line):
        if '차량 작업 진입' in line or line.lstrip().startswith('▶'):
            return 'car'
        if '[날짜미인식]' in line:
            return 'nodate'
        if '[오류]' in line or 'Traceback' in line:
            return 'err'
        if '[경고]' in line:
            return 'warn'
        if '[안내]' in line or line.lstrip().startswith('[작업 시작]'):
            return 'info'
        if '성공적으로 수정' in line or '업데이트 완료' in line:
            return 'ok'
        return None

    def _add_line(self, line):
        self.lines.append(line)
        tag = self._tag_of(line)
        self.text.configure(state='normal')
        if tag:
            self.text.insert('end', line + '\n', tag)
        else:
            self.text.insert('end', line + '\n')
        self.text.configure(state='disabled')
        if self.auto.get():
            self.text.see('end')
        m = self.PCT_RE.search(line)
        if m:
            self.progress['value'] = float(m.group(1))
            if stop_run.requested():                   # 중단을 요청한 뒤에는 그 안내가 지워지지 않게 한다
                self.status.set(f"중단 요청됨 - 현재 구간이 끝나면 멈춥니다  (구간 {m.group(2)}/{m.group(3)}, {m.group(1)}%)")
            else:
                self.status.set(f"처리 중... 구간 {m.group(2)}/{m.group(3)}  ({m.group(1)}%)")

    # ---- 버튼 ----
    def _on_close(self):
        if self.running:
            self.messagebox.showinfo("처리 중", "처리가 끝난 뒤에 닫을 수 있습니다.\n중간에 멈추려면 [중단]을 누르세요.", parent=self.root)
            return
        self.root.destroy()

    def _on_stop(self):
        """[중단]: 한 번 더 확인한 뒤 중단을 요청한다. 지금 처리 중인 구간은 끝까지 마치고 그다음 구간부터 하지 않는다. (창은 닫히지 않고 그대로 남는다)"""
        if not self.running or stop_run.requested():
            return
        if not self.messagebox.askyesno("중단", "지금 처리 중인 구간이 끝나면 곧바로 중단합니다.\n(이미 끝난 구간은 저장되어 있고, 남은 구간은 다음 실행에서 이어서 처리됩니다)\n\n중단할까요?", parent=self.root):
            return
        stop_run.request()
        self.stop_btn.configure(state='disabled', text="중단 요청됨")
        self.status.set("중단 요청됨 - 현재 구간이 끝나면 멈춥니다...")
        self._add_line("[안내] 중단을 요청했습니다. 현재 구간이 끝나면 멈춥니다.")

    def _save(self):
        path = self.filedialog.asksaveasfilename(
            parent=self.root, title="로그 저장", defaultextension=".txt",
            initialfile=f"운행일지_실행로그_{datetime.now():%Y%m%d_%H%M%S}.txt",
            filetypes=[('텍스트 파일', '*.txt'), ('모든 파일', '*.*')])
        if path:
            try:
                with open(path, 'w', encoding='utf-8-sig') as f:
                    f.write('\n'.join(self.lines + ([self._pending] if self._pending else [])) + '\n')
                self.messagebox.showinfo("로그 저장", f"저장했습니다.\n{path}", parent=self.root)
            except OSError as e:
                self.messagebox.showerror("로그 저장", f"저장하지 못했습니다.\n{e}", parent=self.root)

    def _copy(self):
        self.root.clipboard_clear()
        self.root.clipboard_append('\n'.join(self.lines))

    # ---- 종료 ----
    def finish(self, done_cnt, skipped, error=None, refresh=None):
        """처리 종료 표시 후, 사용자가 [닫기]를 누를 때까지 창을 유지한다."""
        if self._pending:
            self._add_line(self._pending)
            self._pending = ''
        self.running = False
        stopped = stop_run.triggered()                     # [중단]으로 실제로 구간을 건너뛰고 멈췄는가
        late_stop = stop_run.requested() and not stopped   # 눌렀지만 이미 마지막 구간이라 모두 처리된 경우
        if error:
            self.status.set("✖ 오류로 중단되었습니다. 아래 로그를 확인하세요.")
        elif stopped:                                      # 진행 막대는 멈춘 자리에 그대로 둔다 (100% 로 채우지 않음)
            self.status.set(f"■ 사용자가 중단했습니다 - 성공 {done_cnt}건 / 스킵 {skipped}건  (끝난 구간은 저장됨, 남은 구간은 다음 실행에서 이어서 처리)")
        else:
            self.progress['value'] = 100
            if refresh is None:
                self.status.set(f"✔ 작업 완료 - 성공 {done_cnt}건 / 스킵 {skipped}건")
            else:                                          # 다시 계산(마지막 구간 갱신 등)을 쓴 경우: 새로 처리한 것과 따로 표시
                r_all, r_ok = refresh
                self.status.set(f"✔ 작업 완료 - 새로 처리 {max(done_cnt - r_ok, 0)}건 / 다시 계산 {r_ok}건 성공 (대상 {r_all}구간) / 스킵 {skipped}건")
            if late_stop:
                self.status.set(self.status.get() + "  (중단을 눌렀지만 이미 마지막 구간이라 모두 처리되었습니다)")
        self.stop_btn.configure(state='disabled')
        self.close_btn.configure(state='normal')
        self.root.attributes('-topmost', True)
        self.root.after(500, lambda: self.root.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True))))
        self.root.wait_window(self.root)             # [닫기]를 누를 때까지 대기 (설정 창이 뒤에 남아 있어도 안전)


def _open_log_window(hub):
    """tkinter 가 있으면 처리 현황 창을 열고 지금까지의 로그를 채운다. 없으면 None(콘솔 출력만)."""
    try:
        import tkinter as tk
        from tkinter import ttk, messagebox, filedialog
        win = _LogWindow(tk, ttk, messagebox, filedialog, _SETTINGS_UI.get('root'), _SETTINGS_UI.get('win'))
    except Exception:
        return None
    stop_run.clear()                          # 이전 실행의 중단 요청이 남아 있지 않게 지우고
    stop_run.install()                        # 구간 하나를 처리하는 함수를 한 번 감싸 [중단]이 구간 경계에서 듣게 한다
    hub.attach(win)
    return win
