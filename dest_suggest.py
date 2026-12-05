# -*- coding: utf-8 -*-
"""dest_suggest.py - [일지 작성] 목적지 칸의 자동 완성 예시.

[하는 일] 목적지 칸에 글자를 치면, 그 글자로 시작하는 목적지를 '목적지 거리표(엑셀)'에서 찾아 칸 아래에 목록으로 미리 보여 준다. (엑셀의 자동 완성처럼)
    - 거리표의 '키워드_그룹1'·'키워드_그룹2' 에 적힌 말(별칭 포함)이 후보다.  예) '경희' -> 경희대, 경희대학교, 경희고등학교 ...
    - '~' ',' '/' 줄바꿈으로 나눈 현재 조각만 비교한다.  예) '경희대 ~ 동대' -> 후보는 '동대'로 시작하는 말(동대문구청 ...)
    - 띄어쓰기는 무시하고 비교한다.  예) '청량리한' -> '청량리 한신아파트'
[키]  ↓ ↑ : 후보 고르기    Tab / Enter : 고른 후보로 채우기    Esc : 닫기    마우스로 후보를 눌러도 채워진다.
      (입력한 글이 후보와 똑같으면 Enter 는 원래대로 줄바꿈)
[왜 칸 안에 흐린 글씨로 미리 넣지 않나] 칸 안의 글은 저장할 때 그대로 일지에 들어가므로, 미리 보기 글이 잘못 저장되는 일이 없도록 칸 밖의 목록으로 보여 준다.
[이 파일을 고치는 경우] 후보를 찾는 규칙(구분 글자 DELIMS·최대 개수 MAX_ITEMS), 목록 모양, 키 동작을 바꿀 때. 화면에 붙이는 부분은 ui_journal.py 의 suggester.
[불러다 쓰는 파일] ui_journal.py   [이 파일이 부르는 파일] engine.py (거리표 읽기)
"""
import os

DELIMS = ('~', ',', '/', '→', '·', ';', '(', ')')       # 목적지를 나누는 글자 (줄바꿈은 줄 단위라 따로 나뉜다)
MAX_ITEMS = 8                                            # 목록에 한 번에 보여 줄 후보 수
DELAY_MS = 250                                           # 마지막 글자를 친 뒤 목록을 띄우기까지의 시간
_NAV_KEYS = ('Up', 'Down', 'Return', 'Tab', 'Escape', 'Shift_L', 'Shift_R', 'Control_L', 'Control_R', 'Alt_L', 'Alt_R', 'Caps_Lock', 'Hangul', 'Hangul_Hanja', 'Num_Lock')     # 한글 입력기로 친 글자는 keysym 이 '??' 로 오므로 여기에 넣지 않는다
_CACHE = {'path': None, 'mtime': None, 'words': []}


_CHO = 'ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ'
_JUNG = ['ㅏ', 'ㅐ', 'ㅑ', 'ㅒ', 'ㅓ', 'ㅔ', 'ㅕ', 'ㅖ', 'ㅗ', 'ㅗㅏ', 'ㅗㅐ', 'ㅗㅣ', 'ㅛ', 'ㅜ', 'ㅜㅓ', 'ㅜㅔ', 'ㅜㅣ', 'ㅠ', 'ㅡ', 'ㅡㅣ', 'ㅣ']
_JONG = ['', 'ㄱ', 'ㄲ', 'ㄱㅅ', 'ㄴ', 'ㄴㅈ', 'ㄴㅎ', 'ㄷ', 'ㄹ', 'ㄹㄱ', 'ㄹㅁ', 'ㄹㅂ', 'ㄹㅅ', 'ㄹㅌ', 'ㄹㅍ', 'ㄹㅎ', 'ㅁ', 'ㅂ', 'ㅂㅅ', 'ㅅ', 'ㅆ', 'ㅇ', 'ㅈ', 'ㅊ', 'ㅋ', 'ㅌ', 'ㅍ', 'ㅎ']
_COMPOUND = {'ㅘ': 'ㅗㅏ', 'ㅙ': 'ㅗㅐ', 'ㅚ': 'ㅗㅣ', 'ㅝ': 'ㅜㅓ', 'ㅞ': 'ㅜㅔ', 'ㅟ': 'ㅜㅣ', 'ㅢ': 'ㅡㅣ',
             'ㄳ': 'ㄱㅅ', 'ㄵ': 'ㄴㅈ', 'ㄶ': 'ㄴㅎ', 'ㄺ': 'ㄹㄱ', 'ㄻ': 'ㄹㅁ', 'ㄼ': 'ㄹㅂ', 'ㄽ': 'ㄹㅅ', 'ㄾ': 'ㄹㅌ', 'ㄿ': 'ㄹㅍ', 'ㅀ': 'ㄹㅎ', 'ㅄ': 'ㅂㅅ'}


def _jamo(text):
    """한글을 자모 낱글자로 풀어 쓴다. '동' -> 'ㄷㅗㅇ'.  아직 조합 중인 낱자모('ㄷ')도 같은 규칙으로 풀어 '이문ㄷ' 이 '이문동' 의 앞부분으로 비교된다."""
    out = []
    for ch in text:
        code = ord(ch) - 0xAC00
        if 0 <= code < 11172:
            out.append(_CHO[code // 588] + _JUNG[(code % 588) // 28] + _JONG[code % 28])
        else:
            out.append(_COMPOUND.get(ch, ch))
    return ''.join(out)


def norm(s):
    """비교용: 띄어쓰기를 없애고 영문은 소문자로, 한글은 자모로 풀어서 (조합 중인 글자도 비교되게)."""
    return _jamo(''.join(str(s).split()).lower())


def segment_start(before):
    """줄에서 커서 앞까지의 글 -> 지금 치고 있는 조각이 시작하는 열 (구분 글자 다음, 앞쪽 띄어쓰기는 건너뜀)."""
    col = max([before.rfind(d) for d in DELIMS] + [-1]) + 1
    while col < len(before) and before[col] == ' ':
        col += 1
    return col


def load_words(path):
    """목적지 거리표에서 후보 말을 읽어 표에 적힌 순서대로 돌려준다 (중복 제거). 파일이 없거나 읽지 못하면 [].
    같은 파일은 수정 시각이 같으면 다시 읽지 않는다."""
    try:
        mt = os.path.getmtime(path)
    except (OSError, TypeError):
        return []
    if _CACHE['path'] == path and _CACHE['mtime'] == mt:
        return _CACHE['words']
    words, seen = [], set()
    try:
        import engine
        table = engine.load_standard_distances_from_excel(path)
        for key in table:
            groups = key if (key and isinstance(key[0], tuple)) else (key,)       # (그룹1, 그룹2) 또는 그룹1
            for g in groups:
                for kw in g:
                    kw = str(kw).strip()
                    if kw and kw not in seen:
                        seen.add(kw)
                        words.append(kw)
    except Exception:
        return []
    _CACHE.update(path=path, mtime=mt, words=words)
    return words


def candidates(words, typed):
    """typed(치고 있는 조각)로 시작하는 후보들. 똑같은 말이 있으면 맨 앞으로. 후보가 그 말 하나뿐이면 [] (이미 다 쓴 것)."""
    q = norm(typed)
    if not q:
        return []
    hits = [w for w in words if norm(w).startswith(q)]
    if not hits and typed.strip() and 0x3131 <= ord(typed.strip()[-1]) <= 0x3163:     # 조합 중인 낱자모('이문ㄷ')라 맞는 말이 없으면, 그 낱자모를 뺀 앞부분('이문')으로 후보를 계속 보여 준다
        q = norm(typed.rstrip()[:-1])
        if not q:
            return []
        hits = [w for w in words if norm(w).startswith(q)]
    if len(hits) == 1 and norm(hits[0]) == q:
        return []
    exact = [w for w in hits if norm(w) == q]
    return exact + [w for w in hits if norm(w) != q]


class DestSuggest:
    """목적지 칸(Text)마다 attach() 하면 자동 완성 목록이 뜬다. 목록 창은 하나를 돌려 쓴다."""

    def __init__(self, root, get_path):
        self.root, self.get_path = root, get_path
        self.popup = self.listbox = self.more = None
        self.owner = None
        self.items = []
        self._jobs = {}
        self._bound = False
        self._synthetic = False                                                   # 프로그램이 일부러 보낸 키 이벤트인가
        self._grace = 0                                                           # 포커스가 잠깐 비는 순간을 넘긴 횟수

    # ---------- 후보 ----------
    def words(self):
        try:
            return load_words(self.get_path())
        except Exception:
            return []

    def _typed(self, widget):
        ln, cc = (int(x) for x in widget.index('insert').split('.'))
        before = widget.get(f'{ln}.0', f'{ln}.{cc}')
        col = segment_start(before)
        return ln, col, cc, before[col:]

    # ---------- 붙이기 ----------
    def attach(self, widget):
        widget.bindtags(('DestSuggest',) + tuple(widget.bindtags()))          # 목록이 떠 있을 때의 ↓ ↑ Tab Enter Esc 는 칸의 원래 동작보다 먼저 처리
        if not self._bound:
            self._bound = True
            for seq, fn in (('<Down>', self._down), ('<Up>', self._up), ('<Tab>', self._accept_key), ('<Return>', self._accept_key), ('<Escape>', self._esc)):
                widget.bind_class('DestSuggest', seq, fn)
        widget.bind('<KeyRelease>', lambda ev, w=widget: self._on_key(ev, w), add='+')
        widget.bind('<Button-1>', lambda ev: self.hide(), add='+')
        widget.bind('<FocusOut>', lambda ev, w=widget: w.after(220, self._lost_focus), add='+')

    def _on_key(self, ev, widget):
        if self._synthetic or getattr(ev, 'keysym', '') in _NAV_KEYS:           # 이동·확정 키, 프로그램이 만든 가짜 키는 목록을 새로 띄우지 않는다
            return
        try:
            old = self._jobs.pop(widget, None)
            if old is not None:
                widget.after_cancel(old)
            self._jobs[widget] = widget.after(DELAY_MS, lambda w=widget: self.refresh(w))
        except Exception:
            pass

    def _lost_focus(self):
        """입력칸이나 후보 목록 밖으로 포커스가 나갔을 때만 닫는다. 포커스가 잠깐 비는 순간(키를 빠르게 누를 때 등)은 몇 번 더 확인하고 넘긴다."""
        if self.owner is None:
            return
        try:
            f = self.root.focus_get()
        except Exception:
            f = None
        if f is self.owner or (f is not None and f is self.listbox):
            self._grace = 0
            return
        if f is None and self._grace < 4:
            self._grace += 1
            self.root.after(150, self._lost_focus)
            return
        self._grace = 0
        self.hide()

    # ---------- 목록 ----------
    def refresh(self, widget):
        self._jobs.pop(widget, None)
        try:
            f = self.root.focus_get()
            if f is not widget and f is not None and f is not self.listbox:
                self.hide()
                return
            ln, col, cc, typed = self._typed(widget)
            hits = candidates(self.words(), typed)
            if not hits:
                self.hide()
                return
            box = widget.bbox('insert')
            if not box:
                self.hide()
                return
            self.show(widget, hits, box)
        except Exception:
            self.hide()

    def _build(self):
        import tkinter as tk
        self.popup = tk.Toplevel(self.root)
        self.popup.overrideredirect(True)
        self.popup.attributes('-topmost', True)
        self.listbox = tk.Listbox(self.popup, activestyle='none', exportselection=False, takefocus=1, relief='solid', bd=1,
                                  bg='#FFFFF0', selectbackground='#3A7BD5', selectforeground='#FFFFFF')
        self.listbox.pack(fill='both', expand=True)
        self.more = tk.Label(self.popup, anchor='w', fg='#666666', bg='#FFFFF0', font=('', 8))
        self.listbox.bind('<ButtonRelease-1>', self._click)
        self.listbox.bind('<Down>', self._down)                              # 목록에 포커스가 가 있어도 같은 키로 고르고 확정
        self.listbox.bind('<Up>', self._up)
        self.listbox.bind('<Return>', self._accept_key)
        self.listbox.bind('<Tab>', self._accept_key)
        self.listbox.bind('<Escape>', self._esc)
        self.listbox.bind('<FocusOut>', lambda ev: self.root.after(220, self._lost_focus))

    def show(self, widget, hits, box):
        if self.popup is None:
            self._build()
        prev = self.items[self._sel()] if (self.visible() and self.items) else None            # 목록이 다시 그려져도 고르던 후보를 유지
        self.owner, self.items = widget, hits[:MAX_ITEMS]
        self.listbox.delete(0, 'end')
        for w in self.items:
            self.listbox.insert('end', w)
        self.listbox.configure(height=len(self.items), width=max(12, max(len(w) for w in self.items) * 2 + 2), font=widget.cget('font'))
        if len(hits) > MAX_ITEMS:
            self.more.configure(text=f" … 외 {len(hits) - MAX_ITEMS}개 (더 입력하면 줄어듭니다)")
            self.more.pack(fill='x')
        else:
            self.more.pack_forget()
        keep = self.items.index(prev) if prev in self.items else 0
        self.listbox.selection_clear(0, 'end')
        self.listbox.selection_set(keep)
        self.listbox.see(keep)
        self.popup.update_idletasks()
        x = widget.winfo_rootx() + box[0]
        y = widget.winfo_rooty() + box[1] + box[3] + 2
        h = self.popup.winfo_reqheight()
        if y + h > self.popup.winfo_screenheight() - 40:                          # 화면 아래로 넘치면 글줄 위에 띄운다
            y = widget.winfo_rooty() + box[1] - h - 2
        self.popup.geometry(f"+{x}+{max(0, y)}")
        self.popup.deiconify()
        self.popup.lift()
        try:
            if self.root.focus_get() is not widget:
                widget.focus_force()                                              # 목록 창이 뜰 때 입력칸의 포커스를 뺏지 않게 한다
        except Exception:
            pass

    def hide(self):
        self.owner = None
        self.items = []
        try:
            if self.popup is not None:
                self.popup.withdraw()
        except Exception:
            pass

    def visible(self):
        return self.owner is not None and bool(self.items)

    def _sel(self):
        s = self.listbox.curselection()
        return s[0] if s else 0

    # ---------- 키 ----------
    def _move(self, ev, d):
        if not self.visible() or ev.widget not in (self.owner, self.listbox):
            return None
        i = (self._sel() + d) % len(self.items)
        self.listbox.selection_clear(0, 'end')
        self.listbox.selection_set(i)
        self.listbox.see(i)
        return 'break'

    def _down(self, ev):
        return self._move(ev, 1)

    def _up(self, ev):
        return self._move(ev, -1)

    def _esc(self, ev):
        if not self.visible() or ev.widget not in (self.owner, self.listbox):
            return None
        self.hide()
        return 'break'

    def _accept_key(self, ev):
        """Tab / Enter: 고른 후보로 채운다. 입력한 글이 고른 후보와 똑같으면 목록만 닫고 원래 키 동작(줄바꿈 등)을 그대로 한다."""
        if not self.visible() or ev.widget not in (self.owner, self.listbox):
            return None
        w = self.owner
        choice = self.items[self._sel()]
        _ln, _col, _cc, typed = self._typed(w)
        hits = candidates(self.words(), typed)                                     # 한글 조합이 방금 끝나 글이 바뀌었을 수 있으니 다시 확인
        if not hits:
            self.hide()
            return None
        if choice not in hits:
            choice = hits[0]
        if norm(choice) == norm(typed):
            self.hide()
            return None
        self.complete(w, choice)
        return 'break'

    def _click(self, ev):
        if not self.visible():
            return
        i = self.listbox.nearest(ev.y)
        if 0 <= i < len(self.items):
            self.complete(self.owner, self.items[i])

    def complete(self, widget, text):
        """치고 있던 조각을 text 로 바꾸고 커서를 그 뒤에 둔다."""
        ln, col, cc, _typed = self._typed(widget)
        widget.delete(f'{ln}.{col}', f'{ln}.{cc}')
        widget.insert(f'{ln}.{col}', text)
        widget.mark_set('insert', f'{ln}.{col + len(text)}')
        self.hide()
        widget.focus_set()
        self._synthetic = True
        try:
            widget.event_generate('<KeyRelease>')                                   # 칸 폭·줄 수 검사, 오타 검사 등 원래 입력 처리가 한 번 더 돌게 한다 (이 목록은 다시 띄우지 않음)
        except Exception:
            pass
        finally:
            self._synthetic = False
