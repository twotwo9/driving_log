# -*- coding: utf-8 -*-
"""journal_symbols.py - [일지 작성] 창의 [특수문자표]: 특수문자를 눌러 입력 중이던 칸에 넣는다

[역할] - open_symbol_table : 특수문자표 창을 연다. (창을 연 채로 일지 칸을 계속 고칠 수 있다)
                             맨 위 '고정' 줄: 자주 쓰는 글자를 고정해 두는 곳 (최대 PIN_MAX 개). 글자를 마우스 오른쪽 단추로 누르면 고정/해제,
                             또는 아래 [고정 편집]을 켜고 글자를 누르면 고정/해제. 고정한 글자는 어느 묶음에서나 노란 바탕으로 보인다.
                             위쪽 묶음 단추를 눌러 묶음을 바꾸고(2줄: 윗줄 7개 / 아랫줄 6개, 줄 나누기는 TAB_ROWS),
                             글자를 누르면 insert(글자) 를 불러 마지막으로 클릭한 입력 칸의 커서 자리에 넣는다.
                             '단위' 묶음 맨 앞에 관경(파이) 기호 ⌀ Ø ø φ Φ ∅ 와 ″ ′ 가 있다.
                             특수문자표는 [일지 작성] 창의 오른쪽 끝 위에 처음부터 붙어서 열리고, 일지 창을 옮기거나 크기를 바꾸면 따라 움직인다.
                             (오른쪽에 자리가 모자라 화면 밖으로 나가더라도 그대로 붙인다)
                             세로 크기: 창 아래 끝을 끌어 세로를 줄일 수 있다. 줄이면 '글자 칸'(심볼 창)에만 스크롤바가 생기고 마우스 휠로 그 칸만 넘어간다.
                             맨 위 안내·고정 줄·묶음 단추·아래 안내와 [닫기] 줄은 움직이지 않는다.
                             처음 열 때 화면 높이보다 내용이 길면(작은 모니터) 글자 칸을 화면에 맞춰 줄여서 열고 스크롤바를 쓴다.
                             마지막으로 맞춘 세로 크기(글자 칸 높이)는 저장해 두었다가 다음에 열 때 그대로 쓴다. (화면에 안 들어가면 화면에 맞춰 줄임)
       - 저장              : '최근' 글자, '고정' 글자, 마지막 세로 크기는 설정 파일(storage 의 설정)의 '_journal_symbols' 에 저장되어 프로그램을 다시 켜도 남는다.
       - GROUPS            : 묶음별 글자 목록 (글자를 더하거나 빼려면 여기만 고친다. 공백으로 글자를 나눈다)
       - TAB_ROWS          : 묶음 단추를 줄별로 어떻게 놓을지 (여기에 없는 묶음은 마지막 줄 끝에 붙는다)
       - COLS              : 한 줄에 놓는 글자 수 (창의 가로 크기). 줄이면 창이 좁고 길어진다.
       - pick_family       : 묶음의 글자들이 같은 크기로 보이는 글꼴을 고른다. 기본 글꼴(맑은 고딕)에 없는 글자는 다른 글꼴로 대신 그려져서
                             글자 크기가 들쭉날쭉할 수 있는데(예: ⑯~⑳), 그럴 때 모든 글자가 들어 있는 글꼴(Segoe UI Symbol 등)로 바꿔 보여 준다.
       - cell_size         : 글자 단추 한 칸의 크기. 어느 글꼴로 그려지든 글자가 잘리지 않도록, 쓸 수 있는 모든 글꼴·모든 글자 중 가장 큰 글자에 맞춘다.
       - view_height       : 처음 열 때 글자 칸의 높이. 저장해 둔 높이가 있으면 그 높이로, 없으면 내용 전체 높이로 열고, 작은 모니터면 화면에 맞춰 줄인다.
       - tab_layout        : 묶음 단추를 TAB_ROWS 대로 줄 나누기
       - _dock             : 특수문자표를 일지 창 오른쪽 끝 위에 붙인다(위치만 바꾸고 크기는 건드리지 않는다). 창이 처음 뜰 때 다른 코드(나타나는 효과·창틀 꾸미기)가 위치를 되돌릴 수 있어 몇 번 다시 붙인다.
[이 파일을 고치는 경우] 특수문자 목록이나 특수문자표 창의 모양·위치를 바꿀 때. 글자를 칸에 넣는 규칙(줄 수·글자 수 제한)은 ui_journal.py.
[불러다 쓰는 파일] ui_journal.py
[이 파일이 부르는 파일] settings.py, storage.py, winutil.py
"""
import math
import settings

try:
    from winutil import _hide_until_ready, _schedule_fade_in, _style_titlebar
except Exception:                                                  # 화면 꾸밈 함수를 못 불러와도 창은 열린다
    _hide_until_ready = _schedule_fade_in = _style_titlebar = None

GROUPS = [                                                        # 묶음 순서 (맨 앞에 '최근'이 따로 붙는다). 단추를 놓는 줄 나누기는 아래 TAB_ROWS
    ('단위', "⌀ Ø ø φ Φ ∅ ″ ′ ° ℃ ℉ Å ℓ Ω ‰ ‱ ％ ㎀ ㎁ ㎂ ㎃ ㎄ ㎅ ㎆ ㎇ ㎈ ㎉ ㎊ ㎋ ㎌ ㎍ ㎎ ㎏ ㎐ ㎑ ㎒ ㎓ ㎔ ㎕ ㎖ ㎗ ㎘ ㎙ ㎚ ㎛ ㎜ ㎝ ㎞ ㎟ ㎠ ㎡ ㎢ ㎣ ㎤ ㎥ ㎦ ㎧ ㎨ ㎩ ㎪ ㎫ ㎬ ㎭ ㎮ ㎯ ㎰ ㎱ ㎲ ㎳ ㎴ ㎵ ㎶ ㎷ ㎸ ㎹ ㎺ ㎻ ㎼ ㎽ ㎾ ㎿ ㏀ ㏁ ㏂ ㏃ ㏄ ㏅ ㏆ ㏇ ㏈ ㏉ ㏊ ㏋ ㏌ ㏍ ㏎ ㏏ ㏐ ㏑ ㏒ ㏓ ㏔ ㏕ ㏖ ㏗ ㏘ ㏙ ㏚ ㏛ ㏜ ㏝"),
    ('화살표', "→ ← ↑ ↓ ↔ ↕ ↗ ↘ ↙ ↖ ⇒ ⇐ ⇑ ⇓ ⇔ ⇕ ⇄ ⇆ ⇅ ↩ ↪ ↵ ↺ ↻ ⇦ ⇨ ⇧ ⇩ ➜ ➔ ➡ ⬅ ⬆ ⬇ ➤ ➢ ▶ ◀ ▷ ◁ ↠ ↞ ↣ ↢ ➥ ➦ ➧ ➨ ➩ ➪"),
    ('수식', "± × ÷ ≠ ≈ ≒ ≡ ≤ ≥ ≪ ≫ ∼ ～ ∞ ∴ ∵ ∑ ∏ √ ∛ ∫ ∂ ∆ ∇ ∠ ⊥ ∥ ∈ ∋ ⊂ ⊃ ∪ ∩ ∧ ∨ ¬ ∀ ∃ π ½ ⅓ ⅔ ¼ ¾ ⅛ ⅜ ⅝ ⅞ ¹ ² ³ ⁴ ⁵ ⁶ ⁷ ⁸ ⁹ ⁰ ₀ ₁ ₂ ₃ ₄ ₅ ₆ ₇ ₈ ₉ ＋ － ＝ ＜ ＞"),
    ('기호', "※ ★ ☆ ♠ ♤ ♣ ♧ ♥ ♡ ♦ ♢ ☎ ☏ ✓ ✔ ✕ ✖ ✗ ✘ ☑ ☒ ☐ ♩ ♪ ♬ ♭ ♯ ☜ ☞ ☝ ☟ ✉ ✂ ✈ ✎ ✏ ☀ ☁ ☂ ☃ ☼ ☺ ☻ ♨ ♀ ♂ ❤ ✿ ❀ ♻ ⚠ ⚑"),
    ('도형', "○ ● ◎ ◉ ◯ ◇ ◆ ◈ □ ■ ▣ ▢ △ ▲ ▽ ▼ ◁ ◀ ▷ ▶ ◐ ◑ ◒ ◓ ◔ ◕ ⊙ ⊕ ⊖ ⊗ ⊘ ▤ ▥ ▦ ▧ ▨ ▩ ▪ ▫ ◦ ◢ ◣ ◤ ◥ ▀ ▄ █ ▌ ▐ ░ ▒ ▓"),
    ('괄호', "( ) [ ] { } < > « » ‹ › ‘ ’ “ ” „ ‚ 「 」 『 』 【 】 〔 〕 〈 〉 《 》 〖 〗 〘 〙 〚 〛 （ ） ［ ］ ｛ ｝ ⟨ ⟩ ⌈ ⌉ ⌊ ⌋"),
    ('숫자', "⓪ ① ② ③ ④ ⑤ ⑥ ⑦ ⑧ ⑨ ⑩ ⑪ ⑫ ⑬ ⑭ ⑮ ⑯ ⑰ ⑱ ⑲ ⑳ ❶ ❷ ❸ ❹ ❺ ❻ ❼ ❽ ❾ ❿ ➀ ➁ ➂ ➃ ➄ ➅ ➆ ➇ ➈ ➉ ⓫ ⓬ ⓭ ⓮ ⓯ ⓰ ⓱ ⓲ ⓳ ⓴"),
    ('번호', "⑴ ⑵ ⑶ ⑷ ⑸ ⑹ ⑺ ⑻ ⑼ ⑽ ⑾ ⑿ ⒀ ⒁ ⒂ ⒃ ⒄ ⒅ ⒆ ⒇ ⒈ ⒉ ⒊ ⒋ ⒌ ⒍ ⒎ ⒏ ⒐ ⒑ ⒒ ⒓ ⒔ ⒕ ⒖ ⒗ ⒘ ⒙ ⒚ ⒛ Ⅰ Ⅱ Ⅲ Ⅳ Ⅴ Ⅵ Ⅶ Ⅷ Ⅸ Ⅹ Ⅺ Ⅻ ⅰ ⅱ ⅲ ⅳ ⅴ ⅵ ⅶ ⅷ ⅸ ⅹ ⅺ ⅻ"),
    ('한글·영문', "㉠ ㉡ ㉢ ㉣ ㉤ ㉥ ㉦ ㉧ ㉨ ㉩ ㉪ ㉫ ㉬ ㉭ ㉮ ㉯ ㉰ ㉱ ㉲ ㉳ ㉴ ㉵ ㉶ ㉷ ㉸ ㉹ ㉺ ㉻ ⓐ ⓑ ⓒ ⓓ ⓔ ⓕ ⓖ ⓗ ⓘ ⓙ ⓚ ⓛ ⓜ ⓝ ⓞ ⓟ ⓠ ⓡ ⓢ ⓣ ⓤ ⓥ ⓦ ⓧ ⓨ ⓩ Ⓐ Ⓑ Ⓒ Ⓓ Ⓔ Ⓕ Ⓖ Ⓗ Ⓘ Ⓙ Ⓚ Ⓛ Ⓜ Ⓝ Ⓞ Ⓟ Ⓠ Ⓡ Ⓢ Ⓣ Ⓤ Ⓥ Ⓦ Ⓧ Ⓨ Ⓩ"),
    ('문장부호', "· … ‥ ～ ― – — ‐ ‧ • ◦ ‣ † ‡ § ¶ ′ ″ 、 。 ， ． ： ； ！ ？ ＿ 〃 〜 ~ ¡ ¿ ‽ ⁂ ❝ ❞"),
    ('선·표', "─ ━ │ ┃ ┄ ┈ ╌ ┌ ┍ ┎ ┏ ┐ ┑ ┒ ┓ └ ┕ ┖ ┗ ┘ ┙ ┚ ┛ ├ ┝ ┞ ┟ ┠ ┡ ┢ ┣ ┤ ┥ ┦ ┧ ┨ ┩ ┪ ┫ ┬ ┭ ┮ ┯ ┰ ┱ ┲ ┳ ┴ ┵ ┶ ┷ ┸ ┹ ┺ ┻ ┼ ┽ ┾ ┿ ╀ ╁ ╂ ╃ ╄ ╅ ╆ ╇ ╈ ╉ ╊ ╋ ═ ║ ╒ ╓ ╔ ╕ ╖ ╗ ╘ ╙ ╚ ╛ ╜ ╝ ╞ ╟ ╠ ╡ ╢ ╣ ╤ ╥ ╦ ╧ ╨ ╩ ╪ ╫ ╬ ╭ ╮ ╯ ╰"),
    ('기타', "㈜ ㈲ ㈔ ㈱ № ℡ ™ © ® ℠ ㈀ ㈁ ㈂ ㈃ ㈄ ㈅ ㈆ ㈇ ㈈ ㈉ ㈊ ㈋ ㈌ ㈍ ㈎ ㈏ ㈐ ㈑ ㈒ ㈓ ㈔ ㈕ ㈖ ㈗ ㈘ ㈙ ㈚ ㈛ ㊤ ㊥ ㊦ ㊧ ㊨ 〒 ㉿"),
]

TAB_ROWS = [                                                       # 묶음 단추를 놓는 줄 (위에서 아래, 왼쪽에서 오른쪽): 7개 + 6개 = 2줄
    ['최근', '단위', '화살표', '수식', '기호', '도형', '괄호'],     # 기호 -> 도형 -> 괄호가 같은 줄
    ['숫자', '번호', '한글·영문', '문장부호', '선·표', '기타'],
]
RECENT_MAX = 24
PIN_ROWS = 2                                                       # '고정' 줄의 줄 수
COLS = 9                                                           # 한 줄에 놓는 글자 수 (예전 12 -> 9: 가로를 3칸 줄이고 세로를 더 길게)
PIN_MAX = COLS * PIN_ROWS                                          # 고정할 수 있는 글자 수 (고정 줄에 꽉 차는 만큼)
BTN_FONT_SIZE = 12
CELL_PAD = (16, 10)                                                # 글자 둘레 여백(가로, 세로 px): 단추 테두리·눌림까지 들어가게
DOCK_RETRY_MS = (0, 40, 120, 300, 700)                             # 창이 뜬 직후 위치가 되돌려지는 경우를 위해 이 시간(ms)마다 다시 붙인다
SIZE_WATCH_MS = 900                                                # 창을 연 뒤 이 시간(ms)이 지나서부터 바뀐 크기만 '사용자가 맞춘 크기'로 보고 저장한다
SIZE_SAVE_DELAY_MS = 400                                           # 크기를 끌어 바꾸는 동안은 기다렸다가, 멈춘 뒤 이 시간(ms) 뒤에 한 번 저장한다
SCREEN_MARGIN = 110                                                # 처음 열 때 화면 아래에 남겨 둘 높이(px): 작업 표시줄·창 제목 줄 몫
MIN_VIEW_H = 120                                                   # 글자 칸(스크롤되는 부분)은 세로를 아무리 줄여도 이 높이(px)보다는 작아지지 않는다
MAX_VIEW_H = 5000                                                  # 저장값이 이보다 크면 잘못된 값으로 보고 버린다
SCROLL_STEP = 36                                                   # 마우스 휠 한 칸에 넘어가는 높이(px)
PIN_BG, PIN_ACTIVE_BG = '#FFF0B3', '#FFE680'                       # 고정한 글자 단추의 바탕색
STATE_KEY = '_journal_symbols'                                     # 설정 파일에 저장하는 이름
_RECENT = []                                                       # 최근에 넣은 글자 (설정 파일에 저장되어 프로그램을 다시 켜도 남는다)
_PINNED = []                                                       # 고정한 글자 (설정 파일에 저장)
_VIEW = {'h': None}                                                # 마지막으로 맞춘 글자 칸 높이(px) (설정 파일에 저장). None = 맞춘 적 없음
_loaded = False
_DEFAULT_FAMILY = '맑은 고딕'
_FAMILY_CHOICES = ['맑은 고딕', 'Malgun Gothic', 'Segoe UI Symbol', 'MS Gothic', '굴림', 'Gulim', 'Arial Unicode MS', '바탕', 'Batang']
_family_cache = {}
_cell_cache = {}


def group_chars(text):
    """묶음 글자 문자열 -> 글자 목록 (공백으로 나눔, 같은 글자는 한 번만)"""
    seen, out = set(), []
    for ch in text.split():
        if ch not in seen:
            seen.add(ch)
            out.append(ch)
    return out


def tab_layout(names, rows=None):
    """묶음 이름들을 TAB_ROWS 대로 줄 나누기 -> [[이름, ...], ...]. TAB_ROWS 에 없는 이름은 마지막 줄 끝에 붙이고, names 에 없는 이름은 뺀다."""
    rows = TAB_ROWS if rows is None else rows
    have = set(names)
    out, used = [], set()
    for row in rows:
        line = [n for n in row if n in have and n not in used]
        used.update(line)
        if line:
            out.append(line)
    rest = [n for n in names if n not in used]
    if rest:
        if out:
            out[-1].extend(rest)
        else:
            out.append(rest)
    return out


def _clean_list(v, limit):
    """저장된 값 -> 한 글자짜리 글자 목록 (잘못된 값·겹침은 버리고 limit 개까지만)"""
    out = []
    if isinstance(v, (list, tuple)):
        for c in v:
            if isinstance(c, str) and len(c) == 1 and not c.isspace() and c not in out:
                out.append(c)
    return out[:limit]


def _clean_height(v):
    """저장된 세로 크기 -> 정수(px). 숫자가 아니거나 너무 작거나 크면 None"""
    try:
        h = int(v)
    except (TypeError, ValueError):
        return None
    return h if MIN_VIEW_H <= h <= MAX_VIEW_H else None


def _load_state():
    """설정 파일에서 최근·고정 글자와 마지막 세로 크기를 읽는다 (프로그램을 켠 뒤 처음 열 때 한 번만). 읽지 못하면 빈 값으로 시작한다."""
    global _loaded
    if _loaded:
        return
    _loaded = True
    try:
        import storage
        data = storage._read_config().get(STATE_KEY) or {}
        _RECENT[:] = _clean_list(data.get('recent'), RECENT_MAX)
        _PINNED[:] = _clean_list(data.get('pinned'), PIN_MAX)
        _VIEW['h'] = _clean_height(data.get('view_h'))
    except Exception:
        pass


def _save_state():
    """최근·고정 글자와 마지막 세로 크기를 설정 파일에 저장한다. 모두 비면 저장분을 지운다. 저장에 실패해도 이번 실행에서는 그대로 쓴다."""
    try:
        import storage
        cfg = storage._read_config()
        if _RECENT or _PINNED or _VIEW['h']:
            data = {'recent': list(_RECENT[:RECENT_MAX]), 'pinned': list(_PINNED[:PIN_MAX])}
            if _VIEW['h']:
                data['view_h'] = int(_VIEW['h'])
            cfg[STATE_KEY] = data
        else:
            cfg.pop(STATE_KEY, None)
        storage._write_config(cfg)
    except Exception:
        pass


def _remember(ch):
    if ch in _RECENT:
        _RECENT.remove(ch)
    _RECENT.insert(0, ch)
    del _RECENT[RECENT_MAX:]
    _save_state()


def code_text(ch):
    return f"U+{ord(ch):04X}"


def view_height(full_h, fixed_h, screen_h, top_y, saved_h=None):
    """처음 열 때 글자 칸(스크롤되는 부분)의 높이(px). full_h = 가장 긴 묶음이 다 보이는 높이, fixed_h = 글자 칸을 뺀 나머지(안내·고정 줄·묶음 단추·닫기 줄)의 높이.
    saved_h = 마지막으로 맞춘 높이(없으면 None). 창 전체가 화면 아래까지 들어가는 만큼이 위쪽 한도이고, 저장한 높이는 그 한도와 full_h 를 넘지 않게 쓴다."""
    room = screen_h - max(0, top_y) - SCREEN_MARGIN - fixed_h
    limit = max(MIN_VIEW_H, min(full_h, room))
    if saved_h:
        return int(max(MIN_VIEW_H, min(saved_h, limit)))
    return int(limit)


def pick_family(tkfont, root, chars, size=BTN_FONT_SIZE):
    """chars 가 가장 고르게(같은 크기로) 그려지는 글꼴 이름. 기본 글꼴이 이미 고르면 기본 글꼴을 쓴다.
    글꼴에 없는 글자는 다른 글꼴로 대신 그려지는데, 그때 글자 폭이 달라진다. 그래서 글자마다 폭을 재어 들쭉날쭉한 정도(최대-최소)가 작은 글꼴을 고른다.
    기본 글꼴보다 들쭉날쭉함이 절반 이하로 줄고 4px 이상 줄 때만 다른 글꼴로 바꾼다."""
    key = (tuple(chars), size)
    if key in _family_cache:
        return _family_cache[key]
    best = _DEFAULT_FAMILY
    try:
        fams = set(tkfont.families(root))
        spreads = {}
        for fam in _FAMILY_CHOICES:
            if fam not in fams:
                continue
            f = tkfont.Font(root=root, family=fam, size=size)
            ws = [f.measure(c) for c in chars]
            if ws and min(ws) > 0:
                spreads[fam] = max(ws) - min(ws)
        base = next((fam for fam in (_DEFAULT_FAMILY, 'Malgun Gothic') if fam in spreads), None)
        if spreads:
            alt = min(spreads, key=lambda k: (spreads[k], _FAMILY_CHOICES.index(k)))
            if base is None:
                best = alt
            elif spreads[alt] * 2 <= spreads[base] and spreads[base] - spreads[alt] >= 4:
                best = alt
            else:
                best = base
    except Exception:
        best = _DEFAULT_FAMILY
    _family_cache[key] = best
    return best


def cell_size(tkfont, root, all_chars, size=BTN_FONT_SIZE):
    """글자 단추 한 칸의 (가로, 세로) px. 쓸 수 있는 모든 글꼴로 모든 글자를 재어 가장 큰 글자에 여백을 더한 값.
    (묶음마다 글꼴이 달라도 글자가 잘리지 않고, 묶음을 바꿔도 칸 크기가 같다)"""
    key = (tuple(all_chars), size)
    if key in _cell_cache:
        return _cell_cache[key]
    w_max, h_max = 0, 0
    try:
        fams = set(tkfont.families(root))
    except Exception:
        fams = set()
    for fam in _FAMILY_CHOICES:
        if fam not in fams:
            continue
        try:
            f = tkfont.Font(root=root, family=fam, size=size)
            h_max = max(h_max, int(f.metrics('linespace')))
            w_max = max([w_max] + [int(f.measure(c)) for c in all_chars])
        except Exception:
            continue
    if w_max <= 0 or h_max <= 0:                                   # 글꼴을 재지 못하면 넉넉한 기본값
        w_max, h_max = size * 2, size * 2
    cw = max(w_max + CELL_PAD[0], h_max + CELL_PAD[1])             # 거의 정사각형으로
    out = (cw, h_max + CELL_PAD[1])
    _cell_cache[key] = out
    return out


def _dock(tk, pal, owner):
    """특수문자표를 일지 작성 창의 오른쪽 끝 위에 붙인다 (위치만 바꾸고 크기는 그대로). 오른쪽에 자리가 모자라 화면 밖으로 나가도 그대로 붙인다."""
    try:
        if not pal.winfo_exists():
            return
        owner.update_idletasks()
        x = owner.winfo_rootx() + owner.winfo_width()
        y = owner.winfo_rooty()
        pal.geometry(f"{x:+d}{y:+d}")                              # 음수 좌표도 안전하게 (+-5 가 되지 않게)
    except tk.TclError:
        pass


def open_symbol_table(tk, ttk, owner, anchor, insert, target_name=None):
    """특수문자표 창을 열어 돌려준다. 창은 owner(일지 작성 창)의 오른쪽 끝 위에 붙어 다닌다.
    owner = 일지 작성 창, anchor = [특수문자표] 단추(지금은 위치에 쓰지 않는다),
    insert(글자) -> (성공 여부, 안내 문구)   입력 칸에 글자를 넣는 함수 (ui_journal 이 정한다),
    target_name() -> 지금 글자가 들어갈 칸 이름(없으면 '')"""
    from tkinter import font as tkfont
    _load_state()
    pal = tk.Toplevel(owner)
    pal.geometry(f"{owner.winfo_rootx() + owner.winfo_width():+d}{owner.winfo_rooty():+d}")   # 뜨자마자 오른쪽 끝에 (왼쪽 끝에 잠깐 나타나지 않게)
    if _hide_until_ready:
        try:
            _hide_until_ready(pal)
        except Exception:
            pass
    pal.title("특수문자표")
    pal.resizable(False, True)                                     # 가로는 고정, 세로만 줄이고 늘릴 수 있다
    try:
        pal.transient(owner)
        pal.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    except tk.TclError:
        pass
    pal.columnconfigure(0, weight=1)
    pal.rowconfigure(4, weight=1)                                  # 세로를 줄이고 늘릴 때 글자 칸(4행)만 따라 변한다

    target_var, info_var = tk.StringVar(value=''), tk.StringVar(value='')
    pin_mode = tk.BooleanVar(value=False)
    tk.Label(pal, justify='left', fg='#1F2F5C', font=('맑은 고딕', 9, 'bold'), anchor='w',
             text="문자를 선택하면 커서 자리에 들어갑니다."
             ).grid(row=0, column=0, padx=12, pady=(10, 2), sticky='w')
    tk.Label(pal, textvariable=target_var, anchor='w', fg='#333333').grid(row=1, column=0, padx=12, sticky='w')

    names = ['최근'] + [t for t, _s in GROUPS]
    chars_of = {t: group_chars(s) for t, s in GROUPS}
    every = sorted({c for cs in chars_of.values() for c in cs})
    cw, chh = cell_size(tkfont, pal, every)                        # 글자 단추 한 칸의 크기 (모든 묶음 공통)
    rows_max = int(math.ceil(max(len(cs) for cs in chars_of.values()) / float(COLS)))
    gap = 2
    grid_w = COLS * (cw + gap) + 12                                # 글자 칸 안쪽 가로 (양쪽 여백 6px 포함)
    full_h = rows_max * (chh + gap) + 12                           # 가장 긴 묶음이 다 보이는 높이
    gvar = tk.StringVar(value=names[0])

    # 글자 칸(심볼 창): 이 부분만 스크롤된다. 스크롤바는 항상 자리를 잡아 두어 가로 크기가 변하지 않는다.
    body = tk.Frame(pal, relief='groove', bd=1)
    body.grid(row=4, column=0, padx=10, pady=(2, 4), sticky='nsew')
    vbar = tk.Scrollbar(body, orient='vertical')
    sbw = max(vbar.winfo_reqwidth(), 17)
    canvas = tk.Canvas(body, highlightthickness=0, bd=0, bg=pal.cget('bg'), yscrollincrement=SCROLL_STEP, width=grid_w, height=full_h)
    canvas.configure(yscrollcommand=vbar.set)
    vbar.configure(command=canvas.yview)
    vbar.pack(side='right', fill='y')
    canvas.pack(side='left', fill='both', expand=True)
    inner = tk.Frame(canvas)
    canvas.create_window((6, 6), window=inner, anchor='nw')

    def sync_region(_ev=None):
        canvas.configure(scrollregion=(0, 0, grid_w, inner.winfo_reqheight() + 12))
    inner.bind('<Configure>', sync_region)

    box_w = grid_w + sbw + 2                                       # 고정 줄 가로 = 글자 칸 가로(스크롤바·테두리 포함)
    pin_box = tk.LabelFrame(pal, text="고정 (우클릭으로 고정/해제)", fg='#7A5B00', width=box_w, height=PIN_ROWS * (chh + gap) + 40)
    pin_box.grid(row=2, column=0, padx=10, pady=(6, 2))
    pin_box.pack_propagate(False)                                  # 고정한 글자가 적어도·많아도 줄 크기는 그대로
    pin_inner = tk.Frame(pin_box)
    pin_inner.pack(anchor='nw', padx=4)

    tabs = tk.Frame(pal)
    tabs.grid(row=3, column=0, padx=10, pady=(8, 2), sticky='w')
    tk.Label(pal, textvariable=info_var, anchor='w', fg='#1F6FEB', width=40).grid(row=5, column=0, padx=12, sticky='w')
    bar = tk.Frame(pal)
    bar.grid(row=6, column=0, padx=10, pady=(4, 10), sticky='ew')
    tk.Checkbutton(bar, text="고정 편집 (글자를 누르면 고정/해제)", variable=pin_mode).pack(side='left')
    tk.Button(bar, text="닫기", width=8, command=pal.destroy).pack(side='right')

    def refresh_target(*_a):
        name = ''
        try:
            name = target_name() if target_name else ''
        except Exception:
            name = ''
        target_var.set(f"넣을 칸: {name}" if name else "넣을 칸: (일지 입력 칸을 먼저 클릭하세요)")

    def toggle_pin(ch):
        if ch in _PINNED:
            _PINNED.remove(ch)
            info_var.set(f"'{ch}' 고정을 해제했습니다.")
        elif len(_PINNED) >= PIN_MAX:
            info_var.set(f"고정은 {PIN_MAX}개까지입니다. 다른 글자의 고정을 먼저 해제하세요.")
            return
        else:
            _PINNED.append(ch)
            info_var.set(f"'{ch}' 을(를) 고정했습니다.")
        _save_state()
        refresh_pins()
        show(gvar.get())

    def do_insert(ch):
        ok, msg = insert(ch)
        if ok:
            _remember(ch)
            if gvar.get() == '최근':
                show('최근')
        info_var.set(msg or (f"'{ch}' 을(를) 넣었습니다." if ok else ''))
        refresh_target()

    def on_char(ch):
        if pin_mode.get():
            toggle_pin(ch)
        else:
            do_insert(ch)

    def on_right(ev, ch):
        m = tk.Menu(pal, tearoff=0)
        m.add_command(label="고정 해제" if ch in _PINNED else "고정에 추가", command=lambda: toggle_pin(ch))
        try:
            m.tk_popup(ev.x_root, ev.y_root)
        finally:
            m.grab_release()

    def make_cell(parent, ch, fam):
        """글자 단추 하나: 칸 크기를 고정하고 단추를 칸에 꽉 채운다 (글꼴이 달라도 같은 크기, 글자가 잘리지 않음). 고정한 글자는 노란 바탕."""
        cell = tk.Frame(parent, width=cw, height=chh)
        cell.pack_propagate(False)
        b = tk.Button(cell, text=ch, font=(fam, BTN_FONT_SIZE), padx=0, pady=0, command=lambda c=ch: on_char(c))
        if ch in _PINNED:
            b.configure(bg=PIN_BG, activebackground=PIN_ACTIVE_BG)
        b.pack(fill='both', expand=True)
        b.bind('<Enter>', lambda e, c=ch: info_var.set(f"{c}   {code_text(c)}" + ("   (고정됨)" if c in _PINNED else "")))
        b.bind('<Button-3>', lambda e, c=ch: on_right(e, c))
        return cell

    def fill(frame, chars, empty_text):
        for w in frame.winfo_children():
            w.destroy()
        if not chars:
            tk.Label(frame, text=empty_text, fg='gray', padx=10, pady=8, justify='left').grid(row=0, column=0)
            return
        fam = pick_family(tkfont, pal, chars)
        for i, ch in enumerate(chars):
            make_cell(frame, ch, fam).grid(row=i // COLS, column=i % COLS, padx=1, pady=1)

    def refresh_pins():
        fill(pin_inner, list(_PINNED), "자주 쓰는 글자를 마우스 오른쪽 단추로 누르면\n여기에 고정됩니다.")

    def show(name):
        chars = list(_RECENT) if name == '최근' else chars_of[name]
        fill(inner, chars, "아직 넣은 글자가 없습니다.\n다른 묶음에서 글자를 넣으면\n여기에 쌓입니다.")

    def choose(*_a):
        show(gvar.get())
        canvas.yview_moveto(0)                                     # 묶음을 바꾸면 글자 칸을 맨 위로

    for r_, line in enumerate(tab_layout(names)):                  # 묶음 단추: TAB_ROWS 대로 2줄 (윗줄 7개, 아랫줄 6개)
        for c_, nm in enumerate(line):
            tk.Radiobutton(tabs, text=nm, value=nm, variable=gvar, indicatoron=0, padx=7, pady=2, command=choose
                           ).grid(row=r_, column=c_, padx=1, pady=1, sticky='ew')

    refresh_pins()
    gvar.set('최근' if _RECENT else names[1])
    choose()

    # 창 크기를 정한다: 글자 칸을 뺀 나머지 높이를 재고, 마지막으로 맞춘 높이가 있으면 그 높이로 연다. 화면에 안 들어가면(작은 모니터) 글자 칸만 줄인다.
    pal.update_idletasks()
    fixed_h = pal.winfo_reqheight() - canvas.winfo_reqheight()
    canvas.configure(height=view_height(full_h, fixed_h, pal.winfo_screenheight(), owner.winfo_rooty(), _VIEW['h']))
    pal.update_idletasks()
    win_w = pal.winfo_reqwidth()
    pal.minsize(win_w, fixed_h + MIN_VIEW_H)
    pal.maxsize(win_w, fixed_h + full_h)                           # 내용보다 더 길게 늘려 빈 칸이 생기지 않게

    # 사용자가 창 크기를 바꾸면 그 크기를 저장한다 (창을 연 직후의 자동 크기 조정은 저장하지 않는다)
    watch = {'on': False, 'job': None}

    def remember_size():
        watch['job'] = None
        try:
            h = int(canvas.winfo_height())
        except tk.TclError:
            return
        h = max(MIN_VIEW_H, min(h, full_h))
        if h != _VIEW['h']:
            _VIEW['h'] = h
            _save_state()

    def on_pal_configure(ev):
        if ev.widget is not pal or not watch['on']:
            return
        try:
            if watch['job']:
                pal.after_cancel(watch['job'])
            watch['job'] = pal.after(SIZE_SAVE_DELAY_MS, remember_size)     # 끄는 동안 계속 저장하지 않고, 멈춘 뒤 한 번만
        except tk.TclError:
            pass
    pal.bind('<Configure>', on_pal_configure, add='+')
    pal.after(SIZE_WATCH_MS, lambda: watch.__setitem__('on', True))

    def on_wheel(ev):
        """마우스 휠: 창 어디에서 돌려도 글자 칸만 넘어간다. 글자가 칸보다 길 때만."""
        try:
            if inner.winfo_reqheight() + 12 <= canvas.winfo_height():
                return
            step = -1 if ev.delta > 0 else 1
            canvas.yview_scroll(step * max(1, abs(int(ev.delta)) // 120), 'units')
        except tk.TclError:
            pass
    pal.bind('<MouseWheel>', on_wheel)

    pal.bind('<Escape>', lambda ev: pal.destroy())
    pal.bind('<FocusIn>', refresh_target)
    refresh_target()

    # 일지 작성 창을 옮기거나 크기를 바꾸면 따라간다. (이 핸들러는 일지 창마다 한 번만 달고, 그때 열려 있는 특수문자표를 따라가게 한다)
    owner._sym_pal = pal
    if not getattr(owner, '_sym_dock_bound', False):
        owner._sym_dock_bound = True
        pend = {'id': None}

        def on_owner_move(ev):
            if ev.widget is not owner:
                return
            cur = getattr(owner, '_sym_pal', None)
            try:
                if cur is None or not cur.winfo_exists():
                    return
                if pend['id']:
                    cur.after_cancel(pend['id'])
                pend['id'] = cur.after(10, lambda: _dock(tk, cur, owner))
            except tk.TclError:
                pass
        owner.bind('<Configure>', on_owner_move, add='+')

    def redock(*_a):
        _dock(tk, pal, owner)
    redock()
    if _schedule_fade_in:
        try:
            _schedule_fade_in(pal)
        except Exception:
            pass
    if _style_titlebar:
        try:
            pal.after(150, lambda: _style_titlebar(pal))
        except Exception:
            pass
    pal.bind('<Map>', lambda ev: redock() if ev.widget is pal else None)   # 화면에 나타나는 순간에도 다시 붙인다
    for ms in DOCK_RETRY_MS:                                       # 나타나는 효과·창틀 꾸미기가 위치를 되돌려도 곧 제자리로
        try:
            pal.after(ms, redock)
        except tk.TclError:
            pass
    return pal
