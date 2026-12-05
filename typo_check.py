# -*- coding: utf-8 -*-
"""typo_check.py - [일지 작성] 용무·목적지 칸의 오타 의심 단어를 빨간색(밑줄)으로 표시한다.

[이 검사가 하는 일 / 못 하는 일]  (중요)
- 단어 하나하나를 보는 검사다. 문장의 앞뒤 뜻(문맥)이나 문법은 이해하지 못한다.
- '아는 단어' 목록과 비교해서, 목록에 없는데 아는 단어와 자모 한두 개만 다른 말을 오타로 의심한다.
    예) 정능천 -> 정릉천 (ㄴ/ㄹ),  중량천 -> 중랑천 (ㅑ/ㅏ),  접검 -> 점검 (ㅂ/ㅁ)
- 아는 단어에서 멀리 떨어진 새 단어(처음 쓰는 지명 등)는 오타라고 보지 않는다. (정상 단어를 빨갛게 칠하는 일을 줄이려는 것)
- 띄어쓰기, 되/돼, 조사 호응, 같은 소리의 다른 말 같은 문맥이 필요한 오류는 찾지 못한다.

[아는 단어는 어디서 오나]
  1) 이 프로그램이 이미 알고 있는 말: 목적지 거리표(키워드), settings.py 의 지명·행정동·키워드, 아래 기본 단어
  2) 저장한 일지에서 배운 말: 저장할 때 오타로 의심되지 않은 단어를 '차량운행일지_단어사전.json'(로그 폴더)에 모아 둔다
  3) 사용자가 "맞는 말"이라고 알려 준 말: 빨간 글씨를 오른쪽 단추로 눌러 [맞는 말로 등록]
[조사·접미사] 청계천에서, 정릉천변 처럼 뒤에 조사가 붙은 말은 앞부분(청계천, 정릉천)으로 비교한다.
[이 파일을 고치는 경우] 기본 단어(_BASE_WORDS)·조사 목록(_SUFFIXES)을 늘리거나, 의심 기준(자모 거리 1~2)을 바꿀 때. 화면에 붙이는 부분은 ui_journal.py 의 checker.
[불러다 쓰는 파일] ui_journal.py   [이 파일이 부르는 파일] settings.py (engine.py 는 목적지 거리표를 읽을 때만)
"""
import json
import os
import re

import settings

_TOKEN = re.compile(r'[가-힣]{2,}')
_SUFFIXES = sorted([
    '으로', '에서', '에게', '까지', '부터', '이나', '라도', '마다', '보다', '처럼', '에는', '에도', '으로는', '으로도', '에서는', '에서도',
    '일대', '인근', '주변', '부근', '방면', '방향', '구간', '지역', '현장', '변', '쪽', '내', '중', '등',
    '을', '를', '은', '는', '이', '가', '의', '에', '로', '과', '와', '도', '만', '및',
], key=len, reverse=True)
_BASE_WORDS = [
    '순찰', '점검', '청소', '준설', '흡입', '빗지킴이', '출장', '회의', '보고', '협의', '교육', '행사', '민원', '현장', '확인', '조사', '측정', '수거',
    '운반', '정비', '차고', '청소차고', '구청', '동대문구청', '서울시청', '시청', '하천', '정화', '방제', '수질', '관리', '작업', '복구', '이동', '복귀',
    '출발', '도착', '업무', '지원', '협조', '연락', '자재', '장비', '물품', '운행', '주유', '세차', '정기', '긴급', '안전', '순회', '감독', '입회',
]
_CHO = 'ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ'
_JUNG = 'ㅏㅐㅑㅒㅓㅔㅕㅖㅗㅘㅙㅚㅛㅜㅝㅞㅟㅠㅡㅢㅣ'
_JONG = [''] + list('ㄱㄲㄳㄴㄵㄶㄷㄹㄺㄻㄼㄽㄾㄿㅀㅁㅂㅄㅅㅆㅇㅈㅊㅋㅌㅍㅎ')
DICT_NAME = '차량운행일지_단어사전.json'
TAG = 'typo'
COLOR = '#D00000'
STATUS_PREFIX = '오타 의심'


def jamo(word):
    """한글 글자를 초성·중성·종성으로 풀어 쓴다 ('정릉천' -> 'ㅈㅓㅇㄹㅡㅇㅊㅓㄴ')."""
    out = []
    for ch in word:
        o = ord(ch) - 0xAC00
        if 0 <= o < 11172:
            out.append(_CHO[o // 588])
            out.append(_JUNG[(o % 588) // 28])
            if _JONG[o % 28]:
                out.append(_JONG[o % 28])
        else:
            out.append(ch)
    return ''.join(out)


def jamo_distance(a, b, limit=3):
    """자모 단위 편집 거리(레벤슈타인). limit 을 넘는 것이 확실해지면 limit + 1 을 돌려준다."""
    a, b = jamo(a), jamo(b)
    if abs(len(a) - len(b)) > limit:
        return limit + 1
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        if min(cur) > limit:
            return limit + 1
        prev = cur
    return prev[-1]


def collect_words(obj, out=None):
    """문자열·정규식·튜플·목록·딕셔너리 안에서 한글 단어(2글자 이상)를 모두 뽑는다."""
    out = set() if out is None else out
    if obj is None:
        return out
    if isinstance(obj, re.Pattern):
        obj = obj.pattern
    if isinstance(obj, str):
        out.update(_TOKEN.findall(obj))
    elif isinstance(obj, dict):
        for k in obj:
            collect_words(k, out)
    elif isinstance(obj, (tuple, list, set, frozenset)):
        for x in obj:
            collect_words(x, out)
    return out


def tokens(text):
    """글 -> [(줄 번호(0부터), 시작 열, 끝 열, 단어), ...]  (한글 2글자 이상 덩어리)"""
    res = []
    for i, line in enumerate(str(text).split('\n')):
        for m in _TOKEN.finditer(line):
            res.append((i, m.start(), m.end(), m.group()))
    return res


class TypoChecker:
    """오타 의심 검사기. 단어 목록을 한 번 만들어 두고(처음 쓸 때), 글에서 의심 단어를 찾는다.
    status_get / status_set: 화면 아래 상태 줄을 읽고 쓰는 함수(없어도 됨). 의심 단어가 있으면 거기에 안내를 띄운다."""

    def __init__(self, status_get=None, status_set=None, extra_words=()):
        self.known = {}                       # 단어 -> 횟수
        self._by_len = {}                     # 글자 수 -> [단어]
        self._loaded = False
        self._extra = list(extra_words)
        self._dirty = False
        self._status_get, self._status_set = status_get, status_set
        self._jobs = {}                       # 위젯 -> 예약된 검사

    # ---------- 단어 목록 ----------
    def _add(self, word, n=1):
        if len(word) < 2:
            return
        if word not in self.known:
            self._by_len.setdefault(len(word), []).append(word)
        self.known[word] = self.known.get(word, 0) + n

    def dict_path(self):
        return os.path.join(os.path.dirname(settings.FILES['log_file']), DICT_NAME)

    def load(self):
        """아는 단어 목록을 만든다 (처음 한 번). 어느 한 곳이 실패해도 나머지로 계속한다."""
        if self._loaded:
            return
        self._loaded = True
        for w in _BASE_WORDS:
            self._add(w, 5)
        for w in self._extra:
            self._add(w, 5)
        try:                                                                         # settings.py 의 지명·행정동·키워드
            for name in ('STANDARD_DISTANCES_REGEX', 'DONG_NAME_ONLY_DISTANCES'):
                for w in collect_words(getattr(settings, name, None)):
                    self._add(w, 5)
            for name in dir(settings):
                if 'KEYWORD' in name.upper():
                    for w in collect_words(getattr(settings, name, None)):
                        self._add(w, 5)
        except Exception:
            pass
        try:                                                                         # 목적지 거리표(엑셀)의 키워드
            import engine
            path = settings.FILES.get('distance_table')
            if path and os.path.exists(path):
                for w in collect_words(engine.load_standard_distances_from_excel(path)):
                    self._add(w, 5)
        except Exception:
            pass
        try:                                                                         # 이전에 저장한 일지에서 배운 단어·사용자가 등록한 단어
            with open(self.dict_path(), 'r', encoding='utf-8') as f:
                data = json.load(f)
            for w, n in (data.get('words') or {}).items():
                self._add(str(w), int(n))
        except (OSError, ValueError, AttributeError):
            pass

    def save(self):
        """배운 단어를 로그 폴더의 사전 파일에 저장한다 (바뀐 것이 있을 때만). 저장하지 못해도 그냥 넘어간다."""
        if not self._dirty:
            return
        try:
            path = self.dict_path()
            os.makedirs(os.path.dirname(path), exist_ok=True)
            tmp = path + '.tmp'
            with open(tmp, 'w', encoding='utf-8') as f:
                json.dump({'v': 1, 'words': self.known}, f, ensure_ascii=False)
            os.replace(tmp, path)
            self._dirty = False
        except OSError:
            pass

    # ---------- 검사 ----------
    def _stems(self, word):
        """단어와, 끝의 조사·접미사를 떼어 낸 앞부분들."""
        res = [word]
        for suf in _SUFFIXES:
            if word.endswith(suf) and len(word) - len(suf) >= 2:
                res.append(word[:-len(suf)])
        return res

    def _segmented(self, word):
        """붙여 쓴 말이 아는 단어(2글자 이상) 몇 개로 딱 나뉘면 True (예: 청계천순찰). 끝의 조사는 허용."""
        for stem in self._stems(word):
            ok = [False] * (len(stem) + 1)
            ok[0] = True
            for i in range(2, len(stem) + 1):
                ok[i] = any(ok[j] and stem[j:i] in self.known for j in range(0, i - 1))
            if ok[len(stem)]:
                return True
        return False

    def _road_name(self, word):
        """'홍릉로'·'한천로'·'왕산로'·'답십리길' 같은 도로명이면 True: 3글자 이상이고 끝이 '로'·'길'인 말.
        도로명은 고유한 이름이라 비슷한 다른 말(홍릉초·하천로)의 오타로 보면 정상 단어가 빨갛게 칠해지므로 오타로 의심하지 않는다."""
        return len(word) >= 3 and word[-1] in ('로', '길')

    def is_known(self, word):
        return any(s in self.known for s in self._stems(word)) or self._segmented(word) or self._road_name(word)

    def suggest(self, word):
        """아는 단어가 아닌 word 와 자모 1개(긴 말은 2개)만 다른 아는 단어를 찾아 (추천 단어, 거리) 로 돌려준다. 없으면 None."""
        best = None
        for stem in self._stems(word):
            limit = 2 if len(stem) >= 4 else 1
            for ln in (len(stem) - 1, len(stem), len(stem) + 1):
                for w in self._by_len.get(ln, ()):
                    d = jamo_distance(stem, w, limit)
                    if d <= limit and w != stem:
                        key = (d, -self.known.get(w, 0))
                        if best is None or key < best[0]:
                            best = (key, w, stem)
        if best is None:
            return None
        sug = best[1] + word[len(best[2]):]                    # 떼어 낸 조사·접미사는 그대로 붙인다
        return sug, best[0][0]

    def find(self, text):
        """글에서 오타 의심 단어를 찾는다 -> [{'line','start','end','word','suggest'}, ...]"""
        self.load()
        out = []
        for line, s, e, w in tokens(text):
            if self.is_known(w):
                continue
            sg = self.suggest(w)
            if sg:
                out.append({'line': line, 'start': s, 'end': e, 'word': w, 'suggest': sg[0]})
        return out

    # ---------- 배우기 ----------
    def learn(self, text):
        """저장한 글에서 오타로 의심되지 않는 단어를 사전에 더한다. 의심 단어는 배우지 않는다 -> 오타가 사전에 쌓이지 않는다."""
        self.load()
        bad = {(d['line'], d['start']) for d in self.find(text)}
        for line, s, e, w in tokens(text):
            if (line, s) in bad:
                continue
            if w in self.known:
                self.known[w] += 1                             # 이미 아는 단어: 쓴 횟수만 늘린다 (파일은 새 단어가 생길 때만 다시 쓴다)
            else:
                self._add(w, 1)                                # 처음 보는 단어: 새로 넣고 사전 파일에 저장
                self._dirty = True
        self.save()

    def learn_rows(self, rows):
        """[(용무, 목적지), ...] 의 글을 모두 배운다."""
        self.learn('\n'.join(f"{p}\n{t}" for p, t in rows))

    def approve(self, word):
        """사용자가 '맞는 말'이라고 알려 준 단어를 아는 단어로 등록한다."""
        self.load()
        self._add(word, 5)
        self._dirty = True
        self.save()

    # ---------- 화면(Text 칸)에 붙이기 ----------
    def attach(self, widget, field=''):
        """Text 칸에 오타 표시를 붙인다: 글을 고치면(약 0.5초 뒤) 의심 단어가 빨간 밑줄 글씨가 되고, 그 단어를 오른쪽 단추로 누르면 고치기·등록 메뉴가 뜬다."""
        widget.tag_configure(TAG, foreground=COLOR, underline=True)
        widget.bind('<KeyRelease>', lambda ev, w=widget: self.schedule(w), add='+')

        def on_modified(ev, w=widget):                           # 붙여넣기·프로그램이 넣은 글(불러오기)도 잡는다: 칸의 '바뀜' 표시가 켜질 때마다
            try:
                if w.edit_modified():
                    w.edit_modified(False)
                    self.schedule(w)
            except Exception:
                pass
        widget.bind('<<Modified>>', on_modified, add='+')
        widget.bind('<Button-3>', lambda ev, w=widget: self._menu(ev, w), add='+')
        self.schedule(widget)

    def schedule(self, widget, delay=500):
        """잠깐 기다렸다가(글을 계속 치는 동안은 검사하지 않음) 검사한다."""
        try:
            old = self._jobs.pop(widget, None)
            if old is not None:
                widget.after_cancel(old)
            self._jobs[widget] = widget.after(delay, lambda w=widget: self.refresh(w))
        except Exception:
            pass

    def refresh(self, widget):
        """칸의 글을 다시 검사해 빨간 표시를 새로 칠한다."""
        try:
            self._jobs.pop(widget, None)
            text = widget.get('1.0', 'end-1c')
            widget.tag_remove(TAG, '1.0', 'end')
            hits = self.find(text)
            for h in hits:
                widget.tag_add(TAG, f"{h['line'] + 1}.{h['start']}", f"{h['line'] + 1}.{h['end']}")
            self._status(hits)
            return hits
        except Exception:
            return []

    def _status(self, hits):
        if not self._status_set:
            return
        cur = self._status_get() if self._status_get else ''
        if hits:
            if cur == '' or cur.startswith(STATUS_PREFIX):
                h = hits[0]
                more = f" 외 {len(hits) - 1}건" if len(hits) > 1 else ''
                self._status_set(f"{STATUS_PREFIX}: '{h['word']}' → '{h['suggest']}' ?{more}   (빨간 글씨를 오른쪽 단추로 누르면 고치기·등록)")
        elif cur.startswith(STATUS_PREFIX):
            self._status_set('')

    def _menu(self, ev, widget):
        """빨간 글씨를 오른쪽 단추로 눌렀을 때: [○○로 고치기] [맞는 말로 등록]"""
        import tkinter as tk
        try:
            idx = widget.index(f"@{ev.x},{ev.y}")
            ranges = widget.tag_ranges(TAG)
            found = None
            for k in range(0, len(ranges), 2):
                s, e = str(ranges[k]), str(ranges[k + 1])
                if widget.compare(s, '<=', idx) and widget.compare(idx, '<', e):
                    found = (s, e)
                    break
            if not found:
                return None
            s, e = found
            word = widget.get(s, e)
            sg = self.suggest(word)
            menu = tk.Menu(widget, tearoff=0)
            if sg:
                menu.add_command(label=f"'{word}' → '{sg[0]}' 로 고치기", command=lambda: self._replace(widget, s, e, sg[0]))
            menu.add_command(label=f"'{word}' 은(는) 맞는 말 (사전에 등록)", command=lambda: self._approve_and_refresh(widget, word))
            menu.tk_popup(ev.x_root, ev.y_root)
            return 'break'
        except Exception:
            return None

    def _replace(self, widget, s, e, new):
        widget.delete(s, e)
        widget.insert(s, new)
        try:
            widget.event_generate('<KeyRelease>')               # 칸 폭·줄 수 검사 등 원래 입력 처리가 한 번 더 돌게 한다
        except Exception:
            pass
        self.refresh(widget)

    def _approve_and_refresh(self, widget, word):
        self.approve(word)
        self.refresh(widget)

# BEGIN JOURNAL_JAMO_GUARD_V1
# 완성되지 않은 한글 자모(ㅇ·ㄱ·ㅏ 같은 낱자)가 1개라도 섞여 있으면 오타 의심으로 표시한다. 예) ㅇ이, 이문ㄷ, ㅇㅇ
# IME 조합 중에는 기존 검사 지연(약 0.5초)이 적용된다.
import re as _jamo_re
_JOURNAL_JAMO_RUN = _jamo_re.compile(r'[\u1100-\u11FF\u3131-\u318E\uA960-\uA97F\uD7B0-\uD7FF]+')
_JOURNAL_JAMO_TOKEN = _jamo_re.compile(r'[가-힣\u1100-\u11FF\u3131-\u318E\uA960-\uA97F\uD7B0-\uD7FF]+')
_journal_original_typo_find = TypoChecker.find

def _journal_find_with_jamo(self, text):
    hits = _journal_original_typo_find(self, text)
    for line_no, line in enumerate(str(text).split('\n')):
        for token in _JOURNAL_JAMO_TOKEN.finditer(line):
            if not _JOURNAL_JAMO_RUN.search(token.group()):
                continue
            start, end = token.span()
            hits = [h for h in hits if not (
                h['line'] == line_no and h['start'] < end and h['end'] > start)]
            word = token.group()
            hits.append({'line': line_no, 'start': start, 'end': end,
                         'word': word, 'suggest': '완성되지 않은 한글 자모를 확인하세요'})
    return sorted(hits, key=lambda h: (h['line'], h['start']))

TypoChecker.find = _journal_find_with_jamo
# END JOURNAL_JAMO_GUARD_V1

