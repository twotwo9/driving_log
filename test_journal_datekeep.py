# -*- coding: utf-8 -*-
"""[일지 작성] 날짜 변경 시 입력 내용 보호 시험 (v2)

먼저 apply_journal_datekeep.py 로 ui_journal.py 를 고친 뒤 실행한다.
이 시험은 ui_journal.py 에서 고친 부분(apply_date_change 와 입력 비교 함수)만 꺼내 가짜 입력 칸·가짜 확인창으로 실행한다.
(일지 파일 읽기/저장, 실제 화면 배치와 결합은 확인하지 못한다)

확인하는 것
 1. 저장하지 않은 입력이 있을 때 날짜를 바꾸면 한 번만 묻는다 (확인창이 떠 있는 동안 포커스 이동 등으로 또 묻지 않음)
 2. [예]: 행·시간·차량/승차자/운전원 칸을 그대로 두고 날짜만 바뀐다. 저장 전이므로 날짜를 또 바꾸면 다시 묻는다
 3. [아니오]: 예전처럼 지우고 새 날짜 내용을 불러온다.  [취소]: 날짜(와 차량)를 원래대로 되돌리고 아무것도 지우지 않는다
 4. 묻지 않는 경우: 행이 모두 비어 있음 / 저장했거나 불러온 뒤 손대지 않음 / 날짜가 그대로
 5. (v2) 일지 파일이 없어 기준 일지를 못 찾은 상태(차량번호만 고르고 내용 입력)에서도 똑같이 묻는다
 6. (v2) 그 상태에서 같은 날짜를 다시 확인하는 것뿐이면(날짜 칸 포커스 이동 등) 입력을 지우지 않는다
"""
import os
import re
import sys
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = None
for cand in (os.path.join(HERE, "ui_journal.py"), os.path.join(HERE, "ui", "ui_journal.py")):
    if os.path.isfile(cand):
        SRC = cand
        break
if SRC is None:
    print("ui_journal.py 를 찾지 못했습니다. 이 파일을 D:\\DDLApp 폴더(ui_journal.py 가 있거나 ui 폴더가 있는 곳)에 두세요.")
    sys.exit(2)
text = open(SRC, encoding="utf-8").read().replace("\r\n", "\n")
if "state['shown']" not in text:
    print("먼저 apply_journal_datekeep.py 를 실행해 ui_journal.py 를 고치세요. (v2 가 필요합니다)")
    sys.exit(2)
a = text.index("    def snap():")
b = text.index("\n    date_job = {'id': None}")
block = text[a:b]
ns = {}
exec("def make(cb_car, normalize_date, cur_date, state, all_rows, rows_empty, tget, tset, t_car, t_rider, t_driver, tman, tdef, tk, messagebox, dlg,\n"
     "         set_entry, e_date, status_var, refresh_sources, refresh_time_cells, refresh_preview, pages, n, journal_io, show_page):\n"
     + block + "\n    return apply_date_change, has_unsaved, mark_clean\n", ns)

FAILS = []


def check(name, cond, detail=""):
    print(("OK   " if cond else "FAIL ") + name + ("" if cond else f"  <- {detail}"))
    if not cond:
        FAILS.append(name)


class Box:
    def __init__(self, v=""):
        self.v = v

    def get(self):
        return self.v

    def set(self, v):
        self.v = v


class TkErr(Exception):
    pass


class Env:
    """가짜 일지 작성 창: 입력 칸 + 확인창 + 날짜/차량 칸.  nojournal=True 이면 기준 일지를 못 찾아 state['key'] 가 비는 상태"""

    def __init__(self, nojournal=False):
        self.n = 3
        self.pages = [[("", "")] * self.n]
        self.cb_car, self.e_date = Box("1799"), Box("2026-11-10")
        self.t_car, self.t_rider, self.t_driver = Box("1799"), Box("홍길동"), Box("김운전")
        self.tman, self.tdef = {"dep": None, "arr": None}, {"dep": "08:00", "arr": "18:00"}
        self.nojournal = nojournal
        self.state = {"sources": None, "key": (None if nojournal else ("1799", date(2026, 11, 10))), "loaded": "p", "page": 0, "names": None}
        self.status = Box("")
        self.asked, self.answers, self.calls = [], [], []
        self.reenter = False
        env = self

        class MB:
            def askyesnocancel(self_, title, msg, **k):
                env.asked.append(msg)
                if env.reenter:
                    env.reenter = False
                    env.apply()
                return env.answers.pop(0)

        class TK:
            TclError = TkErr

        def normalize_date():
            m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", self.e_date.get().strip())
            return date(*map(int, m.groups())) if m else None

        def refresh_sources(force=False):
            self.calls.append(("refresh", force))
            car, d = self.cb_car.get(), normalize_date()
            if self.nojournal:                                      # 실제 코드: 폴더/일지를 못 찾으면 state['key'] 를 비우고 False
                self.state["key"] = None
                return False
            if self.state["key"] != (car, d):
                self.state["names"] = None
            self.state["key"] = (car, d)
            if not force:
                self.t_rider.set("앞일지승차자")
                self.t_driver.set("앞일지운전원")
            return True

        self.apply, self.has_unsaved, self.mark_clean = ns["make"](
            self.cb_car, normalize_date, normalize_date, self.state, lambda: [r for pg in self.pages for r in pg],
            lambda: not any(p.strip() or t.strip() for p, t in [r for pg in self.pages for r in pg]),
            lambda t: t.get(), lambda t, s: t.set(s), self.t_car, self.t_rider, self.t_driver, self.tman, self.tdef,
            TK, MB(), None, lambda e, s: e.set(s), self.e_date, self.status, refresh_sources,
            lambda: self.calls.append(("times",)), lambda: self.calls.append(("preview",)),
            self.pages, self.n, type("J", (), {"cfg": staticmethod(lambda k: "08:00" if "DEP" in k else "18:00")}), lambda k: self.calls.append(("show_page", k)))

    def type_rows(self, rows):
        self.pages[:] = [list(rows) + [("", "")] * (self.n - len(rows))]

    def change_date(self, txt):
        self.e_date.set(txt)
        self.apply()


OLD, NEW = "2026-11-10", "2026-11-11"
ROWS = [("업무", "서울시청"), ("업무", "시청 방문")]
BLANK = [("", "")] * 3

# 4 묻지 않는 경우 --------------------------------------------------------------------------
e = Env(); e.mark_clean()
e.change_date(NEW)
check("행이 모두 비어 있으면 묻지 않고 바로 바뀐다", not e.asked and e.state["key"][1] == date(2026, 11, 11) and ("refresh", True) in e.calls, (e.asked, e.calls))
e = Env(); e.type_rows(ROWS); e.mark_clean()
e.change_date(NEW)
check("불러오거나 저장한 뒤 손대지 않은 내용은 묻지 않고 예전처럼 바로 바뀐다", not e.asked and ("refresh", True) in e.calls and e.pages[0] == BLANK, (e.asked, e.calls, e.pages))
e = Env(); e.type_rows(ROWS)
e.change_date(OLD)
check("날짜가 그대로면 아무것도 하지 않는다", not e.asked and not e.calls, (e.asked, e.calls))


def dirty_env(nojournal=False):
    e = Env(nojournal); e.type_rows([("업무", "서울시청")]); e.mark_clean()
    e.type_rows(ROWS)                                       # 불러온 뒤 입력을 더 함
    return e


# 1~3 일지 파일이 있는 경우 ---------------------------------------------------------------------------
e = dirty_env(); e.answers = [True]; e.reenter = True
e.change_date(NEW)
check("손댄 내용이 있으면 날짜를 바꿀 때 한 번만 묻는다 (확인창이 떠 있는 동안 또 호출돼도 다시 묻지 않음)", len(e.asked) == 1, e.asked)
check("확인창에 이전/새 날짜와 [예]/[아니오]/[취소] 설명이 나온다", OLD in e.asked[0] and NEW in e.asked[0] and all(k in e.asked[0] for k in ("[예]", "[아니오]", "[취소]")), e.asked)
check("[예]: 입력한 행이 그대로 남고 날짜가 바뀐다 (지우지 않는 새로고침)", e.pages[0][:2] == ROWS and e.e_date.get() == NEW and ("refresh", False) in e.calls and ("refresh", True) not in e.calls, (e.pages, e.calls))
check("[예]: 차량·승차자·운전원 칸도 입력해 둔 그대로", (e.t_car.get(), e.t_rider.get(), e.t_driver.get()) == ("1799", "홍길동", "김운전"), (e.t_car.get(), e.t_rider.get(), e.t_driver.get()))
check("[예] 뒤에는 저장 전이므로 날짜를 또 바꾸면 다시 묻는다", e.has_unsaved())
e.answers = [False]; e.change_date("2026-11-12")
check("[아니오]: 두 번째로 묻고, 예전처럼 입력을 지우고 새 날짜 내용을 불러온다", len(e.asked) == 2 and e.pages[0] == BLANK and ("refresh", True) in e.calls, (e.asked, e.pages))
check("[아니오] 뒤에는 '불러온 그대로'라서 다시 날짜를 바꿔도 묻지 않는다", not e.has_unsaved())
e = dirty_env(); e.answers = [None]
e.change_date(NEW)
check("[취소]: 날짜가 원래대로, 입력 내용은 그대로, 새로고침도 하지 않는다", e.e_date.get() == OLD and e.pages[0][:2] == ROWS and not e.calls, (e.e_date.get(), e.pages, e.calls))
e.apply()
check("[취소] 뒤 같은 날짜로 다시 호출돼도 또 묻지 않는다", len(e.asked) == 1, e.asked)
e = dirty_env(); e.answers = [True]
e.cb_car.set("4474"); e.t_car.set("1799"); e.apply()
check("차량을 바꿔도 같은 방식으로 묻는다 (차량 변경 문구)", len(e.asked) == 1 and "4474" in e.asked[0] and "1799" in e.asked[0], e.asked)
e = dirty_env(); e.answers = [None]
e.cb_car.set("4474"); e.apply()
check("차량 변경 [취소]: 차량도 원래대로 돌아간다", e.cb_car.get() == "1799" and e.e_date.get() == OLD, (e.cb_car.get(), e.e_date.get()))
e = dirty_env(); e.answers = [True]
e.change_date(NEW); e.mark_clean(); e.change_date("2026-11-12")
check("[예]로 가져온 내용을 저장하면(저장 뒤 기록) 다음 날짜 변경 때는 묻지 않는다", len(e.asked) == 1 and e.pages[0] == BLANK, (e.asked, e.pages))

# 5 6 일지 파일이 없는 경우 (기준 일지를 못 찾아 state['key'] 가 비어 있음) ---------------------------------------
e = Env(nojournal=True); e.mark_clean()                    # 차량번호만 고른 직후
e.type_rows(ROWS)                                          # 내용 입력
e.answers = [True]
e.change_date(NEW)
check("(일지 파일 없음) 내용을 입력한 뒤 날짜를 바꾸면 메시지 없이 지우지 않고 묻는다", len(e.asked) == 1 and OLD in e.asked[0] and NEW in e.asked[0], e.asked)
check("(일지 파일 없음) [예]: 입력한 행이 그대로 남는다", e.pages[0][:2] == ROWS and ("refresh", True) not in e.calls, (e.pages, e.calls))
e.answers = [True]; e.change_date("2026-11-12")
check("(일지 파일 없음) [예] 뒤 날짜를 또 바꾸면 이전 날짜(방금 바꾼 날짜)를 기준으로 다시 묻는다", len(e.asked) == 2 and NEW in e.asked[1] and e.pages[0][:2] == ROWS, e.asked)

e = Env(nojournal=True); e.mark_clean(); e.type_rows(ROWS); e.answers = [False]
e.change_date(NEW)
check("(일지 파일 없음) [아니오]: 지우고 새 날짜로 (사용자가 고른 경우에만)", len(e.asked) == 1 and e.pages[0] == BLANK and ("refresh", True) in e.calls, (e.asked, e.pages))

e = Env(nojournal=True); e.mark_clean(); e.type_rows(ROWS); e.answers = [None]
e.change_date(NEW)
check("(일지 파일 없음) [취소]: 날짜가 원래대로 돌아가고 입력은 그대로", e.e_date.get() == OLD and e.pages[0][:2] == ROWS and not e.calls, (e.e_date.get(), e.pages, e.calls))

e = Env(nojournal=True); e.mark_clean(); e.type_rows(ROWS)
e.change_date(OLD)
check("(일지 파일 없음) 같은 날짜를 다시 확인하는 것뿐이면(포커스 이동 등) 입력을 지우지 않고 묻지도 않는다", not e.asked and e.pages[0][:2] == ROWS and not e.calls, (e.asked, e.pages, e.calls))

e = Env(nojournal=True); e.mark_clean()
e.change_date(OLD)
check("(일지 파일 없음) 입력이 없으면 같은 날짜 확인 때 예전처럼 다시 찾아본다", ("refresh", True) in e.calls and not e.asked, e.calls)

print()
if FAILS:
    print(f"실패 {len(FAILS)}건: " + ", ".join(FAILS))
    sys.exit(1)
print("모두 통과")
