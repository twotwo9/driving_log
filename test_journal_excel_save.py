# -*- coding: utf-8 -*-
"""[일지 작성] 저장 시 엑셀 점검 방식 변경 시험

먼저 apply_journal_excel_save.py 로 ui_journal.py 를 고친 뒤 실행한다.
ui_journal.py 에서 고친 부분(도우미 3개와 저장 전 점검)만 꺼내 가짜 입력으로 실행한다. 실제 엑셀을 띄우거나 파일을 저장하지는 않는다.

확인하는 것
 1. 저장할 파일이 아직 없거나, 열려 있지 않거나, 다른 파일이 열려 있을 때는 막지 않는다
 2. 저장할 파일(경로+파일명)이 열려 있으면(다른 프로그램이 쓰기를 막고 있으면) 막고, 어떤 파일인지 알려 준다
 3. 읽기 전용 파일은 그 이유로 알려 준다
 4. 일지 저장용 엑셀(_OwnExcelHolder)은 사용자의 엑셀에 붙지 않는 별도 엑셀 방식으로 띄우고, 띄운 뒤에는 설정(DRY_RUN)을 원래대로 돌려 둔다 (오류가 나도)
 5. 저장 확인창 앞에서 점검하고, 예전의 '엑셀이 켜져 있으면 막는' 점검(_prepare_excel)은 일지 저장에서 빠졌다
"""
import os
import re
import stat
import sys
import tempfile
import types

HERE = os.path.dirname(os.path.abspath(__file__))
for _n in reversed(("config", "data", "core", "ui")):
    _p = os.path.join(HERE, _n)
    if os.path.isdir(_p) and _p not in sys.path:
        sys.path.insert(0, _p)
if HERE not in sys.path:
    sys.path.insert(0, HERE)
SRC = None
for cand in (os.path.join(HERE, "ui_journal.py"), os.path.join(HERE, "ui", "ui_journal.py")):
    if os.path.isfile(cand):
        SRC = cand
        break
if SRC is None:
    print("ui_journal.py 를 찾지 못했습니다. 이 파일을 D:\\DDLApp 폴더에 두세요.")
    sys.exit(2)
text = open(SRC, encoding="utf-8").read().replace("\r\n", "\n")
if "def _save_blocker" not in text:
    print("먼저 apply_journal_excel_save.py 를 실행해 ui_journal.py 를 고치세요.")
    sys.exit(2)

import settings
import fillup_io

a = text.index("# ---- 일지 저장 때의 엑셀 처리")
b = text.index("\ndef ask_journal(parent=None):")
ns = {"os": os, "settings": settings, "fillup_io": fillup_io}
exec(text[a:b], ns)
_save_blocker, _blocked_text, _OwnExcelHolder = ns["_save_blocker"], ns["_blocked_text"], ns["_OwnExcelHolder"]

FAILS = []


def check(name, cond, detail=""):
    print(("OK   " if cond else "FAIL ") + name + ("" if cond else f"  <- {detail}"))
    if not cond:
        FAILS.append(name)


tmp = tempfile.mkdtemp()
real_open = open


def mkfile(name):
    p = os.path.join(tmp, name)
    real_open(p, "wb").write(b"x")
    return p


def with_open_error(winerror):
    """open() 이 윈도우의 '다른 프로그램이 사용 중'(32) 등 오류를 내는 것처럼 보이게 한 도우미 실행 환경"""
    def fake_open(path, mode="r", *a, **k):
        e = PermissionError(13, "사용 중")
        e.winerror = winerror
        raise e
    n2 = dict(ns)
    n2["open"] = fake_open
    exec(text[a:b], n2)
    return n2["_save_blocker"]


# 1 막지 않는 경우 ----------------------------------------------------------------------------
check("저장할 파일이 아직 없으면(새 일지) 막지 않는다", _save_blocker(os.path.join(tmp, "없는파일.xlsx")) is None)
p_ok = mkfile("2026-11-10 일지.xlsx")
check("저장할 파일이 있어도 다른 프로그램이 열어 두지 않았으면 막지 않는다", _save_blocker(p_ok) is None)
p_other = mkfile("다른파일.xlsx")
check("(다른 파일이 열려 있어도) 이 파일은 막지 않는다 - 경로와 파일명이 같은 파일만 본다", _save_blocker(p_ok) is None and _save_blocker(p_other) is None)

# 2 막는 경우 -----------------------------------------------------------------------------------
check("저장할 파일을 다른 프로그램(엑셀)이 열어 두고 있으면(사용 중 오류 32) 막는다", with_open_error(32)(p_ok) == "open")
check("(오류 33: 파일 일부 잠김)도 막는다", with_open_error(33)(p_ok) == "open")
check("파일이 없으면 사용 중 오류가 나는 상황이어도 막지 않는다 (새로 만드는 파일)", with_open_error(32)(os.path.join(tmp, "없는.xlsx")) is None)
txt = _blocked_text([(p_ok, "open")])
check("안내 문구에 파일 경로, 닫으라는 안내, 다른 엑셀 파일은 상관없다는 말이 나온다", p_ok in txt and "닫은 뒤" in txt and "다른 엑셀 파일이 열려 있는 것은 상관없습니다" in txt, txt)

# 3 읽기 전용 -----------------------------------------------------------------------------------
p_ro = mkfile("읽기전용.xlsx")
os.chmod(p_ro, stat.S_IREAD)
if os.access(p_ro, os.W_OK):
    print("OK   (이 시험 환경은 읽기 전용을 막지 못하므로 읽기 전용 시험은 건너뜀)")
else:
    check("읽기 전용 파일은 읽기 전용이라고 알려 준다", _save_blocker(p_ro) == "readonly", _save_blocker(p_ro))
os.chmod(p_ro, stat.S_IREAD | stat.S_IWRITE)
check("읽기 전용 안내 문구", "읽기 전용" in _blocked_text([(p_ro, "readonly")]) and p_ro in _blocked_text([(p_ro, "readonly")]))

# 4 별도 엑셀 ---------------------------------------------------------------------------------------
seen = []


class FakeSession:
    def __enter__(self):
        seen.append(settings.DRY_RUN)
        self.app = "엑셀"
        return self

    def __exit__(self, *a):
        return False


fake_excel_io = types.ModuleType("excel_io")
fake_excel_io.ExcelSession = FakeSession
sys.modules["excel_io"] = fake_excel_io
settings.DRY_RUN = False
h = _OwnExcelHolder()
app = h.app
check("엑셀을 처음 띄울 때는 별도 엑셀 방식(DRY_RUN 분기)으로 띄운다", seen == [True] and app == "엑셀", seen)
check("띄운 뒤 설정(DRY_RUN)은 원래대로(False) 돌려 둔다", settings.DRY_RUN is False)
check("엑셀을 한 번 띄운 뒤에는 같은 엑셀을 다시 쓴다 (또 띄우지 않는다)", h.app == "엑셀" and seen == [True] and h.alive)
h.close()
check("close() 뒤에는 alive 가 False", not h.alive)


class BoomSession:
    def __enter__(self):
        seen.append(settings.DRY_RUN)
        raise RuntimeError("pywin32 없음")


fake_excel_io.ExcelSession = BoomSession
settings.DRY_RUN = False
h2 = _OwnExcelHolder()
try:
    h2.app
    raised = False
except fillup_io.FillupError:
    raised = True
check("엑셀을 못 띄워 오류가 나도 설정(DRY_RUN)은 원래대로 돌아오고, 오류는 FillupError 로 전달된다", raised and settings.DRY_RUN is False and seen[-1] is True, (raised, settings.DRY_RUN, seen))
settings.DRY_RUN = True
fake_excel_io.ExcelSession = FakeSession
h3 = _OwnExcelHolder()
h3.app
check("원래 DRY_RUN=True 였어도 그대로 True 로 돌려 둔다", settings.DRY_RUN is True)
settings.DRY_RUN = False

# 5 저장 전 점검 위치 -----------------------------------------------------------------------------------
m = re.search(r"    def on_save\(_ev=None\):\n(.*?)\n    btn_cal\.config", text, re.S)
body = m.group(1)
i_gate, i_confirm = body.index("blocked = [(f['target_path']"), body.index("이대로 저장할까요?")
check("저장할 파일 점검은 '이대로 저장할까요?' 확인창보다 앞에 있다", i_gate < i_confirm)
check("일지 저장에서 예전의 _prepare_excel(엑셀이 켜져 있으면 막기) 호출은 빠졌다", "_prepare_excel(dlg)" not in body)
gate = re.search(r"(        blocked = \[\(f\['target_path'\].*?parent=dlg\); return\n)", body, re.S).group(1)


def run_gate(files, blockers):
    shown = []
    msgbox = types.SimpleNamespace(showwarning=lambda *a, **k: shown.append(a))
    env = {"plan": {"files": [{"target_path": f} for f in files]}, "messagebox": msgbox, "dlg": None,
           "_save_blocker": lambda p: blockers.get(p), "_blocked_text": _blocked_text}
    src = "def f():\n" + gate + "        return 'continue'\n"
    exec(src, env)
    return env["f"](), shown


r, shown = run_gate(["a.xlsx", "b.xlsx"], {})
check("저장할 파일이 모두 막히지 않았으면 점검을 통과해 계속 저장한다", r == "continue" and not shown)
r, shown = run_gate(["a.xlsx", "b.xlsx"], {"b.xlsx": "open"})
check("여러 장 중 한 파일이라도 열려 있으면 저장하지 않고(계속하지 않고) 그 파일을 알려 준다", r is None and len(shown) == 1 and "b.xlsx" in shown[0][1] and "a.xlsx" not in shown[0][1], (r, shown))

print()
if FAILS:
    print(f"실패 {len(FAILS)}건: " + ", ".join(FAILS))
    sys.exit(1)
print("모두 통과")
