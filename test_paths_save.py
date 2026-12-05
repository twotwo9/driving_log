# -*- coding: utf-8 -*-
"""경로 입력 창 [저장] 단추 시험 (임시 폴더 + 가짜 tkinter, 실제 설정 파일은 건드리지 않음)

확인하는 것
 1. 단추 배치: 왼쪽 [기본 경로 복원] [저장] [확인], 오른쪽 [취소]
 2. [저장]: 경로를 검사하고, '다음에도 계속 사용' 체크와 상관없이 설정 파일에 저장한다. 창은 열려 있다. 안내 문구가 창에 보인다
 3. 오류(없는 파일, 빈 경로, .json 아님)가 있으면 오류창만 띄우고 저장하지 않는다
 4. 코드에 적힌 경로와 같으면 저장된 경로를 지운다 (예전 [확인]의 저장과 같은 규칙)
 5. 저장 뒤 [취소]/닫기 -> 저장한 경로를 돌려준다 (저장된 파일과 실행 중인 값이 어긋나지 않게). 저장 없이 [취소] -> None
 6. [확인]은 예전처럼 동작: 체크하면 저장, 해제하면 이번 실행에만 적용. [저장] 뒤의 [확인]은 안내 문구가 달라진다
실제 화면(단추 위치, 안내 문구 모양)은 이 시험으로 확인하지 못한다.
"""
import os
import shutil
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
for _n in reversed(("config", "data", "core", "ui")):
    _p = os.path.join(HERE, _n)
    if os.path.isdir(_p) and _p not in sys.path:
        sys.path.insert(0, _p)
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import fake_tk_report

tk, mb = fake_tk_report.install()
PACKS = []


class _RecButton(tk.Button):
    def pack(self, **kw):
        PACKS.append((self.kw.get("text"), kw.get("side", "top")))


tk.Button = _RecButton
import settings
import storage
import ui_paths

FAILS = []


def check(name, cond, detail=""):
    print(("OK   " if cond else "FAIL ") + name + ("" if cond else f"  <- {detail}"))
    if not cond:
        FAILS.append(name)


tmp = tempfile.mkdtemp()
CODE = os.path.join(tmp, "code")
os.makedirs(CODE)
settings._CODE_PATHS = {"mileage_file": os.path.join(CODE, "m.xlsx"), "distance_table": os.path.join(CODE, "d.xlsx"),
                        "log_file": os.path.join(CODE, "log.json"), "TARGET_BASE_DIR": os.path.join(CODE, "일지")}
ui_paths._PATH_DEFAULTS = settings._CODE_PATHS
settings.PATH_CONFIG_FILE = os.path.join(CODE, settings.PATH_CONFIG_NAME)
WORK = os.path.join(tmp, "work")
os.makedirs(os.path.join(WORK, "일지"))
for fn in ("m.xlsx", "d.xlsx"):
    open(os.path.join(WORK, fn), "wb").write(b"x")
WORK_PATHS = {"mileage_file": os.path.join(WORK, "m.xlsx"), "distance_table": os.path.join(WORK, "d.xlsx"),
              "log_file": os.path.join(CODE, "log.json"), "TARGET_BASE_DIR": os.path.join(WORK, "일지")}


def reset(paths=None):
    for f in os.listdir(CODE):
        p = os.path.join(CODE, f)
        if os.path.isfile(p):
            os.remove(p)
    for k in ("mileage_file", "distance_table", "log_file"):
        settings.FILES[k] = (paths or WORK_PATHS)[k]
    settings.TARGET_BASE_DIR = (paths or WORK_PATHS)["TARGET_BASE_DIR"]
    del ui_paths._PATH_SAVE_MSG[:]


def find(widget, cls, text=None):
    out = []
    for w in fake_tk_report.walk(widget):
        name = "Button" if isinstance(w, _RecButton) else w.__class__.__name__
        if w.destroyed or name != cls:
            continue
        if text is None or w.kw.get("text") == text:
            out.append(w)
    return out


HOOK = {}


class Parent(tk.Tk):
    def wait_window(self, w=None):
        HOOK["fn"](self.children[-1])


def run(fn, paths=None):
    reset(paths)
    HOOK["fn"] = fn
    del PACKS[:]
    mb.log.clear()
    return ui_paths.ask_paths(Parent())


def press(dlg, label):
    b = find(dlg, "Button", label)
    assert b, f"단추 없음: {label}"
    b[0].command()


def entries(dlg):
    """경로 칸 4개를 PATH_SPECS 순서대로"""
    return {k: e for (k, *_), e in zip(ui_paths.PATH_SPECS, find(dlg, "Entry"))}


def status_text(dlg):
    for w in fake_tk_report.walk(dlg):
        v = w.kw.get("textvariable") if hasattr(w, "kw") else None
        if v is not None and w.__class__.__name__ == "Label" and v.get() and "경로" in str(v.get()):
            return v.get()
    return ""


def saved_cfg():
    return storage._read_config()


# 1 단추 배치
seen = {}


def h_layout(dlg):
    seen["packs"] = list(PACKS)
    press(dlg, "취소")


run(h_layout)
left = [t for t, s in seen["packs"] if s == "left"]
right = [t for t, s in seen["packs"] if s == "right"]
check("왼쪽 단추: [기본 경로 복원] [저장] [확인]", left == ["기본 경로 복원", "저장", "확인"], seen["packs"])
check("오른쪽 단추: [취소]", right == ["취소"], seen["packs"])

# 2 저장
res_box = {}


def h_save(dlg):
    press(dlg, "저장")
    res_box["destroyed_after_save"] = dlg.destroyed
    res_box["cfg"] = dict(saved_cfg())
    res_box["msg"] = list(ui_paths._PATH_SAVE_MSG)
    res_box["status"] = status_text(dlg)
    press(dlg, "취소")


res = run(h_save)
check("[저장]: 설정 파일에 경로가 저장된다", all(res_box["cfg"].get(k) == os.path.normpath(v) for k, v in WORK_PATHS.items() if k != "log_file") and "mileage_file" in res_box["cfg"], res_box["cfg"])
check("[저장]: 창은 닫히지 않는다", res_box["destroyed_after_save"] is False)
check("[저장]: 안내 문구가 창에 보인다", "다음 실행부터" in res_box["status"], res_box["status"])
check("[저장]: 저장 결과 문구를 기억한다 (메인 화면 안내용)", res_box["msg"] and "다음 실행부터" in res_box["msg"][0], res_box["msg"])
check("[저장] 뒤 [취소]: 저장한 경로를 돌려준다", res == {k: os.path.normpath(v) for k, v in WORK_PATHS.items()}, res)


def h_save_unchecked(dlg):
    for w in find(dlg, "Checkbutton"):
        w.kw["variable"].set(False)
    press(dlg, "저장")
    res_box["cfg2"] = dict(saved_cfg())
    press(dlg, "취소")


run(h_save_unchecked)
check("[저장]은 '다음에도 계속 사용' 체크를 해제해도 저장한다", "mileage_file" in res_box["cfg2"], res_box["cfg2"])

# 3 오류
def h_err(missing):
    def h(dlg):
        entries(dlg)["mileage_file"].set(missing)
        press(dlg, "저장")
        res_box["cfg3"] = dict(saved_cfg())
        res_box["err"] = [n for n, a, k in mb.log if n == "showerror"]
        press(dlg, "취소")
    return h


for label, val in (("없는 파일", os.path.join(WORK, "없음.xlsx")), ("빈 경로", "")):
    res = run(h_err(val))
    check(f"오류({label}): 오류창만 띄우고 저장하지 않는다", res_box["err"] and res_box["cfg3"] == {}, (res_box["err"], res_box["cfg3"]))
    check(f"오류({label}): 저장 없이 [취소]하면 None", res is None, res)


def h_notjson(dlg):
    entries(dlg)["log_file"].set(os.path.join(WORK, "log.txt"))
    press(dlg, "저장")
    res_box["cfg4"] = dict(saved_cfg())
    res_box["err4"] = [n for n, a, k in mb.log if n == "showerror"]
    press(dlg, "취소")


run(h_notjson)
check("오류(.json 아님): 저장하지 않는다", res_box["err4"] and res_box["cfg4"] == {}, res_box)

# 4 코드 경로와 같으면 저장된 경로를 지운다
def h_same(dlg):
    press(dlg, "저장")                                           # 먼저 작업 경로 저장
    for k, v in settings._CODE_PATHS.items():
        os.makedirs(os.path.dirname(v) or ".", exist_ok=True)
    for k in ("mileage_file", "distance_table"):
        open(settings._CODE_PATHS[k], "wb").write(b"x")
    os.makedirs(settings._CODE_PATHS["TARGET_BASE_DIR"], exist_ok=True)
    for k, e in entries(dlg).items():
        e.set(settings._CODE_PATHS[k])
    press(dlg, "저장")
    res_box["cfg5"] = dict(saved_cfg())
    res_box["msg5"] = list(ui_paths._PATH_SAVE_MSG)
    press(dlg, "취소")


run(h_same)
check("코드 경로와 같으면 저장된 경로를 지운다", res_box["cfg5"] == {} and "삭제" in res_box["msg5"][0], res_box)

# 5 저장 뒤 편집하고 취소 -> 저장한 경로
other = os.path.join(WORK, "m2.xlsx")
open(other, "wb").write(b"x")


def h_edit_cancel(dlg):
    press(dlg, "저장")
    entries(dlg)["mileage_file"].set(other)
    press(dlg, "취소")


res = run(h_edit_cancel)
check("[저장] 뒤 고쳐 쓰고 [취소]: 저장한 경로(고치기 전)를 돌려준다", res and res["mileage_file"] == os.path.normpath(WORK_PATHS["mileage_file"]), res)
res = run(lambda dlg: press(dlg, "취소"))
check("저장 없이 [취소]: None (예전과 같음)", res is None, res)

# 6 확인
def h_ok(dlg):
    press(dlg, "확인")


res = run(h_ok)
check("[확인] (체크 유지): 경로를 돌려주고 저장한다", res and "mileage_file" in saved_cfg() and "다음 실행부터" in ui_paths._PATH_SAVE_MSG[0], (res, saved_cfg(), ui_paths._PATH_SAVE_MSG))


def h_ok_unchecked(dlg):
    for w in find(dlg, "Checkbutton"):
        w.kw["variable"].set(False)
    press(dlg, "확인")


res = run(h_ok_unchecked)
check("[확인] (체크 해제): 저장하지 않고 이번 실행에만", res and saved_cfg() == {} and ui_paths._PATH_SAVE_MSG == ["이번 실행에만 적용됩니다."], (res, saved_cfg(), ui_paths._PATH_SAVE_MSG))


def h_save_then_ok_same(dlg):
    for w in find(dlg, "Checkbutton"):
        w.kw["variable"].set(False)
    press(dlg, "저장")
    press(dlg, "확인")


res = run(h_save_then_ok_same)
check("[저장] 뒤 같은 경로로 [확인](체크 해제): 저장한 경로 그대로 적용한다는 안내", res and "그대로 적용" in ui_paths._PATH_SAVE_MSG[0] and "mileage_file" in saved_cfg(), (res, ui_paths._PATH_SAVE_MSG))


def h_save_then_ok_diff(dlg):
    for w in find(dlg, "Checkbutton"):
        w.kw["variable"].set(False)
    press(dlg, "저장")
    entries(dlg)["mileage_file"].set(other)
    press(dlg, "확인")


res = run(h_save_then_ok_diff)
check("[저장] 뒤 다른 경로로 [확인](체크 해제): 다른 경로는 이번 실행에만", res and res["mileage_file"] == os.path.normpath(other) and "이번 실행에만" in ui_paths._PATH_SAVE_MSG[0]
      and saved_cfg().get("mileage_file") == os.path.normpath(WORK_PATHS["mileage_file"]), (res, ui_paths._PATH_SAVE_MSG, saved_cfg()))

print()
if FAILS:
    print(f"실패 {len(FAILS)}건: " + ", ".join(FAILS))
    sys.exit(1)
print("모두 통과")
