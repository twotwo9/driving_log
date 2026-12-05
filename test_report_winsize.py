# -*- coding: utf-8 -*-
"""통합 출력 창 [설정] > [확인] 창 크기 저장 시험 (가짜 tkinter, 실제 설정 파일은 건드리지 않음)
확인하는 것: 창 크기를 바꾸고 [확인] -> 경고 없이 저장 안내 / 창을 닫았다 다시 열면 그 크기 / 설정 저장 함수가 win_size 를 버려도 유지 /
설정 파일에 쓰지 못하거나 쓴 값이 다시 읽히지 않으면 '저장했습니다'가 아니라 이유와 함께 경고(판 표시 포함)
"""
import json, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
for _n in reversed(("config", "data", "core", "ui")):
    _p = os.path.join(HERE, _n)
    if os.path.isdir(_p) and _p not in sys.path:
        sys.path.insert(0, _p)
if HERE not in sys.path:
    sys.path.insert(0, HERE)
import fake_tk_report

tk, mb = fake_tk_report.install()
import settings, storage
import logsheet_config as C

FAILS = []


def check(name, cond, detail=""):
    print(("OK   " if cond else "FAIL ") + name + ("" if cond else f"  <- {detail}"))
    if not cond:
        FAILS.append(name)


STORE, CFG = {}, {}
FLAGS = {"strip": False, "cfgfail": False, "ignore_write": False}


def fake_save(data):
    STORE.clear()
    STORE.update(json.loads(json.dumps(data)))
    if FLAGS["strip"]:
        STORE.pop("win_size", None)
    return "저장함"


def fake_write_config(cfg):
    if FLAGS["cfgfail"]:
        raise OSError("쓰기 권한이 없습니다")
    if FLAGS["ignore_write"]:
        return
    CFG.clear()
    CFG.update(json.loads(json.dumps(cfg)))


storage._load_report = lambda: dict(STORE)
storage._save_report = fake_save
storage._read_config = lambda: json.loads(json.dumps(CFG))
storage._write_config = fake_write_config
import ui_report
import ui_report_settings as RS

root = tk.Tk()


def new_dialog():
    d = ui_report.ReportDialog(root, ["1799", "4474"])
    del mb.log[:]
    return d


def walk_find(w, cls, pred=None):
    return [x for x in fake_tk_report.walk(w) if not x.destroyed and x.__class__.__name__.lstrip("_Rec") in (cls, cls.lstrip("_Rec")) and (pred is None or pred(x))]


def var_of(w):
    return w.kw.get("textvariable") or w.kw.get("variable")


def open_settings(d):
    d._set_win = None
    d.open_settings()
    return d._set_win


def press(win, label):
    walk_find(win, "Button", lambda w: w.kw.get("text") == label)[0].command()


def size_boxes(win, d):
    w, h = d.win_size
    cw = [x for x in walk_find(win, "Combobox") if var_of(x).get() == str(w) and "1900" not in x.kw.get("values", [])][0]
    ch = [x for x in walk_find(win, "Combobox") if var_of(x).get() == str(h) and x is not cw][0]
    return cw, ch


def popups(kind):
    return [(n, a) for n, a, k in mb.log if n == kind]


def confirm_with(w, h):
    d = new_dialog()
    win = open_settings(d)
    cw, ch = size_boxes(win, d)
    var_of(cw).set(str(w)); var_of(ch).set(str(h))
    press(win, "확인")
    return d


d = confirm_with(1300, 1000)
check("창 크기를 바꾸고 [확인]하면 경고 없이 '설정을 저장했습니다' 안내가 나온다", len(popups("showinfo")) == 1 and not popups("showwarning"), mb.log)
check("설정 파일의 별도 항목에 저장된다", CFG.get("_report_win_size") == [1300, 1000], CFG)
d2 = new_dialog()
check("창을 닫았다 다시 열면 저장한 크기", d2.win_size == [1300, 1000], d2.win_size)

FLAGS["strip"] = True
confirm_with(1400, 950)
FLAGS["strip"] = False
check("설정 저장 함수(_save_report)가 win_size 를 버려도 경고 없이 저장된다", len(popups("showinfo")) == 1 and not popups("showwarning") and CFG.get("_report_win_size") == [1400, 950], (mb.log, CFG))
check("그래도 다시 열면 저장한 크기", new_dialog().win_size == [1400, 950])

FLAGS["cfgfail"] = True
confirm_with(1500, 900)
FLAGS["cfgfail"] = False
w = popups("showwarning")
check("설정 파일에 쓰지 못하면 경고창에 win_size, 오류 이유(OSError: 쓰기 권한이 없습니다), 판 표시가 나온다",
      len(w) == 1 and "win_size" in w[0][1][1] and "OSError" in w[0][1][1] and "쓰기 권한이 없습니다" in w[0][1][1] and "v5" in w[0][1][1] and not popups("showinfo"), mb.log)

FLAGS["ignore_write"] = True
confirm_with(1600, 1000)
FLAGS["ignore_write"] = False
w = popups("showwarning")
check("오류 없이 끝났지만 다시 읽으니 값이 없으면 그 사실을 이유로 알린다", len(w) == 1 and "다시 읽으니 값이 없습니다" in w[0][1][1], mb.log)

print()
if FAILS:
    print(f"실패 {len(FAILS)}건: " + ", ".join(FAILS))
    sys.exit(1)
print("모두 통과")
