# -*- coding: utf-8 -*-
"""메인 화면 [처리 차량] 선택 창 시험 (가짜 tkinter, 화면 없음): [전체 선택] 한 개로 선택/해제, [새로고침]

확인하는 것
 1. _read_mileage_cars: 실제 engine.parse_mileage_data 로 운행거리 엑셀의 차량을 정렬해서 읽는다 / 파일이 없으면 ([], 이유)
 2. 단추 배치: 왼쪽 [전체 선택] [확인], 오른쪽 끝부터 [새로고침] -> [취소] (화면에서는 [취소] 오른쪽 옆이 [새로고침]). [전체 해제] 단추는 없다
 3. [전체 선택]: 누를 때마다 전체 선택 <-> 전체 해제 (일부만 체크된 상태에서는 전체 선택)
 4. 새로고침: 체크 칸이 새 목록으로 바뀌고 체크한 상태는 유지된다
    - 새 차량은 '지금 전부 체크한 상태'일 때만 체크된다 / 빠진 차량은 사라진다
 5. 새로고침하면 메인 화면의 차량 목록(valid_cars, 같은 객체)과 선택기의 목록이 함께 바뀐다
 6. 읽지 못하면 경고만 하고 목록은 그대로 둔다
 7. [확인]: 전부 체크 = '전체', 일부 = 그 차량들 / [취소]: 값이 바뀌지 않는다
 8. 목록이 비어 있으면 열 때 한 번 읽어 본다 (읽으면 창이 열리고, 못 읽으면 예전 안내창)
실제 화면(단추 위치, 창 크기)은 이 시험으로 확인하지 못한다.
"""
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
for _n in reversed(("config", "data", "core", "ui")):
    _p = os.path.join(HERE, _n)
    if os.path.isdir(_p) and _p not in sys.path:
        sys.path.insert(0, _p)
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import openpyxl
import fake_tk_report

tk, mb = fake_tk_report.install()
PACKS = []                                   # 단추를 놓은 순서와 쪽 (pack 의 side)


class _RecButton(tk.Button):
    def pack(self, **kw):
        PACKS.append((self.kw.get("text"), kw.get("side", "top")))


tk.Button = _RecButton
import settings
import widgets

FAILS = []


def check(name, cond, detail=""):
    print(("OK   " if cond else "FAIL ") + name + ("" if cond else f"  <- {detail}"))
    if not cond:
        FAILS.append(name)


def make_mileage(path, cars):
    row_car = int(getattr(settings, "MILEAGE_CAR_ROW", 3))
    row_data = int(getattr(settings, "MILEAGE_FIRST_DATA_ROW", 5))
    col_date = int(getattr(settings, "MILEAGE_DATE_COL", 1))
    col_first = int(getattr(settings, "MILEAGE_FIRST_CAR_COL", 2))
    step = int(getattr(settings, "MILEAGE_COL_STEP", 2))
    wb = openpyxl.Workbook()
    ws = wb.active
    for i, car in enumerate(cars):
        c = col_first + i * step
        ws.cell(row=1, column=c, value=f"차{car}")
        ws.cell(row=row_car, column=c, value=car)
        ws.cell(row=row_car, column=c + 1, value=60)
        for k, (d, odo) in enumerate((("2026-10-01", 1000), ("2026-10-05", 1100), ("2026-10-09", 1210))):
            ws.cell(row=row_data + k, column=col_date, value=d)
            ws.cell(row=row_data + k, column=c, value=odo + i)
    wb.save(path)


def find(widget, cls_name, text=None):
    out = []
    for w in fake_tk_report.walk(widget):
        name = "Button" if isinstance(w, _RecButton) else w.__class__.__name__
        if w.destroyed or name != cls_name:
            continue
        if text is None or w.kw.get("text") == text:
            out.append(w)
    return out


def open_picker(cars, text="", reload=None):
    root = tk.Tk()
    shared = list(cars)
    p = widgets._CarPicker(tk, root, shared, reload=reload)
    p.set(text)
    del PACKS[:]                       # 선택기 자신의 [차량 선택 ▼] 단추는 빼고, 선택 창의 단추만 기록한다
    p.open()
    top = root.children[-1]            # open() 이 만든 선택 창
    return p, shared, root, top


def checks(top):
    return {c.kw["text"]: c.kw["variable"] for c in find(top, "Checkbutton")}


def press(top, label):
    btns = find(top, "Button", label)
    assert btns, f"단추 없음: {label}"
    btns[0].command()


# 1
tmp = tempfile.mkdtemp()
xl = os.path.join(tmp, "mileage.xlsx")
settings.FILES["mileage_file"] = xl
make_mileage(xl, ["4474", "1799", "5555"])
cars, err = widgets._read_mileage_cars()
check("엑셀의 차량을 정렬해서 읽는다", cars == ["1799", "4474", "5555"] and err == "", f"{cars} {err!r}")
os.rename(xl, xl + ".bak")
cars, err = widgets._read_mileage_cars()
check("파일이 없으면 ([], 이유)", cars == [] and bool(err), f"{cars} {err!r}")
os.rename(xl + ".bak", xl)

# 2
feed = {"v": (["1799", "4474"], "")}
p, shared, root, top = open_picker(["1799", "4474"], "1799", reload=lambda: feed["v"])
check("선택 창에 [새로고침] 단추가 있다", len(find(top, "Button", "새로고침")) == 1)
check("[전체 해제] 단추는 없다", len(find(top, "Button", "전체 해제")) == 0)
check("왼쪽: [전체 선택] [확인]", [t for t, s in PACKS if s == "left"] == ["전체 선택", "확인"], PACKS)
check("오른쪽 끝부터 [새로고침] -> [취소] (화면에서 [취소] 오른쪽 옆이 [새로고침])",
      [t for t, s in PACKS if s == "right"] == ["새로고침", "취소"], PACKS)
check("처음 체크 상태 = 현재 선택", {c: v.get() for c, v in checks(top).items()} == {"1799": True, "4474": False})

# 3 [전체 선택] 토글
p3, _s, _r, top3 = open_picker(["1799", "4474"], "1799", reload=lambda: (["1799", "4474"], ""))
press(top3, "전체 선택")
check("[전체 선택] 1번째: 일부만 체크였으면 전체 선택", all(v.get() for v in checks(top3).values()))
press(top3, "전체 선택")
check("[전체 선택] 2번째: 전체 해제", not any(v.get() for v in checks(top3).values()))
press(top3, "전체 선택")
check("[전체 선택] 3번째: 다시 전체 선택", all(v.get() for v in checks(top3).values()))
checks(top3)["4474"].set(False)
press(top3, "전체 선택")
check("한 대만 해제한 뒤 누르면 전체 선택", all(v.get() for v in checks(top3).values()))
press(top3, "확인")
check("전체 선택 후 [확인] = '전체'", p3.get() == "전체", p3.get())
p3, _s, _r, top3 = open_picker(["1799", "4474"], "", reload=lambda: (["1799", "4474"], ""))
press(top3, "전체 선택")
press(top3, "전체 선택")
press(top3, "확인")
check("전체 해제 후 [확인] = 비움", p3.get() == "", repr(p3.get()))

# 4, 5
p, shared, root, top = open_picker(["1799", "4474"], "1799", reload=lambda: feed["v"])
feed["v"] = (["1799", "4474", "5555"], "")
press(top, "새로고침")
st = {c: v.get() for c, v in checks(top).items()}
check("새로고침: 새 차량이 추가되고 기존 체크 유지(일부만 체크였으면 새 차량은 해제)", st == {"1799": True, "4474": False, "5555": False}, st)
check("새로고침: 선택기 목록이 바뀐다", p.cars == ["1799", "4474", "5555"], p.cars)
check("새로고침: 메인의 차량 목록(같은 객체)도 바뀐다", shared == ["1799", "4474", "5555"], shared)
feed["v"] = (["1799", "5555"], "")
press(top, "새로고침")
st = {c: v.get() for c, v in checks(top).items()}
check("새로고침: 빠진 차량은 사라진다", st == {"1799": True, "5555": False}, st)
check("새로고침: 메인 목록도 줄어든다", shared == ["1799", "5555"], shared)
press(top, "전체 선택")
check("새로고침 뒤에도 [전체 선택]이 새 목록 기준으로 동작", all(v.get() for v in checks(top).values()) and len(checks(top)) == 2)

p, shared, root, top = open_picker(["1799", "4474"], "전체", reload=lambda: feed["v"])
feed["v"] = (["1799", "4474", "6000"], "")
press(top, "새로고침")
st = {c: v.get() for c, v in checks(top).items()}
check("전부 체크한 상태면 새 차량도 체크", st == {"1799": True, "4474": True, "6000": True}, st)
press(top, "확인")
check("[확인]: 전부 체크 = '전체'", p.get() == "전체", p.get())

# 6
p, shared, root, top = open_picker(["1799", "4474"], "1799", reload=lambda: ([], "파일 없음"))
mb.log.clear()
press(top, "새로고침")
check("읽지 못하면 경고하고 목록 유지", any(n == "showwarning" for n, a, k in mb.log) and p.cars == ["1799", "4474"] and shared == ["1799", "4474"], (mb.log, p.cars))
check("읽지 못해도 체크 칸은 그대로", set(checks(top)) == {"1799", "4474"})

# 7
p, shared, root, top = open_picker(["1799", "4474", "5555"], "", reload=lambda: (["1799", "4474", "5555"], ""))
checks(top)["4474"].set(True)
checks(top)["5555"].set(True)
press(top, "확인")
check("[확인]: 일부 = 그 차량들", p.get() == "4474, 5555", p.get())
p, shared, root, top = open_picker(["1799", "4474"], "1799", reload=lambda: (["1799", "4474"], ""))
checks(top)["4474"].set(True)
press(top, "취소")
check("[취소]: 값이 바뀌지 않는다", p.get() == "1799", p.get())

# 8
root = tk.Tk()
p = widgets._CarPicker(tk, root, [], reload=lambda: (["1799", "4474"], ""))
n0 = len(root.children)
p.open()
check("목록이 비어 있으면 열 때 읽어 보고, 읽으면 창이 열린다", len(root.children) > n0 and p.cars == ["1799", "4474"], (p.cars, len(root.children), n0))
root = tk.Tk()
p = widgets._CarPicker(tk, root, [], reload=lambda: ([], "파일 없음"))
mb.log.clear()
n0 = len(root.children)
p.open()
check("못 읽으면 예전 안내창만 띄운다", len(root.children) == n0 and any(n == "showinfo" for n, a, k in mb.log), mb.log)

p = widgets._CarPicker(tk, tk.Tk(), ["1799"])
p["values"] = ["전체", "4474", "5555"]
check("['values'] 로 목록 바꾸기는 그대로 ('전체' 제외)", p.cars == ["4474", "5555"], p.cars)

print()
if FAILS:
    print(f"실패 {len(FAILS)}건: " + ", ".join(FAILS))
    sys.exit(1)
print("모두 통과")
