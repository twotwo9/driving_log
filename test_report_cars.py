# -*- coding: utf-8 -*-
"""통합 출력 창 [② 출력할 차량] 시험: 차량 목록을 운행거리 엑셀에서 읽는지 확인한다. (가짜 tkinter 사용, 화면 없음)

확인하는 것
 1. read_report_cars: 실제 engine.parse_mileage_data 로 시험용 운행거리 엑셀의 차량을 정렬해서 읽는다 (메인 화면 [처리 차량]과 같은 방법)
 2. 창을 열면 설정의 고정 차량 목록(REPORT_VEHICLE_NUMBERS)이 아니라 엑셀의 차량이 나온다
 3. 엑셀을 읽지 못하면 메인에서 받은 목록 -> 설정의 예비 목록 순서로 쓴다
 4. [차량 새로고침]: 엑셀이 바뀌면 목록이 바뀌고, 체크 상태는 유지되며 새 차량은 체크된다
 5. 저장된 선택 복원: 저장 후 새로 생긴 차량은 체크, 저장된 선택과 겹치는 차량이 없으면 전체 체크
 6. 저장 내용(_snapshot)에 selected / vehicles 가 들어간다
실제 화면(버튼 위치, 목록이 많을 때의 모양)은 이 시험으로 확인하지 못한다.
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

fake_tk_report.install()
import settings
import ui_report

FAILS = []


def check(name, cond, detail=""):
    print(("OK   " if cond else "FAIL ") + name + ("" if cond else f"  <- {detail}"))
    if not cond:
        FAILS.append(name)


def make_mileage(path, cars):
    """운행거리 엑셀 모양: 차량번호 줄(3행), 데이터 시작(5행), 날짜 열(A), 첫 차량 열(B), 차량마다 2열"""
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


tmp = tempfile.mkdtemp()
xl = os.path.join(tmp, "mileage.xlsx")
settings.FILES["mileage_file"] = xl
settings.REPORT_VEHICLE_NUMBERS = ["9999", "8888"]       # 예전의 고정 목록 (이제 예비용)
saved_store = {}
ui_report._load_report = lambda: dict(saved_store)
written = []
ui_report._save_report = lambda snap: (written.append(snap), "저장함")[1]


def open_dialog(passed=None):
    import tkinter as tk
    return ui_report.ReportDialog(tk.Tk(), passed)


# 1
make_mileage(xl, ["4474", "1799", "5555"])
cars, err = ui_report.read_report_cars()
check("엑셀의 차량을 정렬해서 읽는다", cars == ["1799", "4474", "5555"] and err == "", f"{cars} {err!r}")
try:
    from engine import parse_mileage_data
    same = sorted(parse_mileage_data(xl).keys())
    check("메인 화면 방식(parse_mileage_data)과 같은 목록", cars == same, f"{cars} {same}")
except ImportError:
    check("engine 을 불러올 수 있다", False, "import engine 실패")

# 2
d = open_dialog()
check("창의 차량 목록 = 엑셀 차량 (고정 목록이 아님)", d.cars == ["1799", "4474", "5555"], d.cars)
check("체크 칸도 엑셀 차량으로 만들어진다", list(d.veh_vars) == d.cars, list(d.veh_vars))
check("안내 문구: 자동으로 불러옴", "엑셀에서 자동" in d.cars_note, d.cars_note)
check("기본은 전체 체크", d.v_all.get() is True and all(v.get() for v in d.veh_vars.values()))

# 3
os.rename(xl, xl + ".bak")
cars, err = ui_report.read_report_cars()
check("엑셀이 없으면 ([], 이유)", cars == [] and bool(err), f"{cars} {err!r}")
d = open_dialog()
check("엑셀 없음 + 받은 목록 없음 -> 설정의 예비 목록", d.cars == ["8888", "9999"] and "예비" in d.cars_note, f"{d.cars} {d.cars_note}")
d = open_dialog(["7000", "6000"])
check("엑셀 없음 + 메인에서 받은 목록 -> 그 목록", d.cars == ["6000", "7000"] and "메인 화면에서 받은" in d.cars_note, f"{d.cars} {d.cars_note}")
os.rename(xl + ".bak", xl)
d = open_dialog(["7000", "6000"])
check("엑셀을 읽을 수 있으면 받은 목록보다 엑셀이 우선", d.cars == ["1799", "4474", "5555"], d.cars)

# 4
d = open_dialog()
d.veh_vars["4474"].set(False)
make_mileage(xl, ["4474", "1799", "5555", "6000"])
d.on_refresh_cars()
check("새로고침: 목록이 바뀐다", d.cars == ["1799", "4474", "5555", "6000"], d.cars)
check("새로고침: 이미 해제한 차량은 해제 유지", d.veh_vars["4474"].get() is False)
check("새로고침: 새 차량은 체크", d.veh_vars["6000"].get() is True)
check("새로고침: 전체 체크는 해제 상태 반영", d.v_all.get() is False)
make_mileage(xl, ["1799", "6000"])
d.on_refresh_cars()
check("새로고침: 빠진 차량은 목록에서 사라진다", d.cars == ["1799", "6000"] and list(d.veh_vars) == ["1799", "6000"], d.cars)
check("새로고침: 상태줄에 추가/빠짐 안내", "빠짐" in str(d.lbl_status.kw.get("text")), d.lbl_status.kw.get("text"))
d.running = True
before = list(d.cars)
make_mileage(xl, ["1799", "6000", "7000"])
d.on_refresh_cars()
check("작업 중에는 새로고침하지 않는다", d.cars == before, d.cars)
d.running = False

# 5
make_mileage(xl, ["1799", "4474", "5555", "6000"])
saved_store.clear()
saved_store.update({"selected": ["4474"], "vehicles": ["1799", "4474", "5555"]})
d = open_dialog()
got = {v: var.get() for v, var in d.veh_vars.items()}
check("저장된 선택 복원 + 저장 후 새 차량 체크", got == {"1799": False, "4474": True, "5555": False, "6000": True}, got)
saved_store.clear()
saved_store.update({"selected": ["4474"]})     # 예전 저장 형식 (vehicles 없음)
d = open_dialog()
got = {v: var.get() for v, var in d.veh_vars.items()}
check("예전 저장 형식: 저장된 선택만 체크", got == {"1799": False, "4474": True, "5555": False, "6000": False}, got)
saved_store.clear()
saved_store.update({"selected": ["9999"]})     # 고정 목록 시절 저장값: 엑셀 차량과 겹치지 않음
d = open_dialog()
check("겹치는 차량이 없으면 전체 체크", all(v.get() for v in d.veh_vars.values()) and d.v_all.get(), {v: x.get() for v, x in d.veh_vars.items()})

# 6
saved_store.clear()
d = open_dialog()
d.veh_vars["5555"].set(False)
snap = d._snapshot()
check("저장 내용: selected", snap["selected"] == ["1799", "4474", "6000"], snap["selected"])
check("저장 내용: vehicles(화면의 전체 차량)", snap["vehicles"] == ["1799", "4474", "5555", "6000"], snap["vehicles"])

print()
if FAILS:
    print(f"실패 {len(FAILS)}건: " + ", ".join(FAILS))
    sys.exit(1)
print("모두 통과")
