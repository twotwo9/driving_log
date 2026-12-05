# -*- coding: utf-8 -*-
"""통합 출력 창 [설정] 시험 (가짜 tkinter + 설정 파일은 메모리로 대신함, 실제 설정 파일은 건드리지 않음)

확인하는 것
 A. 창 열기: 투명하게 만든 채로 시작해 내용을 다 만든 뒤 한 번에 놓는다, 단추 줄이 맨 아래에 먼저 고정된다, 모자라면 탭 스크롤
 B. 구역 제목 스타일 · 화면 탭 항목 순서 = 연도 선택 목록 -> 통합 출력 창 크기 -> 글꼴 -> 색상 -> 미리보기
 C. [확인]: 화면 값에 적용 -> 설정 저장 -> 저장 확인 -> 창 닫기 -> 안내창
 D. 통합 출력 창 크기: 열려 있는 창에 바로 적용, 저장, 창을 닫았다 다시 열면 그 크기로 열림(ui_report.py 를 고치지 않아도), 범위 밖이면 오류창
 E. 다시 통합 출력 창을 열면 방금 저장한 값이 그대로 나온다
 F. 입력 오류 / 저장 미반영 경고(창 크기 포함) / 적용·저장 중 오류 처리
실제 화면(깜박임, 창 닫힘, 크기가 바뀌는 모습)은 이 시험으로 확인하지 못한다.
"""
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
for _n in reversed(("config", "data", "core", "ui")):
    _p = os.path.join(HERE, _n)
    if os.path.isdir(_p) and _p not in sys.path:
        sys.path.insert(0, _p)
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import fake_tk_report

tk, mb = fake_tk_report.install()
ttk = tk.ttk
PACK_LOG = []


class _RecFrame(ttk.Frame):
    def pack(self, **kw):
        PACK_LOG.append(("Frame", kw.get("side", "top"), self))


class _RecNotebook(ttk.Notebook):
    def pack(self, **kw):
        PACK_LOG.append(("Notebook", kw.get("side", "top"), self))


ttk.Frame, ttk.Notebook = _RecFrame, _RecNotebook
import settings
import storage
import logsheet_config as C

FAILS = []


def check(name, cond, detail=""):
    print(("OK   " if cond else "FAIL ") + name + ("" if cond else f"  <- {detail}"))
    if not cond:
        FAILS.append(name)


STORE = {}
FLAGS = {"lose": False, "strip": False}


def fake_save(data):
    if FLAGS["lose"]:
        return "저장함(하지만 반영 안 됨)"
    STORE.clear()
    STORE.update(json.loads(json.dumps(data)))
    if FLAGS["strip"]:                       # 설정 파일 저장 함수가 모르는 항목을 버리는 경우를 흉내
        STORE.pop("win_size", None)
    return "저장함"


storage._load_report = lambda: dict(STORE)
storage._save_report = fake_save
import ui_report
import ui_report_settings as RS

CALLS = []
PLACED = []
_orig_hide, _orig_center, _orig_fade = RS._hide_until_ready, RS._center_on_parent, RS._schedule_fade_in
_orig_place = ui_report._place_dialog


def _count(w):
    return len(list(fake_tk_report.walk(w))) - 1


RS._hide_until_ready = lambda w: (CALLS.append(("hide", _count(w))), _orig_hide(w))[1]
RS._center_on_parent = lambda w, p: (CALLS.append(("center", _count(w))), _orig_center(w, p))[1]
RS._schedule_fade_in = lambda w, *a, **k: (CALLS.append(("fade", _count(w))), _orig_fade(w, *a, **k))[1]
ui_report._place_dialog = lambda win, parent, w, h: (PLACED.append((w, h)), _orig_place(win, parent, w, h))[1]

root = tk.Tk()


def new_dialog():
    d = ui_report.ReportDialog(root, ["1799", "4474"])
    del mb.log[:]
    return d


def find(widget, cls, pred=None):
    return [w for w in fake_tk_report.walk(widget)
            if not w.destroyed and w.__class__.__name__.lstrip("_Rec") in (cls, cls.lstrip("_Rec")) and (pred is None or pred(w))]


def open_settings(d):
    del CALLS[:], PACK_LOG[:]
    d._set_win = None                   # 가짜 화면은 닫힌 창도 '있다'고 답하므로, 닫힌 창을 잊게 한다 (실제 화면에서는 필요 없음)
    d.open_settings()
    return d._set_win


def press(win, label):
    b = find(win, "Button", lambda w: w.kw.get("text") == label)
    assert b, f"단추 없음: {label}"
    b[0].command()


def var_of(w):
    return w.kw.get("textvariable") or w.kw.get("variable")


def width_box(win, d):
    h = next(iter(C.DEFAULT_FIXED_WIDTH_COLS))
    return h, [w for w in find(win, "Combobox") if var_of(w).get() == str(d.col_widths.get(h, C.DEFAULT_FIXED_WIDTH_COLS[h]))][0]


def size_boxes(win, d):
    w, h = d.win_size
    cw = [x for x in find(win, "Combobox") if var_of(x).get() == str(w) and "1900" not in x.kw.get("values", [])][0]
    ch = [x for x in find(win, "Combobox") if var_of(x).get() == str(h) and x is not cw][0]
    return cw, ch


def excel_checks(win):
    return {w.kw["text"]: var_of(w) for w in find(win, "Checkbutton") if any(w.kw.get("text") == lab for _n, lab in C.EXCEL_OPTIONS)}


def mark_check(win):
    return [w for w in find(win, "Checkbutton") if w.kw.get("text") == "일지 부족 구간 색 표시 사용"][0]


def popups(kind):
    return [(n, a) for n, a, k in mb.log if n == kind]


# A 창 열기 ---------------------------------------------------------------
d = new_dialog()
check("통합 출력 창은 기본 크기 1140 x 920 으로 열린다", PLACED[-1] == (1140, 920) and d.win_size == [1140, 920], (PLACED, d.win_size))
d._settings_avail_height = lambda win, bar: 5000
win = open_settings(d)
n_hide = [n for k, n in CALLS if k == "hide"]
n_center = [n for k, n in CALLS if k == "center"]
check("설정 창은 만들자마자 투명하게 시작한다 (아직 내용이 없을 때)", n_hide == [0], CALLS)
check("내용을 다 만든 뒤에 위치를 정한다 (한 번만)", len(n_center) == 1 and n_center[0] > 20, CALLS)
check("위치를 정한 다음에 서서히 보이게 한다", [k for k, n in CALLS] == ["hide", "center", "fade"], CALLS)
first = [(c, s) for c, s, w in PACK_LOG][:2]
check("단추 줄(Frame)을 맨 아래에 먼저 고정하고 그 다음에 탭(Notebook)을 놓는다", first == [("Frame", "bottom"), ("Notebook", "top")], PACK_LOG[:3])
check("탭은 3개", len(d._set_pages) == 3, len(d._set_pages))
check("높이가 충분하면 스크롤 없이 내용 높이 그대로", all(not p["scroll"] and p["canvas"].kw.get("height") == p["need"] for p in d._set_pages))

# B 탭 항목 순서 -----------------------------------------------------------
tab_frames = [w.kw.get("text") for w in d._set_pages[2]["inner"].children if w.__class__.__name__ == "LabelFrame"]
check("구역 제목 스타일 탭 항목 순서: 연도 선택 목록, 통합 출력 창 크기, 글꼴, 색상, 미리보기",
      [t.split("  (")[0] for t in tab_frames] == ["연도 선택 목록", "통합 출력 창 크기", "글꼴", "색상", "미리보기"], tab_frames)
check("통합 출력 창 크기 항목: 가로·세로 입력 칸 2개 (현재 값 1140, 920)", len([w for w in find(win, "Combobox") if var_of(w).get() in ("1140", "920")]) == 2)
press(win, "취소")
d._settings_avail_height = lambda win, bar: 300
win = open_settings(d)
check("높이가 모자라면 탭을 그 높이로 줄이고 스크롤을 켠다 (잘리는 항목이 없게)", all(p["scroll"] and p["canvas"].kw.get("height") == 300 for p in d._set_pages))
check("스크롤이 켜져도 [확인]/[취소]/[기본값 복원] 단추는 그대로 있다", all(find(win, "Button", lambda w, t=t: w.kw.get("text") == t) for t in ("확인", "취소")) and find(win, "Button", lambda w: str(w.kw.get("text", "")).startswith("기본값 복원")))
press(win, "취소")
check("[취소]: 창이 닫힌다", win.destroyed)
del d._settings_avail_height

# C [확인] ----------------------------------------------------------------
d = new_dialog()
DLG = d
win = open_settings(d)
h, wb = width_box(win, DLG)
new_width = C.COL_WIDTH_MIN + 1 if C.DEFAULT_FIXED_WIDTH_COLS[h] != C.COL_WIDTH_MIN + 1 else C.COL_WIDTH_MIN + 2
var_of(wb).set(str(new_width))
first_opt, first_label = C.EXCEL_OPTIONS[0]
excel_checks(win)[first_label].set(not bool(d.excel_opts[first_opt]))
var_of(mark_check(win)).set(not bool(d.v_mark.get()))
size_cb = [w for w in find(win, "Combobox") if var_of(w).get() == "기본"][0]
size_val = str(C.TITLE_SIZE_MIN + 2)
var_of(size_cb).set(size_val)
yfrom = [w for w in find(win, "Combobox") if var_of(w).get() == str(d.year_range[0])][0]
var_of(yfrom).set(str(d.year_range[0] + 1))
cw, ch = size_boxes(win, d)
var_of(cw).set("1300")
var_of(ch).set("1000")
GEOS = []
d.root.geometry = lambda *a, **k: GEOS.append(a[0] if a else None)
old_excel, old_mark = d.excel_opts[first_opt], bool(d.v_mark.get())
press(win, "확인")
check("[확인] 뒤 설정 창이 닫힌다", win.destroyed)
check("열 너비가 화면 값에 적용된다", d.col_widths[h] == new_width, d.col_widths)
check("엑셀 결과 항목이 적용된다", d.excel_opts[first_opt] == (not old_excel), d.excel_opts)
check("일지 부족 구간 색 사용 여부가 적용된다", bool(d.v_mark.get()) == (not old_mark), d.v_mark.get())
check("구역 제목 글씨 크기가 적용된다", d.title_style["size"] == int(size_val), d.title_style)
check("연도 목록 범위가 적용된다", d.year_range[0] == int(var_of(yfrom).get()), d.year_range)
check("통합 출력 창 크기가 적용된다 (값)", d.win_size == [1300, 1000], d.win_size)
check("통합 출력 창 크기가 열려 있는 창에 바로 적용된다 (geometry)", GEOS and str(GEOS[-1]).startswith("1300x1000+"), GEOS)
check("설정이 (메모리) 설정 파일에 저장된다 (창 크기 포함)", STORE.get("col_widths", {}).get(h) == new_width and STORE.get("title_style", {}).get("size") == int(size_val) and STORE.get("win_size") == [1300, 1000], STORE)
check("끝나면 안내창이 뜬다 (지금/다음 실행부터 설명, 창 크기 포함)", len(popups("showinfo")) == 1 and "다음에 [▶ 실행]" in popups("showinfo")[0][1][1] and "통합 출력 창 크기" in popups("showinfo")[0][1][1], mb.log)
check("경고/오류창은 없다", not popups("showwarning") and not popups("showerror"), mb.log)

# E 다시 열기 (창을 닫았다 다시 열기) -----------------------------------------------
del PLACED[:]
d2 = new_dialog()
check("다시 열면 열 너비가 그대로", d2.col_widths[h] == new_width, d2.col_widths)
check("다시 열면 엑셀 결과 항목이 그대로", d2.excel_opts[first_opt] == (not old_excel), d2.excel_opts)
check("다시 열면 일지 부족 구간 색 사용 여부가 그대로", bool(d2.v_mark.get()) == (not old_mark))
check("다시 열면 구역 제목 크기가 그대로", d2.title_style["size"] == int(size_val), d2.title_style)
check("다시 열면 연도 목록 범위가 그대로", d2.year_range[0] == int(var_of(yfrom).get()), d2.year_range)
check("다시 열면 통합 출력 창이 저장한 크기(1300 x 1000)로 열린다", d2.win_size == [1300, 1000] and PLACED and PLACED[-1] == (1300, 1000), (d2.win_size, PLACED))
check("다시 열면 설정 창의 창 크기 칸에도 저장한 값이 보인다", len(size_boxes(open_settings(d2), d2)) == 2)

# D 창 크기 입력 오류 ------------------------------------------------------------
before = dict(STORE)
win = open_settings(d2)
cw, ch = size_boxes(win, d2)
for label, a, b in (("가로가 너무 작음", "500", "1000"), ("세로가 너무 작음", "1300", "300"), ("숫자가 아님", "abc", "1000"), ("너무 큼", "9000", "1000")):
    var_of(cw).set(a)
    var_of(ch).set(b)
    del mb.log[:]
    press(win, "확인")
    check(f"창 크기 입력 오류({label}): 오류창, 창은 그대로, 저장 안 함", len(popups("showerror")) == 1 and not win.destroyed and STORE == before and d2.win_size == [1300, 1000], mb.log)
var_of(cw).set("1300")
var_of(ch).set("1000")
press(win, "취소")

# F 입력 오류 / 저장 미반영 / 저장·적용 중 오류 ---------------------------------------
win = open_settings(d2)
DLG = d2
h, wb = width_box(win, DLG)
var_of(wb).set("abc")
del mb.log[:]
press(win, "확인")
check("열 너비가 숫자가 아니면 오류창, 창은 그대로, 저장 안 함", len(popups("showerror")) == 1 and not win.destroyed and STORE == before, mb.log)
var_of(wb).set(str(new_width))
yto = [w for w in find(win, "Combobox") if var_of(w).get() == str(d2.year_range[1])][0]
var_of(yto).set("1")
del mb.log[:]
press(win, "확인")
check("연도 범위가 틀리면 오류창, 창은 그대로", len(popups("showerror")) == 1 and not win.destroyed, mb.log)
press(win, "취소")

d3 = new_dialog()
win = open_settings(d3)
DLG = d3
h, wb = width_box(win, DLG)
var_of(wb).set(str(new_width + 1))
FLAGS["lose"] = True
press(win, "확인")
FLAGS["lose"] = False
check("저장이 반영되지 않으면 경고창 (안내창 아님)", len(popups("showwarning")) == 1 and not popups("showinfo"), mb.log)
check("경고에 '다시 실행하면 이전 설정'과 설정 파일 위치가 나온다", "이전 설정으로 돌아갈 수 있습니다" in popups("showwarning")[0][1][1] and str(settings.PATH_CONFIG_FILE) in popups("showwarning")[0][1][1], popups("showwarning"))
check("그래도 화면에는 적용되고 창은 닫힌다", d3.col_widths[h] == new_width + 1 and win.destroyed)

d3b = new_dialog()
win = open_settings(d3b)
cw, ch = size_boxes(win, d3b)
var_of(cw).set("1400")
FLAGS["strip"] = True
press(win, "확인")
FLAGS["strip"] = False
check("설정 저장 함수가 창 크기를 버리면 '저장했다'고 하지 않고 win_size 가 저장되지 않았다고 경고한다",
      len(popups("showwarning")) == 1 and "win_size" in popups("showwarning")[0][1][1] and not popups("showinfo"), mb.log)

d4 = new_dialog()
win = open_settings(d4)
orig_on_save = d4.on_save
d4.on_save = lambda silent=False: (_ for _ in ()).throw(RuntimeError("디스크가 가득 참"))
press(win, "확인")
check("저장 중 오류: 경고창에 이유가 나오고 창은 닫힌다", len(popups("showwarning")) == 1 and "디스크가 가득 참" in popups("showwarning")[0][1][1] and win.destroyed, mb.log)
d4.on_save = orig_on_save
d5 = new_dialog()
win = open_settings(d5)
d5.apply_title_style = lambda: (_ for _ in ()).throw(RuntimeError("스타일 오류"))
press(win, "확인")
check("적용 중 오류: 오류창, 설정 창은 닫지 않는다", len(popups("showerror")) == 1 and "스타일 오류" in popups("showerror")[0][1][1] and not win.destroyed, mb.log)
check("적용 중 오류: 통합 출력 창 로그 칸에도 남긴다", "[설정 오류]" in str(d5.log.kw.get("_value", "")), d5.log.kw)

d6 = new_dialog()
del d6.win_size
win = open_settings(d6)
check("win_size 가 없어도 설정 창이 열리고 기본 크기를 보여 준다", len([w for w in find(win, "Combobox") if var_of(w).get() in ("1140", "920")]) == 2)
press(win, "확인")
check("win_size 가 없어도 [확인]이 동작한다", win.destroyed and d6.win_size == [1140, 920], d6.__dict__.get("win_size"))

print()
if FAILS:
    print(f"실패 {len(FAILS)}건: " + ", ".join(FAILS))
    sys.exit(1)
print("모두 통과")
