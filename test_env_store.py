# -*- coding: utf-8 -*-
"""환경설정 저장/불러오기 시험 (임시 폴더 + 가짜 tkinter, 실제 설정 파일은 건드리지 않음)

확인하는 것
 1. env_store: 이름 정리, 저장, 덮어쓰기 확인, 불러오기(자동백업 없음), 삭제, 깨진 파일 건너뛰기
 2. 목록 순서: 가장 최근에 저장한 것이 맨 위 (저장 시각이 없는 파일은 파일 수정 시각 사용)
 3. 보관 개수: 최대 3개. 넘으면 가장 오래된 것부터 지움 (같은 이름 덮어쓰기는 개수 그대로, 깨진 파일은 세지도 지우지도 않음)
 4. 로그 폴더를 바꿔 쓰는 상태에서도 경로까지 저장/복원 (다시 시작한 것처럼 읽어서 확인)
 5. 파일을 직접 골라 불러오기(load_file): 폴더 밖의 저장본/설정 파일 사본은 되고, 그 밖의 파일은 거부
 6. ui_env_tab: 저장(개수 초과 시 지우기 확인) / 불러오기(백업 없음) / 파일 선택 / 삭제 / 덮어쓰기 확인
 7. ui_screen: 새 메뉴가 맨 오른쪽, 불러오면 저장 없이 닫힘(False), [확인]은 예전처럼 저장하고 True
실제 화면 모양과 실제 설정 파일로의 동작은 이 시험으로 확인하지 못한다.
"""
import datetime as _dt
import json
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
import settings
import storage
import env_store
import ui_env_tab

FAILS = []


def check(name, cond, detail=""):
    print(("OK   " if cond else "FAIL ") + name + ("" if cond else f"  <- {detail}"))
    if not cond:
        FAILS.append(name)


TICK = [0]


class _FakeDT:
    """저장할 때마다 1분씩 늘어나는 시각 (같은 초에 연달아 저장해도 순서를 가릴 수 있게)"""
    @staticmethod
    def now():
        TICK[0] += 1
        return _dt.datetime(2026, 11, 28, 9, 0, 0) + _dt.timedelta(minutes=TICK[0])

    fromtimestamp = staticmethod(_dt.datetime.fromtimestamp)


env_store.datetime = _FakeDT

tmp = tempfile.mkdtemp()
CODE_LOG = os.path.join(tmp, "code", "log.json")
LOG_A = os.path.join(tmp, "A", "log.json")
OUTSIDE = os.path.join(tmp, "outside")
settings._CODE_PATHS = {"mileage_file": "C:/code/m.xlsx", "distance_table": "C:/code/d.xlsx", "log_file": CODE_LOG, "TARGET_BASE_DIR": "C:/code/t"}
settings.PATH_CONFIG_FILE = os.path.join(tmp, "code", settings.PATH_CONFIG_NAME)


def reset_state():
    shutil.rmtree(tmp, ignore_errors=True)
    os.makedirs(os.path.join(tmp, "code"))
    os.makedirs(OUTSIDE)
    for k in ("mileage_file", "distance_table", "log_file"):
        settings.FILES[k] = settings._CODE_PATHS[k]
    settings.TARGET_BASE_DIR = settings._CODE_PATHS["TARGET_BASE_DIR"]
    if hasattr(settings, "ENV_STORE_MAX_KEEP"):
        del settings.ENV_STORE_MAX_KEEP
    TICK[0] = 0


def restart():
    for k in ("mileage_file", "distance_table", "log_file"):
        settings.FILES[k] = settings._CODE_PATHS[k]
    settings.TARGET_BASE_DIR = settings._CODE_PATHS["TARGET_BASE_DIR"]
    storage._apply_saved_paths()
    return dict(settings.FILES)


def put(path, obj, raw=None):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write(raw if raw is not None else json.dumps(obj, ensure_ascii=False))
    return path


def snap(name, saved, cfg=None):
    return {"format": env_store.FORMAT, "name": name, "saved": saved, "config": cfg if cfg is not None else {"_ui": {"n": name}}}


def names():
    return [s["name"] for s in env_store.list_snapshots()]


def files_in_store():
    d = env_store.store_dir()
    return sorted(os.listdir(d)) if os.path.isdir(d) else []


CFG1 = {"_ui": {"X": 1}, "_settings": {"Y": "2"}, "_report": {"target": "t"}}
CFG2 = {"_ui": {"X": 9}}

# 1 기본 --------------------------------------------------------------
reset_state()
check("이름 정리: 쓸 수 없는 글자 제거", env_store.clean_name('  a/b:c*d?"e<f>g|h.  ') == "abcdefgh")
for bad in ("", "   ", "///", "..."):
    try:
        env_store.clean_name(bad)
        check(f"빈 이름은 오류: {bad!r}", False)
    except env_store.EnvStoreError:
        check(f"빈 이름은 오류: {bad!r}", True)
check("이름은 60자까지", len(env_store.clean_name("가" * 100)) == 60)
check("보관 개수 기본값은 3", env_store.max_keep() == 3, env_store.max_keep())

storage._write_config(CFG1)
msg = env_store.save_snapshot("기본A")
check("저장: 문구에 항목 수", "3개" in msg, msg)
check("저장 위치는 경로 설정 파일 폴더 아래 저장본 폴더", os.path.dirname(env_store.store_dir()) == os.path.dirname(settings.PATH_CONFIG_FILE), env_store.store_dir())
lst = env_store.list_snapshots()
check("목록에 1개 (자동백업 표시 없음)", [s["name"] for s in lst] == ["기본A"] and lst[0]["count"] == 3 and "auto" not in lst[0], lst)
try:
    env_store.save_snapshot("기본A")
    check("같은 이름은 EnvExists", False)
except env_store.EnvExists:
    check("같은 이름은 EnvExists", True)
env_store.save_snapshot("기본A", overwrite=True)
check("overwrite=True 는 덮어쓴다 (개수 그대로)", names() == ["기본A"])

storage._write_config(CFG2)
before_files = files_in_store()
msg = env_store.load_snapshot("기본A")
check("불러오기: 설정 파일이 저장본 내용이 된다", storage._read_config() == CFG1, storage._read_config())
check("불러오기: 문구만 돌려준다 (백업 없음)", isinstance(msg, str) and "불러왔습니다" in msg, msg)
check("불러오기: 저장본 폴더에 새 파일이 생기지 않는다 (자동백업 없음)", files_in_store() == before_files, (before_files, files_in_store()))
for _ in range(3):
    env_store.load_snapshot("기본A")
check("여러 번 불러와도 저장본 폴더는 그대로", files_in_store() == before_files, files_in_store())

d = env_store.store_dir()
open(os.path.join(d, "깨짐.json"), "w", encoding="utf-8").write("{ not json")
open(os.path.join(d, "다른형식.json"), "w", encoding="utf-8").write(json.dumps({"hello": 1}))
check("깨진/다른 형식 파일은 목록에서 건너뛴다", names() == ["기본A"], names())
before = storage._read_config()
for bad in ("깨짐", "다른형식", "없는이름"):
    try:
        env_store.load_snapshot(bad)
        check(f"불러오기 실패: {bad}", False)
    except env_store.EnvStoreError:
        check(f"불러오기 실패: {bad} (설정 파일은 그대로)", storage._read_config() == before)
check("실패해도 파일이 늘지 않는다", files_in_store() == sorted(before_files + ["깨짐.json", "다른형식.json"]), files_in_store())
check("삭제: 개수", env_store.delete_snapshots(["기본A"]) == 1 and names() == [])
check("없는 것을 지워도 오류 없음", env_store.delete_snapshots(["기본A"]) == 0)

# 2 목록 순서 ----------------------------------------------------------
reset_state()
os.makedirs(env_store.store_dir())
put(os.path.join(env_store.store_dir(), "가.json"), snap("가", "2026-11-01 10:00:00"))
put(os.path.join(env_store.store_dir(), "나.json"), snap("나", "2026-11-03 10:00:00"))
put(os.path.join(env_store.store_dir(), "다.json"), snap("다", "2026-11-02 10:00:00"))
check("목록: 저장 시각이 가장 최근인 것이 맨 위", names() == ["나", "다", "가"], names())
s_nodate = snap("라", "")
del s_nodate["saved"]
p = put(os.path.join(env_store.store_dir(), "라.json"), s_nodate)
ts = _dt.datetime(2026, 12, 25, 0, 0, 0).timestamp()
os.utime(p, (ts, ts))
check("저장 시각이 없는 파일은 파일 수정 시각으로 줄을 세운다", names()[0] == "라", names())
check("(이름이 달라도) 이름순이 아니라 시간순", names() == ["라", "나", "다", "가"], names())
shutil.rmtree(env_store.store_dir())

# 3 보관 개수 ----------------------------------------------------------
reset_state()
storage._write_config(CFG1)
for n in ("A", "B", "C"):
    env_store.save_snapshot(n)
check("3개까지는 그대로 쌓인다 (최근이 위)", names() == ["C", "B", "A"], names())
check("would_delete: 4번째 저장하면 가장 오래된 A", env_store.would_delete("D") == ["A"], env_store.would_delete("D"))
check("would_delete: 같은 이름 덮어쓰기는 없음", env_store.would_delete("B") == [])
msg = env_store.save_snapshot("D")
check("4번째 저장: 가장 오래된 것이 지워지고 3개 유지", names() == ["D", "C", "B"] and "A.json" not in files_in_store(), (names(), files_in_store()))
check("4번째 저장: 문구에 지운 이름", "A" in msg and "지웠습니다" in msg, msg)
env_store.save_snapshot("C", overwrite=True)
check("덮어쓰기는 아무것도 지우지 않고 맨 위로 올라온다", names() == ["C", "D", "B"], names())
check("파일도 3개", len([f for f in files_in_store() if f.endswith(".json")]) == 3, files_in_store())
open(os.path.join(env_store.store_dir(), "깨짐.json"), "w", encoding="utf-8").write("{ no")
env_store.save_snapshot("E")
check("깨진 파일은 개수에 세지 않고 지우지도 않는다", names() == ["E", "C", "D"] and "깨짐.json" in files_in_store() and "B.json" not in files_in_store(), (names(), files_in_store()))
settings.ENV_STORE_MAX_KEEP = 2
check("settings.ENV_STORE_MAX_KEEP 로 개수를 바꿀 수 있다", env_store.max_keep() == 2 and env_store.would_delete("F") == ["D", "C"], (env_store.max_keep(), env_store.would_delete("F")))
env_store.save_snapshot("F")
check("개수 2: 최근 2개만 남는다", names() == ["F", "E"], names())
del settings.ENV_STORE_MAX_KEEP
reset_state()
os.makedirs(env_store.store_dir())
for i in range(5):
    put(os.path.join(env_store.store_dir(), f"옛{i}.json"), snap(f"옛{i}", f"2026-11-0{i + 1} 10:00:00"))
check("(전제) 예전에 5개가 쌓여 있음", len(names()) == 5)
check("5개 이상 쌓여 있으면 새로 저장할 때 오래된 3개가 지워질 대상", env_store.would_delete("새로") == ["옛0", "옛1", "옛2"], env_store.would_delete("새로"))
storage._write_config(CFG1)
env_store.save_snapshot("새로")
check("저장 후 3개만 남는다 (새로 + 최근 옛 2개)", names() == ["새로", "옛4", "옛3"], names())

# 4 로그 폴더를 바꿔 쓰는 상태 ------------------------------------------
reset_state()
settings.FILES["log_file"] = LOG_A
cfgA = {"mileage_file": "D:/x.xlsx", "log_file": LOG_A, "_ui": {"Z": 3}}
storage._write_config(cfgA)
check("current_config 는 경로 항목까지 합친다", env_store.current_config() == cfgA, env_store.current_config())
env_store.save_snapshot("폴더A")
snapA = json.load(open(os.path.join(env_store.store_dir(), "폴더A.json"), encoding="utf-8"))
check("저장본에 경로 항목이 들어 있다", snapA["config"] == cfgA, snapA["config"])
reset_state()
storage._write_config({"_ui": {"Q": 1}})
os.makedirs(env_store.store_dir(), exist_ok=True)
put(os.path.join(env_store.store_dir(), "폴더A.json"), snapA)
env_store.load_snapshot("폴더A")
files = restart()
check("다시 시작: 로그 폴더/다른 경로/화면 설정이 저장본대로", files["log_file"] == LOG_A and files["mileage_file"] == "D:/x.xlsx" and storage._read_config().get("_ui") == {"Z": 3}, (files, storage._read_config()))
put(os.path.join(env_store.store_dir(), "기본경로.json"), snap("기본경로", "2026-11-28 07:00:00", {"_ui": {"R": 7}}))
env_store.load_snapshot("기본경로")
files = restart()
check("경로 없는 저장본: 다시 시작하면 코드 기본 경로 + 설정", files["log_file"] == CODE_LOG and storage._read_config().get("_ui") == {"R": 7}, (files, storage._read_config()))

# 5 파일을 직접 골라 불러오기 ---------------------------------------------
reset_state()
storage._write_config(dict(CFG2))
ext = put(os.path.join(OUTSIDE, "가져옴.json"), snap("가져옴", "2026-11-20 10:00:00", CFG1))
msg = env_store.load_file(ext)
check("파일 선택: 저장본 폴더 밖의 저장본도 불러온다 (문구에 파일 이름)", storage._read_config() == CFG1 and "가져옴.json" in msg, (storage._read_config(), msg))
check("파일 선택: 저장본 폴더에 아무것도 만들지 않는다 (백업 없음)", files_in_store() == [], files_in_store())
env_store.load_file(put(os.path.join(OUTSIDE, "경로설정사본.json"), CFG2))
check("파일 선택: 설정 파일 사본도 불러온다", storage._read_config() == CFG2, storage._read_config())
env_store.load_file(put(os.path.join(OUTSIDE, "경로만.json"), {"mileage_file": "E:/m.xlsx", "log_file": LOG_A}))
check("파일 선택: 경로 항목만 있는 사본도 된다", restart()["mileage_file"] == "E:/m.xlsx")
reset_state()
storage._write_config(dict(CFG1))
bads = {
    "엉뚱한 JSON": put(os.path.join(OUTSIDE, "a.json"), {"a": 1}),
    "목록 JSON": put(os.path.join(OUTSIDE, "b.json"), [1, 2]),
    "JSON 아님": put(os.path.join(OUTSIDE, "c.txt"), None, raw="hello"),
    "config 없는 저장본": put(os.path.join(OUTSIDE, "d.json"), {"format": env_store.FORMAT, "config": 5}),
    "없는 파일": os.path.join(OUTSIDE, "없음.json"),
    "빈 경로": "",
}
for label, p in bads.items():
    try:
        env_store.load_file(p)
        check(f"파일 선택 거부: {label}", False)
    except env_store.EnvStoreError:
        check(f"파일 선택 거부: {label} (설정 파일은 그대로)", storage._read_config() == CFG1, storage._read_config())
os.makedirs(env_store.store_dir())
put(os.path.join(env_store.store_dir(), "복사본.json"), snap("복사본", "2026-11-20 10:00:00", CFG1))
check("저장본 폴더에 파일을 넣으면 목록에 나온다", names() == ["복사본"], names())

# 6 ui_env_tab -----------------------------------------------------------
def find(widget, cls, text=None):
    out = []
    for w in fake_tk_report.walk(widget):
        if w.destroyed or w.__class__.__name__ != cls:
            continue
        if text is None or w.kw.get("text") == text:
            out.append(w)
    return out


class FakeNb(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent)
        self.titles = []

    def add(self, child, text=""):
        self.titles.append(text)


def make_tab():
    reset_state()
    storage._write_config(dict(CFG1))
    root = tk.Tk()
    nb = FakeNb(root)
    dlg = tk.Toplevel(root)
    closed = []
    fr = ui_env_tab.add_env_tab(tk, None, mb, nb, dlg, lambda: closed.append(1))
    return root, nb, fr, closed


def press(fr, label):
    b = find(fr, "Button", label)
    assert b, f"단추 없음: {label}"
    b[0].command()


def rows(fr):
    """목록에 보이는 순서대로 [(이름, BooleanVar)]  (위에서부터)"""
    return [(c.kw["text"].split("    ")[0], c.kw["variable"]) for c in find(fr, "Checkbutton")]


def boxes(fr):
    return dict(rows(fr))


def say(value):
    return lambda *a, **k: (mb.log.append(("askyesno", a, k)), value)[1]


root, nb, fr, closed = make_tab()
orig_yes = mb.askyesno
check("메뉴 이름이 등록된다", nb.titles == [ui_env_tab.TAB_TITLE], nb.titles)
check("처음에는 저장본이 없다", boxes(fr) == {})
check("[파일 선택해서 불러오기] / [저장 폴더 열기] 단추가 있다", len(find(fr, "Button", "파일 선택해서 불러오기")) == 1 and len(find(fr, "Button", "저장 폴더 열기")) == 1)
name_entry = find(fr, "Entry")[0]
name_entry.set("내설정")
press(fr, "현재 환경설정 저장")
check("저장하면 목록에 나온다", [n for n, _v in rows(fr)] == ["내설정"], rows(fr))
check("저장 뒤 저장 이름 칸이 새 기본 이름으로", name_entry.get().startswith("환경설정_"), name_entry.get())
mb.log.clear()
name_entry.set("내설정")
press(fr, "현재 환경설정 저장")
check("같은 이름이면 덮어쓸지 묻는다", any(n == "askyesno" for n, a, k in mb.log), mb.log)
mb.askyesno = say(False)
name_entry.set("내설정")
storage._write_config(dict(CFG2))
press(fr, "현재 환경설정 저장")
kept = json.load(open(os.path.join(env_store.store_dir(), "내설정.json"), encoding="utf-8"))["config"]
check("덮어쓰기를 거절하면 저장본은 그대로", kept == CFG1, kept)
storage._write_config(dict(CFG1))
mb.askyesno = orig_yes
name_entry.set("")
mb.log.clear()
press(fr, "현재 환경설정 저장")
check("이름이 비면 경고만", any(n == "showwarning" for n, a, k in mb.log) and [n for n, _v in rows(fr)] == ["내설정"], mb.log)

for n in ("둘째", "셋째"):
    name_entry.set(n)
    press(fr, "현재 환경설정 저장")
check("목록은 최근 저장이 맨 위", [n for n, _v in rows(fr)] == ["셋째", "둘째", "내설정"], rows(fr))
mb.log.clear()
name_entry.set("넷째")
mb.askyesno = say(False)
press(fr, "현재 환경설정 저장")
ask = [a for n, a, k in mb.log if n == "askyesno"]
check("4번째 저장: 가장 오래된 저장본이 지워진다고 묻는다", ask and "내설정" in ask[0][1] and "최대 3개" in ask[0][1], mb.log)
check("묻는 창에서 아니오 -> 저장하지 않고 아무것도 지우지 않는다", [n for n, _v in rows(fr)] == ["셋째", "둘째", "내설정"] and names() == ["셋째", "둘째", "내설정"], names())
mb.askyesno = orig_yes
press(fr, "현재 환경설정 저장")
check("예 -> 저장하고 가장 오래된 것을 지운다 (3개 유지)", [n for n, _v in rows(fr)] == ["넷째", "셋째", "둘째"] and names() == ["넷째", "셋째", "둘째"], (rows(fr), names()))
def status_texts(f):
    return [str(w.kw["textvariable"].get()) for w in fake_tk_report.walk(f) if w.__class__.__name__ == "Label" and w.kw.get("textvariable") is not None]


check("저장 결과 문구에 지운 이름이 보인다", any("지웠습니다" in s and "내설정" in s for s in status_texts(fr)), status_texts(fr))
name_entry.set("둘째")
mb.log.clear()
press(fr, "현재 환경설정 저장")
asked = [a[0] for n, a, k in mb.log if n == "askyesno"]
check("목록이 가득 차 있어도 덮어쓰기는 '덮어쓸까요'만 묻는다", asked == ["환경설정 저장"] and len(names()) == 3, (asked, names()))
check("개수 안내가 목록 아래에 보인다", any("최대 3개" in str(w.kw.get("textvariable").get()) for w in fake_tk_report.walk(fr) if w.__class__.__name__ == "Label" and w.kw.get("textvariable") is not None), "")

# 불러오기 (백업 없음)
storage._write_config(dict(CFG2))
mb.log.clear()
press(fr, "선택한 저장본 불러오기")
check("아무것도 체크하지 않고 불러오기 -> 경고, 설정 그대로", any(n == "showwarning" for n, a, k in mb.log) and storage._read_config() == CFG2 and not closed)
for v in boxes(fr).values():
    v.set(True)
mb.log.clear()
press(fr, "선택한 저장본 불러오기")
check("2개 이상 체크하면 경고, 설정 그대로", any(n == "showwarning" for n, a, k in mb.log) and storage._read_config() == CFG2 and not closed)
for v in boxes(fr).values():
    v.set(False)
boxes(fr)["넷째"].set(True)
mb.askyesno = say(False)
press(fr, "선택한 저장본 불러오기")
check("확인에서 아니오 -> 설정 그대로, 창 안 닫음", storage._read_config() == CFG2 and not closed)
mb.askyesno = orig_yes
files_before = files_in_store()
mb.log.clear()
press(fr, "선택한 저장본 불러오기")
asked_txt = [a[1] for n, a, k in mb.log if n == "askyesno"]
check("불러오기 확인창: 자동으로 보관하지 않는다고 알려 준다", asked_txt and "따로 보관하지 않고" in asked_txt[0] and "자동백업" not in asked_txt[0], asked_txt)
check("불러오기: 설정 파일이 바뀐다", storage._read_config() == CFG1, storage._read_config())
check("불러오기: 안내 후 화면 설정 창을 닫는다", closed == [1] and any(n == "showinfo" for n, a, k in mb.log), (closed, mb.log))
check("불러오기: 저장본 폴더에 파일이 생기지 않는다 (백업 안 함)", files_in_store() == files_before and len(names()) == 3, (files_before, files_in_store()))
info = [a[1] for n, a, k in mb.log if n == "showinfo"]
check("불러오기 안내에 '백업' 문구가 없다", info and "백업" not in info[0] and "보관했습니다" not in info[0], info)

# 파일 선택해서 불러오기
fdmod = sys.modules["tkinter.filedialog"]
ASK = {"path": "", "calls": []}
fdmod.askopenfilename = lambda *a, **k: (ASK["calls"].append(k), ASK["path"])[1]
del closed[:]
storage._write_config(dict(CFG2))
ASK["path"] = ""
press(fr, "파일 선택해서 불러오기")
check("파일 선택 창에서 취소 -> 아무 일도 없다", storage._read_config() == CFG2 and not closed)
check("파일 선택 창은 저장본 폴더에서 열린다", ASK["calls"][-1].get("initialdir") == env_store.store_dir(), ASK["calls"][-1:])
ext2 = put(os.path.join(OUTSIDE, "다른PC.json"), snap("다른PC", "2026-11-01 09:00:00", CFG1))
ASK["path"] = ext2
mb.askyesno = say(False)
press(fr, "파일 선택해서 불러오기")
check("파일 선택 후 확인에서 아니오 -> 설정 그대로", storage._read_config() == CFG2 and not closed)
mb.askyesno = orig_yes
ASK["path"] = put(os.path.join(OUTSIDE, "쓰레기.json"), {"zzz": 1})
mb.log.clear()
press(fr, "파일 선택해서 불러오기")
check("환경설정 파일이 아니면 오류창, 설정 그대로, 창 안 닫음", any(n == "showerror" for n, a, k in mb.log) and storage._read_config() == CFG2 and not closed, mb.log)
ASK["path"] = ext2
mb.log.clear()
files_before = files_in_store()
press(fr, "파일 선택해서 불러오기")
check("파일 선택: 폴더 밖의 파일을 불러오고 창을 닫는다", storage._read_config() == CFG1 and closed == [1], (storage._read_config(), closed))
check("파일 선택: 백업 파일이 생기지 않는다", files_in_store() == files_before, files_in_store())

# 삭제
press(fr, "목록 새로고침")
for v in boxes(fr).values():
    v.set(False)
mb.log.clear()
press(fr, "선택한 저장본 지우기")
check("체크 없이 지우기 -> 경고", any(n == "showwarning" for n, a, k in mb.log))
boxes(fr)["셋째"].set(True)
mb.askyesno = say(False)
press(fr, "선택한 저장본 지우기")
check("지우기 확인에서 아니오 -> 그대로", len(names()) == 3)
mb.askyesno = orig_yes
press(fr, "선택한 저장본 지우기")
check("지우기: 선택한 것만 지운다", "셋째" not in names() and len(names()) == 2)
check("지운 뒤 목록에서도 사라진다", "셋째" not in boxes(fr))

# 7 ui_screen 연결 --------------------------------------------------------
import ui_screen


class FakeTabs(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent)
        self.titles = []

    def add(self, child, text=""):
        self.titles.append(text)


ui_screen._make_color_tabs = lambda tk_, master: FakeTabs(master)
saved_ui = []
ui_screen._save_ui = lambda new: (saved_ui.append(dict(new)), "저장함")[1]
HOOK = {}


class Parent(tk.Tk):
    def wait_window(self, w=None):
        HOOK["fn"](self)


def run_screen(fn):
    reset_state()
    storage._write_config(dict(CFG1))
    HOOK["fn"] = fn
    del saved_ui[:]
    return ui_screen.ask_screen_options(Parent())


seen = {}


def hook_titles(parent):
    dlg = parent.children[-1]
    seen["titles"] = [w for w in fake_tk_report.walk(dlg) if isinstance(w, FakeTabs)][0].titles
    press(dlg, "취소")


res = run_screen(hook_titles)
check("화면 설정: 새 메뉴가 맨 오른쪽", seen["titles"][-1] == ui_env_tab.TAB_TITLE and len(seen["titles"]) >= 2, seen["titles"])
check("취소 -> False", res is False)
res = run_screen(lambda parent: press(parent.children[-1], "확인"))
check("[확인] -> True 이고 화면 설정을 저장한다 (예전과 같음)", res is True and len(saved_ui) == 1, (res, saved_ui))


def hook_load(parent):
    dlg = parent.children[-1]
    env_store.save_snapshot("화면용")
    storage._write_config(dict(CFG2))
    press(dlg, "목록 새로고침")
    for w in find(dlg, "Checkbutton"):
        if w.kw.get("text", "").startswith("화면용"):
            w.kw["variable"].set(True)
    press(dlg, "선택한 저장본 불러오기")


res = run_screen(hook_load)
check("불러오면 화면 설정 창은 저장 없이 닫힌다 (False, _save_ui 호출 없음)", res is False and saved_ui == [], (res, saved_ui))
check("그리고 설정 파일은 저장본 내용, 백업 파일은 없다", storage._read_config() == CFG1 and names() == ["화면용"], (storage._read_config(), names()))

print()
if FAILS:
    print(f"실패 {len(FAILS)}건: " + ", ".join(FAILS))
    sys.exit(1)
print("모두 통과")
