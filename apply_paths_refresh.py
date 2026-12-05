# -*- coding: utf-8 -*-
r"""apply_paths_refresh.py - 메인 화면 [경로 입력]에서 [확인](저장 포함)을 누르면 메인 화면이 바뀐 경로에 맞게 자동으로 갱신되도록 ui_main.py 를 고친다.

사용법 (일반 PowerShell, 프로그램을 완전히 종료한 상태에서):
    py -3 .\apply_paths_refresh.py "<ui_main.py 의 전체 경로>"
    (경로를 생략하면 이 파일이 있는 폴더 아래에서 ui_main.py 를 찾는다)

고치는 곳 (ui_main.py, 2곳)
  1) on_paths() 함수 전체를 새 내용으로 바꾼다 (경로를 적용한 뒤 새 경로의 운행거리 파일을 다시 읽어 메인 화면을 갱신)
  2) 메인 화면 아래쪽 빨간 안내 글(notice_var)의 처음 값: 경로를 고쳐 차량을 읽은 뒤에는 예전 오류 안내가 다시 나타나지 않게 한다
갱신되는 것: 차량 목록([처리 차량] 선택 목록, 값 검사), 골라 둔 차량 중 새 목록에 없는 것(뺌), 빨간 안내 글,
main 이 보관한 운행거리/처리 기록 읽은 내용, 날짜 잠금 상태.
안전 확인: 2곳 모두 예상한 모양으로 딱 한 번씩 있을 때만 고친다. 이미 고쳐져 있으면 그대로 두고, 하나라도 다르면 아무것도 바꾸지 않고 알려 준다.
바꾸기 전에 ui_main.py.bak_날짜시각 으로 복사해 두고, 바꾼 뒤 문법 검사를 해서 실패하면 되돌린다. 줄바꿈(CRLF/LF)과 BOM 은 그대로 유지한다.
"""
import os
import py_compile
import re
import shutil
import sys
import tempfile
from datetime import datetime

MARK = "_prune_selected_cars"

NEW_ON_PATHS = """    def _prune_selected_cars(cars):
        \"\"\"새 차량 목록(cars)에 없는 차량을 [처리 차량] 선택에서 뺀다. 빠진 차량 목록을 돌려준다.
        '전체'/비어 있음은 그대로 둔다. 고른 차량이 전부 없어지면 비운다(다시 고르도록).\"\"\"
        cur = boxes['ONLY_CARS'].get().strip()
        if cur in ('', '전체'):
            return []
        picked = [c for c in re.split(r'[,\\s]+', cur) if c]
        kept = [c for c in picked if c in cars]
        dropped = [c for c in picked if c not in cars]
        if dropped:
            boxes['ONLY_CARS'].set(', '.join(kept))
        return dropped

    def on_paths():
        \"\"\"[경로 입력] -> [확인](저장 포함): 새 경로를 적용하고, 새 경로의 운행거리 파일을 다시 읽어 메인 화면을 자동으로 갱신한다.
        갱신되는 것: 차량 목록([처리 차량] 선택 목록, 값 검사), 이미 골라 둔 차량 중 새 목록에 없는 것(뺌), 빨간 안내 글,
        main 이 보관한 운행거리/처리 기록 읽은 내용(이후 [운행거리 고정] 등이 옛 경로 내용을 쓰지 않도록), 날짜 잠금 상태.\"\"\"
        new = ask_paths(win)
        if new is None:
            return
        _set_paths(new)                                       # 새 경로 적용 (이번 실행만 / 저장 모두)
        save_msg = _PATH_SAVE_MSG[0] if _PATH_SAVE_MSG else ''
        err = ''
        cars = []
        if loader is not None:
            try:
                mileage, err = loader()                       # 새 경로의 파일을 읽는다 (main 의 보관본도 새 경로 내용으로 바뀐다)
            except Exception as e:
                mileage, err = None, str(e)
            if not err and mileage:
                cars = sorted(mileage.keys())
        if not cars:                                          # 다른 경로(거리표 등) 문제로 못 읽었어도 운행거리 파일만으로 차량은 읽어 본다
            try:
                cars = sorted(parse_mileage_data(settings.FILES['mileage_file']).keys())
            except Exception as e:
                cars = []
                err = err or str(e)
        valid_cars[:] = cars                                  # 차량 목록 갱신 (ONLY_CARS 검사/콤보박스)
        boxes['ONLY_CARS']['values'] = ['전체'] + cars
        dropped = _prune_selected_cars(cars)
        _sync_date_lock()
        if err:
            notice_var.set(f"{err}\\n[경로 입력]에서 경로를 확인하세요.")
            messagebox.showwarning("경로 적용", f"경로는 적용했지만 읽기에 문제가 있습니다.\\n{err}\\n\\n{save_msg}", parent=win)
            return
        notice_var.set('')
        ask_runtime_settings._paths_ok = True                 # 이후 화면을 다시 만들 때 예전 오류 안내가 되살아나지 않게
        extra = f"\\n[처리 차량]에서 목록에 없는 차량을 뺐습니다: {', '.join(dropped)}" if dropped else ''
        messagebox.showinfo("경로 적용", f"경로를 적용하고 화면을 갱신했습니다.\\n인식된 차량 {len(cars)}대: {', '.join(cars)}{extra}\\n\\n{save_msg}", parent=win)
"""

EDITS = [
    ("1) on_paths 함수",
     re.compile(r"    def on_paths\(\):\n.*?(?=\n    def on_date_history\(\):)", re.S),
     lambda m: NEW_ON_PATHS.rstrip("\n") + "\n"),
    ("2) 빨간 안내 글의 처음 값",
     re.compile(r"notice_var = tk\.StringVar\(value=notice\)"),
     lambda m: "notice_var = tk.StringVar(value='' if getattr(ask_runtime_settings, '_paths_ok', False) else notice)"),
]


def find_target(argv):
    if len(argv) > 1:
        return [os.path.abspath(argv[1])]
    here = os.path.dirname(os.path.abspath(__file__))
    found = []
    for root, dirs, files in os.walk(here):
        dirs[:] = [d for d in dirs if not (d.lower().startswith('_backup') or d.lower() in ('build', 'dist', '__pycache__', '.git'))]
        if 'ui_main.py' in files:
            found.append(os.path.join(root, 'ui_main.py'))
    return found


def patch(path):
    with open(path, 'r', encoding='utf-8', newline='') as f:
        raw = f.read()
    nl = '\r\n' if '\r\n' in raw else '\n'
    text = raw.replace('\r\n', '\n')
    if MARK in text:
        return 'already', "이미 고쳐져 있습니다. 바꾸지 않았습니다."
    if 'def ask_runtime_settings' not in text:
        return 'skip', "ask_runtime_settings 를 찾지 못했습니다. 바꾸지 않았습니다."
    new_text = text
    for label, rx, fn in EDITS:
        hits = rx.findall(new_text)
        if len(hits) != 1:
            return 'skip', (f"{label}: 예상한 모양을 {len(hits)}곳에서 찾았습니다(1곳이어야 함). 아무것도 바꾸지 않았습니다.\n"
                            "      이 ui_main.py 를 채팅에 올려 주시면 그 파일에 맞춰 다시 만들어 드립니다.")
        new_text = rx.sub(lambda m, fn=fn: fn(m), new_text, count=1)
    out = new_text.replace('\n', nl) if nl == '\r\n' else new_text
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    bak = path + '.bak_' + stamp
    shutil.copy2(path, bak)
    tmpf = tempfile.NamedTemporaryFile('w', encoding='utf-8', newline='', suffix='.py', delete=False, dir=os.path.dirname(path))
    try:
        tmpf.write(out)
        tmpf.close()
        py_compile.compile(tmpf.name, cfile=tmpf.name + 'c', doraise=True)
    except Exception as e:
        tmpf.close()
        os.remove(tmpf.name)
        return 'fail', f"문법 검사에 실패해 바꾸지 않았습니다: {e}"
    finally:
        if os.path.exists(tmpf.name + 'c'):
            os.remove(tmpf.name + 'c')
    os.replace(tmpf.name, path)
    return 'patched', f"고쳤습니다. (원본 보관: {bak})"


def main():
    paths = find_target(sys.argv)
    if not paths:
        print("ui_main.py 를 찾지 못했습니다. 위치를 직접 주세요:  py -3 .\\apply_paths_refresh.py \"<ui_main.py 의 전체 경로>\"")
        return 1
    bad = 0
    for p in paths:
        try:
            state, msg = patch(p)
        except OSError as e:
            state, msg = 'fail', f"파일을 읽거나 쓰지 못했습니다: {e}"
        print(f"[{state}] {p}\n      {msg}")
        bad += state == 'fail'
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
