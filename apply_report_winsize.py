# -*- coding: utf-8 -*-
r"""apply_report_winsize.py - ui_report.py 가 '통합 출력 창 크기'를 저장하고 불러오고 창을 열 때 쓰도록 4곳을 고친다.

사용법 (일반 PowerShell):
    Set-Location -LiteralPath "D:\DDLApp"
    & "C:\Users\PDY\AppData\Local\Programs\Python\Python314\python.exe" .\apply_report_winsize.py
    (ui_report.py 위치를 직접 줄 수도 있다:  ... .\apply_report_winsize.py "D:\DDLApp\ui\ui_report.py")

고치는 곳 (ui_report.py)
  1) __init__ : self.win_size = [가로, 세로] 기본값을 만든다
  2) __init__ : 창을 열 때 1140, 920 고정값 대신 self.win_size 를 쓴다
  3) _snapshot : 설정 저장에 "win_size" 를 포함한다
  4) load_settings : 저장된 "win_size" 를 불러온다 (숫자 두 개, 범위 안일 때만)
안전 확인: 4곳 모두 예상한 모양으로 딱 한 번씩 있을 때만 고친다. 이미 고쳐져 있으면 그대로 두고, 하나라도 다르면 아무것도 바꾸지 않고 알려 준다.
바꾸기 전에 ui_report.py.bak_날짜시각 으로 복사해 두고, 바꾼 뒤 문법 검사를 해서 실패하면 되돌린다. 줄바꿈(CRLF/LF)과 BOM 은 그대로 유지한다.
"""
import os
import py_compile
import re
import shutil
import sys
import tempfile
from datetime import datetime

MARK = "win_size"

EDITS = [
    ("1) __init__ 기본값",
     re.compile(r"(\n        self\.year_boxes = \[\][^\n]*\n)"),
     lambda m: m.group(1) + "        self.win_size = list(ReportSettingsMixin.WIN_SIZE_DEFAULT)     # 통합 출력 창 크기 (가로, 세로 px): 설정 > [구역 제목 스타일 · 화면] 탭\n"),
    ("2) 창을 여는 크기",
     re.compile(r"_place_dialog\(self\.root, parent, 1140, 920\)"),
     lambda m: "_place_dialog(self.root, parent, *self.win_size)"),
    ("3) _snapshot 저장 항목",
     re.compile(r'(\n            )"year_range": list\(self\.year_range\),'),
     lambda m: m.group(0) + m.group(1) + '"win_size": list(self.win_size),'),
    ("4) load_settings 불러오기",
     re.compile(r"(\n            self\.year_range = \[yr\[0\], yr\[1\]\]\n)"),
     lambda m: m.group(1) + (
         "        # [설정] > [구역 제목 스타일 · 화면] 탭의 통합 출력 창 크기\n"
         "        ws = s.get(\"win_size\")\n"
         "        if (isinstance(ws, list) and len(ws) == 2 and all(isinstance(x, int) and not isinstance(x, bool) for x in ws)\n"
         "                and ReportSettingsMixin.WIN_MIN[0] <= ws[0] <= ReportSettingsMixin.WIN_MAX\n"
         "                and ReportSettingsMixin.WIN_MIN[1] <= ws[1] <= ReportSettingsMixin.WIN_MAX):\n"
         "            self.win_size = [ws[0], ws[1]]\n")),
]


def find_target(argv):
    if len(argv) > 1:
        return [os.path.abspath(argv[1])]
    here = os.path.dirname(os.path.abspath(__file__))
    found = []
    for root, dirs, files in os.walk(here):
        dirs[:] = [d for d in dirs if not (d.lower().startswith('_backup') or d.lower() in ('build', 'dist', '__pycache__', '.git'))]
        if 'ui_report.py' in files:
            found.append(os.path.join(root, 'ui_report.py'))
    return found


def patch(path):
    with open(path, 'r', encoding='utf-8', newline='') as f:
        raw = f.read()
    nl = '\r\n' if '\r\n' in raw else '\n'
    text = raw.replace('\r\n', '\n')
    if MARK in text:
        return 'already', "이미 고쳐져 있습니다. 바꾸지 않았습니다."
    if 'class ReportDialog' not in text:
        return 'skip', "ReportDialog 를 찾지 못했습니다. 바꾸지 않았습니다."
    new_text = text
    for label, rx, fn in EDITS:
        hits = rx.findall(new_text)
        if len(hits) != 1:
            return 'skip', (f"{label}: 예상한 모양을 {len(hits)}곳에서 찾았습니다(1곳이어야 함). 아무것도 바꾸지 않았습니다.\n"
                            "      이 ui_report.py 를 채팅에 올려 주시면 그 파일에 맞춰 다시 만들어 드립니다.")
        new_text = rx.sub(fn, new_text, count=1)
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
        print("ui_report.py 를 찾지 못했습니다. 위치를 직접 주세요:  python apply_report_winsize.py \"D:\\DDLApp\\ui\\ui_report.py\"")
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
