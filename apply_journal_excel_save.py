# -*- coding: utf-8 -*-
r"""apply_journal_excel_save.py - [일지 작성]의 저장이 "엑셀이 하나라도 켜져 있으면 막는" 방식에서
"저장할 파일(경로+파일명)이 열려 있을 때만 막는" 방식으로 바뀌도록 ui_journal.py 를 고친다.

바뀌는 동작
- 저장할 일지 파일과 같은 경로·같은 이름의 파일이 엑셀에서 열려 있으면: 저장 확인창 전에 안내하고 저장하지 않는다.
- 다른 엑셀 파일이 열려 있거나 엑셀이 켜져 있는 것은 상관없이 저장한다. (예전에는 "엑셀을 모두 닫고 다시 실행하라"며 막았다)
- 저장할 때 쓰는 엑셀은 사용자가 열어 둔 엑셀에 붙지 않고 별도로 새로 띄우고, 끝나면 그것만 종료한다. (열려 있는 다른 엑셀 창을 숨기거나 닫지 않는다)
- 저장할 파일이 읽기 전용이면 그 이유를 알려 준다. (예전에는 저장 끝에 알 수 없는 오류로 실패)
[주유 기록] 창은 바꾸지 않는다.

사용법 (일반 PowerShell, 프로그램을 완전히 종료한 상태에서):
    Set-Location -LiteralPath "D:\DDLApp"
    py -3 .\apply_journal_excel_save.py
    (ui_journal.py 위치를 직접 줄 수도 있다:  py -3 .\apply_journal_excel_save.py "D:\DDLApp\ui_journal.py")

고치는 곳 (ui_journal.py, 4곳)
  1) ask_journal 앞에 도우미 3개를 추가 (_save_blocker, _blocked_text, _OwnExcelHolder)
  2) 엑셀 보관 객체를 _OwnExcelHolder() 로 바꿈
  3) 저장 확인창 앞에 '저장할 파일이 열려 있는지' 점검을 추가
  4) 예전의 '엑셀이 켜져 있으면 막는' 점검(_prepare_excel)을 일지 저장에서 뺌
안전 확인: 4곳 모두 예상한 모양으로 딱 한 번씩 있을 때만 고친다. 이미 고쳐져 있으면 그대로 두고, 하나라도 다르면 아무것도 바꾸지 않고 알려 준다.
바꾸기 전에 ui_journal.py.bak_날짜시각 으로 복사해 두고, 바꾼 뒤 문법 검사를 해서 실패하면 되돌린다. 줄바꿈(CRLF/LF)과 BOM 은 그대로 유지한다.
"""
import os
import py_compile
import re
import shutil
import sys
import tempfile
from datetime import datetime

MARK = "def _save_blocker"

HELPERS = '# ---- 일지 저장 때의 엑셀 처리 (경로와 파일명이 같은 파일이 열려 있을 때만 막는다)\ndef _save_blocker(path):\n    """저장(덮어쓰기)하려는 파일이 막혀 있는지 본다. None = 저장 가능 / \'open\' = 엑셀 등 다른 프로그램이 열어 둠 / \'readonly\' = 읽기 전용.\n    파일이 아직 없으면(새로 만드는 일지) 막힌 것이 없다. 경로와 파일명이 같은 파일만 보므로, 다른 엑셀 파일이 열려 있는 것은 상관없다."""\n    if not os.path.exists(path):\n        return None\n    try:\n        with open(path, \'r+b\'):\n            pass\n    except PermissionError as e:\n        if getattr(e, \'winerror\', None) in (32, 33):               # 다른 프로그램(엑셀)이 그 파일을 열어 두고 있음\n            return \'open\'\n        return \'readonly\' if not os.access(path, os.W_OK) else \'open\'\n    except OSError:\n        return None\n    return None\n\n\ndef _blocked_text(blocked):\n    """blocked = [(경로, \'open\'|\'readonly\'), ...] -> 사용자에게 보일 안내 문구"""\n    opened = [p for p, why in blocked if why == \'open\']\n    ro = [p for p, why in blocked if why == \'readonly\']\n    parts = []\n    if opened:\n        parts.append("저장할 일지 파일이 엑셀(또는 다른 프로그램)에서 열려 있습니다.\\n" + "\\n".join(opened)\n                     + "\\n\\n그 파일을 닫은 뒤 [일지 저장]을 다시 눌러 주세요.\\n(경로와 파일명이 같은 파일만 해당합니다. 다른 엑셀 파일이 열려 있는 것은 상관없습니다)")\n    if ro:\n        parts.append("읽기 전용 파일이라 덮어쓸 수 없습니다.\\n" + "\\n".join(ro) + "\\n\\n파일의 읽기 전용 속성을 풀거나 다른 이름으로 저장하세요.")\n    return "\\n\\n".join(parts)\n\n\nclass _OwnExcelHolder(fillup_io.ExcelHolder):\n    """일지 저장용 엑셀: 사용자가 열어 둔 엑셀에 붙지 않고 별도의 엑셀을 새로 띄워 쓰고, 끝나면 우리가 띄운 엑셀만 종료한다.\n    (그래서 다른 엑셀 파일이 열려 있어도 그 창을 숨기거나 닫지 않는다. 미리보기(DRY_RUN)가 쓰는 별도 엑셀 방식과 같다)"""\n\n    @property\n    def app(self):\n        if self._session is None:\n            old = settings.DRY_RUN\n            settings.DRY_RUN = True                                 # ExcelSession 이 별도 엑셀(DispatchEx)을 띄우는 쪽을 쓰게 한다 (처음 띄울 때만)\n            try:\n                return super().app\n            finally:\n                settings.DRY_RUN = old\n        return super().app\n\n'

GATE_NEW = '        blocked = [(f[\'target_path\'], _save_blocker(f[\'target_path\'])) for f in plan[\'files\']]      # 저장할 파일(경로+파일명)이 열려 있는지만 본다\n        blocked = [(p, why) for p, why in blocked if why]\n        if blocked:\n            messagebox.showwarning("일지작성 - 저장할 수 없습니다", _blocked_text(blocked), parent=dlg); return\n'

EDITS = [
    ("1) 도우미 추가", re.compile(r"\ndef ask_journal\(parent=None\):"),
     lambda m: "\n" + HELPERS + "\ndef ask_journal(parent=None):"),
    ("2) 엑셀 보관 객체", re.compile(r"    holder = fillup_io\.ExcelHolder\(\)"),
     lambda m: "    holder = _OwnExcelHolder()                                        # 사용자가 열어 둔 엑셀에 붙지 않는 별도 엑셀"),
    ("3) 저장 전 점검 추가",
     re.compile(r"(        if plan\['errors'\]:\n            messagebox\.showerror\(\"일지작성 - 저장할 수 없습니다\", \"\\n\"\.join\(plan\['errors'\]\), parent=dlg\); return\n)"),
     lambda m: m.group(1) + GATE_NEW),
    ("4) 예전 엑셀 점검 제거",
     re.compile(r"        if not holder\.alive and settings\.EXCEL_SAFETY_CHECK and not _prepare_excel\(dlg\): return\n"),
     lambda m: "        # (예전의 '엑셀이 켜져 있으면 막는' 점검은 일지 저장에서 뺐다: 위에서 저장할 파일이 열려 있는지만 본다)\n"),
]


def find_target(argv):
    if len(argv) > 1:
        return [os.path.abspath(argv[1])]
    here = os.path.dirname(os.path.abspath(__file__))
    found = []
    for root, dirs, files in os.walk(here):
        dirs[:] = [d for d in dirs if not (d.lower().startswith('_backup') or d.lower() in ('build', 'dist', '__pycache__', '.git'))]
        if 'ui_journal.py' in files:
            found.append(os.path.join(root, 'ui_journal.py'))
    return found


def patch(path):
    with open(path, 'r', encoding='utf-8', newline='') as f:
        raw = f.read()
    nl = '\r\n' if '\r\n' in raw else '\n'
    text = raw.replace('\r\n', '\n')
    if MARK in text:
        return 'already', "이미 고쳐져 있습니다. 바꾸지 않았습니다."
    if 'def ask_journal' not in text:
        return 'skip', "ask_journal 을 찾지 못했습니다. 바꾸지 않았습니다."
    new_text = text
    for label, rx, fn in EDITS:
        hits = rx.findall(new_text)
        if len(hits) != 1:
            return 'skip', (f"{label}: 예상한 모양을 {len(hits)}곳에서 찾았습니다(1곳이어야 함). 아무것도 바꾸지 않았습니다.\n"
                            "      이 ui_journal.py 를 채팅에 올려 주시면 그 파일에 맞춰 다시 만들어 드립니다.")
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
        print("ui_journal.py 를 찾지 못했습니다. 위치를 직접 주세요:  py -3 .\\apply_journal_excel_save.py \"D:\\DDLApp\\ui_journal.py\"")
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
