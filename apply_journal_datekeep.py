# -*- coding: utf-8 -*-
r"""apply_journal_datekeep.py - [일지 작성] 창에서 입력한 내용이 있는데 날짜(또는 차량)를 바꾸면, 지우기 전에 묻도록 ui_journal.py 를 고친다. (v3)

묻는 창:  [예] 입력한 내용을 그대로 두고 날짜만 바꿈  /  [아니오] 지우고 새 날짜 내용 불러오기(예전 동작)  /  [취소] 원래대로
- v1/v2 를 이미 적용했다면 이 프로그램이 v3 로 올려 준다. v3: 차량번호 직접 입력, 일지 파일 없음 등에서도 지킨다.
- 처리 내용을 ui_journal.py 와 같은 폴더의 journal_datekeep.log 에 남긴다. (행의 글은 기록하지 않음)

사용법:  Set-Location -LiteralPath "D:\DDLApp"  ->  py -3 .\apply_journal_datekeep.py
안전 확인: 예상한 모양으로 딱 한 번씩 있을 때만 고친다. 이미 v3 면 그대로 두고, 하나라도 다르면 아무것도 바꾸지 않고 알려 준다.
바꾸기 전에 ui_journal.py.bak_날짜시각 으로 복사해 두고, 바꾼 뒤 문법 검사를 해서 실패하면 되돌린다. 줄바꿈(CRLF/LF)과 BOM 은 그대로 유지한다.
"""
import os
import py_compile
import re
import shutil
import sys
import tempfile
from datetime import datetime

MARK_V1 = "def has_unsaved"
MARK_V3 = "def _dk_log"

NEW_BLOCK = '    def _dk_log(msg):\n        """날짜 변경 처리 기록(journal_datekeep.log, 이 파일과 같은 폴더). 확인창이 왜 안 뜨는지 알아낼 때만 쓰며, 실패해도 무시한다."""\n        try:\n            with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), \'journal_datekeep.log\'), \'a\', encoding=\'utf-8\') as f:\n                f.write(time.strftime(\'%Y-%m-%d %H:%M:%S \') + msg + \'\\n\')\n        except Exception:\n            pass\n    def snap():\n        """지금 입력 내용의 지문(행 + 차량·승차자·운전원 + 시간 입력). 저장·불러오기 직후의 지문과 비교해 \'손댄 내용\'이 있는지 알아낸다."""\n        return (tuple(all_rows()), tget(t_car), tget(t_rider), tget(t_driver), repr(tman), repr(tdef))\n    def mark_clean():\n        """지금 상태를 \'저장했거나 불러온 그대로\'로 기록하고, 이 내용이 속한 (차량, 날짜)(shown)도 기억한다.\n        차량번호가 아직 비어 있어도(직접 입력할 예정) 날짜는 기억한다. (기준 일지를 못 찾아 state[\'key\'] 가 비어 있어도 \'어느 날짜의 내용인지\' 알 수 있게)"""\n        try:\n            state[\'clean\'] = snap()\n            sd = cur_date()\n            if sd is not None: state[\'shown\'] = (cb_car.get().strip(), sd)\n        except tk.TclError: pass\n    def has_unsaved():\n        """저장하거나 불러온 뒤 손댄 입력(행)이 남아 있는가. 행이 모두 비어 있으면 False."""\n        if rows_empty(): return False\n        base = state.get(\'clean\')\n        return base is None or snap() != base\n    asking = {\'on\': False}                                          # 확인창이 떠 있는 동안 날짜 칸의 포커스 이동 등으로 같은 확인창이 또 뜨지 않게\n    def apply_date_change():\n        """차량번호·날짜가 바뀌면 그 날짜의 일지 내용(있으면)으로 자동 갱신한다.\n        단, 저장하지 않은 입력이 있으면 지우기 전에 묻는다: [예] 입력한 내용을 두고 날짜만 바꿈 / [아니오] 지우고 새 날짜 내용 불러오기 / [취소] 원래대로.\n        기준 일지가 없어서(일지 파일 없음, 차량 폴더 없음) state[\'key\'] 가 비어 있는 때, 차량번호를 직접 입력해 고른 이벤트가 없던 때에도 같은 방식으로 지킨다."""\n        if asking[\'on\']: return\n        try:\n            car, d = cb_car.get().strip(), normalize_date()\n            if not car or d is None or state[\'key\'] == (car, d):\n                _dk_log(f"건너뜀 car={car!r} date={d} key={state[\'key\']} shown={state.get(\'shown\')}"); return\n            if state[\'key\'] is None and state.get(\'shown\') == (car, d) and has_unsaved():   # 같은 날짜를 다시 확인하는 것뿐이면 입력을 지우지도 다시 읽지도 않는다\n                _dk_log(f"같은 날짜 재확인: 입력 보호 car={car!r} date={d}"); return\n            base = state[\'key\'] or state.get(\'shown\')                # 지금 입력 내용이 속한 (차량, 날짜)\n            unsaved = has_unsaved()\n            _dk_log(f"처리 car={car!r} date={d} key={state[\'key\']} shown={state.get(\'shown\')} base={base} unsaved={unsaved} rows_empty={rows_empty()}")\n            keep = False\n            if unsaved and base != (car, d):\n                old_car, old_d = base if base is not None else (\'\', d)\n                old_txt, new_txt = old_d.strftime(\'%Y-%m-%d\'), d.strftime(\'%Y-%m-%d\')\n                what = (f"날짜를 {old_txt} -> {new_txt} 로 바꾸려고 합니다." if car == old_car\n                        else f"차량번호 {old_car or \'(비어 있음)\'} -> {car}, 날짜 {old_txt} -> {new_txt} 로 바꾸려고 합니다.")\n                asking[\'on\'] = True\n                try:\n                    ans = messagebox.askyesnocancel("일지작성 - 날짜 변경",\n                        f"입력해 둔 내용이 있고, 아직 저장하지 않았습니다.\\n{what}\\n\\n"\n                        f"[예]  입력한 내용을 그대로 두고 {new_txt} 로 바꿉니다. (이 날짜로 저장할 수 있음)\\n"\n                        f"[아니오]  입력한 내용을 지우고 {new_txt} 일지 내용을 불러옵니다.\\n"\n                        f"[취소]  {old_txt} 로 되돌립니다.", icon=\'warning\', parent=dlg)\n                finally:\n                    asking[\'on\'] = False\n                _dk_log(f"확인창 답={ans}")\n                if ans is None:\n                    if old_car: cb_car.set(old_car)                 # 원래 차량번호가 비어 있었다면(직접 입력 중) 입력한 차량번호는 그대로 둔다\n                    set_entry(e_date, old_txt)\n                    status_var.set(f"날짜 변경을 취소하고 {old_txt} 로 되돌렸습니다.")\n                    return\n                keep = bool(ans)\n            if keep:\n                hdr = (tget(t_car), tget(t_rider), tget(t_driver)) if (base is None or car == base[0] or not base[0]) else None\n                state[\'shown\'] = (car, d)\n                refresh_sources()                                   # 입력한 행은 그대로 두고 새 날짜의 기준 일지·같은 이름 파일 여부만 확인\n                if hdr:                                             # 같은 차량이면 입력해 둔 차량·승차자·운전원 칸도 그대로 둔다\n                    tset(t_car, hdr[0]); tset(t_rider, hdr[1]); tset(t_driver, hdr[2])\n                refresh_time_cells(); refresh_preview()\n                status_var.set(f"입력한 내용을 그대로 두고 {d.strftime(\'%Y-%m-%d\')} 로 바꿨습니다. 저장하면 이 날짜 일지로 저장됩니다.")\n                return\n            pages[:] = [[(\'\', \'\')] * n]\n            state[\'names\'] = None\n            tdef[\'dep\'], tdef[\'arr\'] = journal_io.cfg(\'JOURNAL_DEP_DEFAULT\'), journal_io.cfg(\'JOURNAL_ARR_DEFAULT\')\n            tman[\'dep\'] = tman[\'arr\'] = None\n            show_page(0)\n            status_var.set(\'\')\n            refresh_sources(force=True)\n            mark_clean()\n        except tk.TclError as e:\n            _dk_log(f"TclError: {e}")\n        except Exception:\n            import traceback\n            _dk_log("오류: " + traceback.format_exc())\n            raise'

BLOCK_V1 = re.compile(r"    def apply_date_change\(\):\n.*?(?=\n    date_job = \{'id': None\})", re.S)
BLOCK_UP = re.compile(r"    def (?:_dk_log|snap)\(.*?\n.*?(?=\n    date_job = \{'id': None\})", re.S)
EDITS_NEW = [
    ("1) apply_date_change 함수", BLOCK_V1, lambda m: NEW_BLOCK),
    ("2) on_save 끝",
     re.compile(r"(\n        state\['names'\] = \[os\.path\.basename\(p\) for p in paths\][^\n]*\n        refresh_preview\(\)\n)"),
     lambda m: m.group(1) + "        mark_clean()                                                               # 저장한 그대로 기록: 이후 손대지 않으면 날짜를 바꿀 때 묻지 않는다\n"),
    ("3) 처음 열 때",
     re.compile(r"(\n    if cb_car\.get\(\): set_next_date\(\); refresh_sources\(\)\n)"),
     lambda m: m.group(1) + "    mark_clean()                                                              # 처음 불러온 내용을 '불러온 그대로'로 기록\n"),
]
EDITS_UPGRADE = [("1) v1/v2 -> v3 (snap ~ apply_date_change)", BLOCK_UP, lambda m: NEW_BLOCK)]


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
    if MARK_V3 in text and MARK_V1 in text:
        return 'already', "이미 v3 로 고쳐져 있습니다. 바꾸지 않았습니다."
    if 'def ask_journal' not in text:
        return 'skip', "ask_journal 을 찾지 못했습니다. 바꾸지 않았습니다."
    upgrade = MARK_V1 in text
    new_text = text
    for label, rx, fn in (EDITS_UPGRADE if upgrade else EDITS_NEW):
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
    return 'patched', ("이전 판을 v3 로 올렸습니다" if upgrade else "고쳤습니다") + f". (원본 보관: {bak})"


def main():
    paths = find_target(sys.argv)
    if not paths:
        print("ui_journal.py 를 찾지 못했습니다. 위치를 직접 주세요:  py -3 .\\apply_journal_datekeep.py \"D:\\DDLApp\\ui_journal.py\"")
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
