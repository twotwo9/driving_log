# -*- coding: utf-8 -*-
"""excel_io.py - 엑셀(COM) 읽기/쓰기와 엑셀 실행 감지

[역할] - ExcelSession : 엑셀을 한 번만 띄워 재사용하며 일지 읽기/쓰기 (미리보기에서는 별도 엑셀을 따로 띄움)
       - _prepare_excel : 실행 전에 엑셀이 열려 있는지 감지하고 안내/정리
       - 엑셀 프로세스(PID) 찾기·종료 도우미
[이 파일을 고치는 경우] 엑셀을 다루는 방식(읽기/쓰기 셀, 엑셀 감지·종료)을 바꿀 때.
[불러다 쓰는 파일] engine.py, main.py
[이 파일이 부르는 파일] settings.py 만
"""
import os
import re
import shutil
import sys
import time
import settings


try:
    import win32com.client as win32      # 엑셀 COM (Windows + 엑셀 설치 필요)
except ImportError:                      # 다른 환경에서 문법/로직만 점검할 때를 위해 허용
    win32 = None


def _clean_gen_py(ex):
    """win32com 의 gen_py 캐시가 깨졌을 때('... has no attribute CLSIDToClassMap') 그 캐시 폴더를 지우고 메모리의 모듈 기록도 지운다.
    메시지에서 깨진 폴더 이름을 알 수 있으면 그것만, 모르면 gen_py 안의 폴더를 모두 지운다. 다시 부르면 win32com 이 새로 만든다."""
    import win32com
    gen = getattr(win32com, '__gen_path__', '') or ''
    m = re.search(r'win32com\.gen_py\.([\w\-]+)', str(ex))
    name = m.group(1) if m else None
    for k in [k for k in list(sys.modules) if k.startswith('win32com.gen_py') and (name is None or k.startswith('win32com.gen_py.' + name))]:
        sys.modules.pop(k, None)
    if gen and os.path.isdir(gen):
        targets = [os.path.join(gen, name)] if name else [os.path.join(gen, d) for d in os.listdir(gen) if os.path.isdir(os.path.join(gen, d)) and d != '__pycache__']
        for d in targets:
            shutil.rmtree(d, ignore_errors=True)
    try:
        win32.gencache.is_readonly = False
    except Exception:
        pass


def _make_excel(separate):
    """엑셀 COM 개체를 만든다. separate=True 이면 사용자가 열어 둔 엑셀에 붙지 않고 별도의 엑셀을 새로 띄운다.
    gen_py 캐시가 깨져 AttributeError(CLSIDToClassMap)가 나면 캐시를 지우고 한 번 더 시도하고, 그래도 안 되면 캐시를 쓰지 않는 방식(late binding)으로 만든다."""
    def build():
        return win32.DispatchEx('Excel.Application') if separate else win32.gencache.EnsureDispatch('Excel.Application')
    try:
        return build()
    except AttributeError as ex:
        print(f"[경고] 엑셀 COM 캐시(gen_py)가 손상되어 지우고 다시 만듭니다: {ex}")
        _clean_gen_py(ex)
    try:
        return build()
    except Exception as ex2:
        print(f"[경고] 캐시를 다시 만들어도 실패해 캐시 없이 엑셀을 연결합니다: {ex2}")
    import pythoncom
    import win32com.client.dynamic as dyn
    return dyn.Dispatch(pythoncom.new('Excel.Application')) if separate else dyn.Dispatch('Excel.Application')


_OWNED_EXCEL_PIDS = set()          # 이 프로그램이 띄운 엑셀의 PID. 나중에 남아 있으면 "우리 것"으로 확신하고 묻지 않고 정리한다.


# =====================================================================
# 7. 엑셀(COM) 세션 - 실행 전체에서 인스턴스 1개만 사용
# =====================================================================
class ExcelSession:
    """엑셀을 한 번만 띄우고 계속 재사용한다. (파일마다 새로 띄우는 것보다 훨씬 빠름)
    읽기도 COM 으로 해서, 저장 전 수식이라 openpyxl 이 값을 못 읽는 문제를 없앤다."""

    def __enter__(self):
        if win32 is None:
            raise RuntimeError("pywin32(win32com)가 없어 엑셀을 제어할 수 없습니다.")
        self._before = _excel_pids()                                   # 시작 전 실행 중이던 엑셀 프로세스
        if settings.DRY_RUN:
            # 미리보기: 사용자가 열어 둔 엑셀에 붙지 않고 별도의 엑셀을 새로 띄워 읽기만 한다. (열려 있는 엑셀·파일은 건드리지 않음)
            self.app = _make_excel(True)
        else:
            self.app = _make_excel(False)
        self.app.Visible = False
        self.app.DisplayAlerts = False
        after = _excel_pids()
        new = (after - self._before) if (self._before is not None and after is not None) else None
        # 새로 생긴 프로세스가 우리 엑셀. 새 프로세스가 없으면 이미 실행 중이던 엑셀에 붙은 것이므로 종료하지 않는다.
        self._owned = True if new is None else bool(new)
        if settings.DRY_RUN:
            self._owned = True                                          # 미리보기는 항상 별도로 띄운 엑셀이므로 끝날 때 반드시 종료한다
        pid = next(iter(new)) if new and len(new) == 1 else None
        if pid is None and self._owned:
            pid = _pid_from_excel_hwnd(self.app)                        # 프로세스 목록으로 못 찾으면 엑셀 창 핸들로 찾는다
        self._pid = pid
        if pid:
            _OWNED_EXCEL_PIDS.add(pid)
        if new:
            _OWNED_EXCEL_PIDS.update(new)
        return self

    def __exit__(self, *exc):
        """우리가 띄운 엑셀을 확실히 종료한다. (COM 참조를 놓고, 프로세스가 끝날 때까지 기다리고, 남으면 그 프로세스만 강제 종료)"""
        app, pid, owned, before = self.app, self._pid, self._owned, self._before
        self.app = None                                                # 이 객체가 엑셀 COM 을 붙잡고 있지 않도록
        if owned:
            try:
                app.DisplayAlerts = False
                app.Quit()
            except Exception:
                pass
        app = None
        import gc
        gc.collect()                                                   # 남은 COM 참조 정리 (참조가 남으면 엑셀 프로세스가 안 끝날 수 있음)
        if owned:
            if pid:
                _ensure_process_gone(pid)
            # pid 를 못 찾았거나 엑셀이 여러 개 생긴 경우: 시작 이후 새로 생겼고 화면에 창이 없는 엑셀도 정리 (사용자가 연 엑셀은 창이 있으므로 제외)
            now = _excel_pids()
            if before is not None and now is not None:
                extra = (now - before) - {pid} - _excel_window_pids()
                for p in extra:
                    _ensure_process_gone(p, timeout=3.0)
        return False

    def read_destinations(self, path, start_coord):
        """목적지 열을 시작 셀부터 빈 칸 전까지 읽어서 [(행, 문자열)] 로 반환."""
        m = re.match(r"([A-Z]+)(\d+)", start_coord, re.I)
        if not m:
            raise ValueError(f"목적지 셀 주소 형식 오류: {start_coord}")
        col, row = m.group(1), int(m.group(2))
        wb = self.app.Workbooks.Open(path, ReadOnly=True)
        try:
            ws = wb.ActiveSheet
            out = []
            while row <= 100:                    # 안전장치: 최대 100행
                v = ws.Range(f"{col}{row}").Value
                if v is None or str(v).strip() == '':
                    break
                out.append((row, str(v).strip()))
                row += 1
            return out
        finally:
            wb.Close(SaveChanges=False)

    def read_cell(self, path, coord):
        """셀 하나 읽기 (없거나 빈 값이면 None)."""
        wb = self.app.Workbooks.Open(path, ReadOnly=True)
        try:
            v = wb.ActiveSheet.Range(coord).Value
            return None if v is None or str(v).strip() == '' else v
        finally:
            wb.Close(SaveChanges=False)

    def write_log(self, tf):
        """일지 1개에 계산값을 기록하고 저장."""
        wb = self.app.Workbooks.Open(tf['path'])
        try:
            ws = wb.ActiveSheet
            c = settings.CELL_MAPPING
            ws.Range(c['전일누계']).Value = tf['전일누계']
            ws.Range(c['금일누계']).Value = tf['금일누계']
            ws.Range(c['운행계']).Value = tf['운행계']
            ws.Range(settings.TODAY_KM_COPY_CELL).Value = tf['금일누계']
            ws.Range(c['전일잔량']).Value = tf['전일잔량']
            ws.Range(c['급유량']).Value = tf['급유량']
            ws.Range(c['소비량']).Value = tf['소비량']
            ws.Range(c['잔량']).Value = tf['잔량']
            for k in ('전일잔량', '소비량', '잔량'):
                ws.Range(c[k]).NumberFormat = "0.0"
            if tf['급유량'] != "":
                ws.Range(c['급유량']).NumberFormat = "0.0"
            for k in ('전일누계', '금일누계', '운행계'):
                ws.Range(c[k]).NumberFormat = "0"
            wb.Save()
            wb.Close(SaveChanges=True)
        except Exception:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
            raise


def _run_quiet(cmd, timeout=8):
    """콘솔 창이 깜박이지 않게 외부 명령을 실행하고 출력 문자열을 반환한다. 실패하면 None."""
    try:
        import subprocess
        kw = {'creationflags': 0x08000000} if sys.platform == 'win32' else {}
        out = subprocess.run(cmd, capture_output=True, timeout=timeout, **kw)
        return out.stdout.decode('cp949', errors='ignore')
    except Exception:
        return None


def _excel_pids():
    """실행 중인 EXCEL.EXE 의 PID 집합. 확인할 수 없으면 None."""
    txt = _run_quiet(['tasklist', '/FI', 'IMAGENAME eq EXCEL.EXE', '/FO', 'CSV', '/NH'])
    if txt is None:
        return None
    import csv
    pids = set()
    for row in csv.reader(txt.splitlines()):
        if len(row) >= 2 and row[0].upper() == 'EXCEL.EXE' and row[1].isdigit():
            pids.add(int(row[1]))
    return pids


def _excel_window_pids():
    """화면에 보이는 엑셀 창(XLMAIN)을 가진 프로세스의 PID 집합. (창 없이 백그라운드로 남은 엑셀과 구분하기 위함)"""
    pids = set()
    try:
        import ctypes
        from ctypes import wintypes
        user32 = ctypes.windll.user32
        proc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

        def _cb(hwnd, _lparam):
            buf = ctypes.create_unicode_buffer(64)
            user32.GetClassNameW(hwnd, buf, 64)
            if buf.value == 'XLMAIN' and user32.IsWindowVisible(hwnd):
                pid = wintypes.DWORD()
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                pids.add(pid.value)
            return True
        user32.EnumWindows(proc(_cb), 0)
    except Exception:
        pass
    return pids


def _pid_from_excel_hwnd(app):
    """엑셀 COM 객체의 창 핸들(Application.Hwnd)로 그 엑셀의 프로세스 PID 를 찾는다. 실패하면 None."""
    try:
        import ctypes
        from ctypes import wintypes
        pid = wintypes.DWORD()
        ctypes.windll.user32.GetWindowThreadProcessId(int(app.Hwnd), ctypes.byref(pid))
        return pid.value or None
    except Exception:
        return None


def _kill_pid(pid):
    _run_quiet(['taskkill', '/F', '/PID', str(pid)])


def _ensure_process_gone(pid, timeout=8.0):
    """pid 프로세스가 끝날 때까지 기다리고, 끝나지 않으면 그 프로세스만 강제 종료한다."""
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        pids = _excel_pids()
        if pids is None or pid not in pids:
            _OWNED_EXCEL_PIDS.discard(pid)
            return
        time.sleep(0.4)
    _kill_pid(pid)
    _OWNED_EXCEL_PIDS.discard(pid)


def _open_excel_names():
    """이미 실행 중인 엑셀에 열려 있는 통합 문서 이름 목록 (확인 불가면 [])."""
    try:
        if win32 is not None:
            app = win32.GetActiveObject('Excel.Application')
            return [str(wb.Name) for wb in app.Workbooks]
    except Exception:
        pass
    return []


def _prepare_excel(parent=None):
    """처리 시작 전 엑셀 점검. True = 그대로 실행 / False = 메인 화면(기본 설정 창)으로 돌아감.
    - 엑셀이 없거나 감지할 수 없음 -> 바로 실행
    - 이 프로그램이 이전 처리에서 띄웠다가 남은 엑셀 -> 묻지 않고 정리
    - 화면에 열려 있는 엑셀이 있음 -> "닫고 다시 실행하세요" 안내 후 메인 화면으로
    - 그 밖에 창 없이 백그라운드에만 남은 엑셀 -> 종료할지 물어보고, 종료하면 바로 실행"""
    deadline = time.monotonic() + settings.EXCEL_CLOSE_WAIT_SEC
    while True:                                   # 창 없는 엑셀은 방금 닫혀 종료되는 중일 수 있으니 잠시 기다려 본다
        pids = _excel_pids()
        visible = (pids & _excel_window_pids()) if pids else set()
        if not pids or visible or time.monotonic() >= deadline:
            break
        time.sleep(0.5)
    if pids is not None:
        _OWNED_EXCEL_PIDS.intersection_update(pids)       # 이미 사라진 PID 는 기록에서 제거 (PID 재사용 오판 방지)
    if not pids:                                  # 없음(set()) 또는 감지 불가(None)
        return True

    mine = (pids - visible) & _OWNED_EXCEL_PIDS   # 우리가 띄웠다가 남은 (창 없는) 엑셀
    if mine:
        for p in mine:
            _kill_pid(p)
            _OWNED_EXCEL_PIDS.discard(p)
        print(f"[안내] 이전 처리에서 남은 엑셀 {len(mine)}개(PID {', '.join(map(str, sorted(mine)))})를 정리했습니다.")
        time.sleep(0.8)
        pids = _excel_pids()
        if not pids:
            return True
        visible = pids & _excel_window_pids()
    hidden = pids - visible
    diag = ", ".join(f"PID {p}({'창 있음' if p in visible else '창 없음'})" for p in sorted(pids))
    names = _open_excel_names() if visible else []

    def warn(msg):
        print("[경고] " + msg.replace("\n\n", " ").replace("\n", " "))
        if parent is not None:
            try:
                from tkinter import messagebox
                messagebox.showwarning("엑셀 실행 중 [엑셀 창을 모두 닫고 실행 하세요]", msg, parent=parent)
            except Exception:
                pass

    if visible:
        detail = ("열려 있는 엑셀 파일: " + ", ".join(names)) if names else f"열려 있는 엑셀 창이 {len(visible)}개 있습니다."
        warn(f"엑셀이 실행 중입니다.\n{detail}\n\n열려 있는 엑셀을 모두 닫은 뒤 [실행]을 다시 눌러 주세요.\n\n(감지된 엑셀: {diag})")
        return False

    # 창 없이 남은 엑셀만 있는 경우
    ask = (f"화면에는 보이지 않지만 백그라운드에 엑셀 프로그램이 {len(hidden)}개 남아 있습니다.\n"
           f"(감지된 엑셀: {diag})\n"
           "(이 프로그램이 띄운 것이 아니라면, 저장하지 않은 내용이 사라질 수 있습니다.)\n\n"
           "이 엑셀을 종료하고 실행할까요?\n[예] 종료 후 실행   [아니요] 메인 화면으로 돌아가기")
    if parent is not None:
        try:
            from tkinter import messagebox
            agree = bool(messagebox.askyesno("백그라운드 엑셀", ask, parent=parent, icon='warning', default='no'))
        except Exception:
            agree = False
    else:
        try:
            agree = input(ask + "\n(y/n): ").strip().lower() in ('y', 'yes', '예')
        except (EOFError, RuntimeError, OSError):
            agree = False
    if not agree:
        print("[안내] 백그라운드 엑셀을 종료하지 않아 처리를 시작하지 않습니다.")
        return False
    for p in hidden:
        _kill_pid(p)
    time.sleep(1.0)
    left = _excel_pids()
    if left:
        warn("백그라운드 엑셀을 종료하지 못했습니다. 작업 관리자에서 EXCEL.EXE 를 종료한 뒤 다시 실행해 주세요.")
        return False
    print(f"[안내] 백그라운드에 남아 있던 엑셀 {len(hidden)}개를 종료했습니다.")
    return True
