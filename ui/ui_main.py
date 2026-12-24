# -*- coding: utf-8 -*-
"""ui_main.py - 첫 화면 (실행 설정 창)

[역할] - ask_runtime_settings : 프로그램의 주 창. 실행 옵션 표(표 안의 [구간 조회로 입력]·[운행거리 고정] 단추 포함), 경로 입력/화면 설정/주유 기록/일지 작성/종료 단추, [처리 차량] 줄 '기본값' 칸의 [계산 실행] 단추.
         (예전의 '실행구간 날짜 설정'·'날짜 마지막 구간 갱신' 두 항목은 표에서 뺐다: 그 자리에 [구간 조회로 입력]·[운행거리 고정] 단추를 두었고, 두 설정은 항상 꺼진 값으로 고정된다 - _HIDDEN_FIXED)
         ([주유 기록]은 차량·날짜(달력)·ODO 를 입력해 운행거리 엑셀에 기록하는 창을 연다 - on_fillup / ui_fillup.py)
         ([통합 출력]은 일지 xlsx 전체 시트를 읽어 결과 엑셀 한 파일로 모으는 창을 연다. 출력 차량 목록은 [처리 차량]과 같은 목록(valid_cars)을 자동으로 넘긴다 - on_report / ui_report.py)
         ([일지 작성]은 차량·날짜를 정하고 용무·목적지 12칸을 직접 입력해 새 차량운행일지 파일을 만드는 창을 연다 - on_journal / ui_journal.py)
         ([구간 조회로 입력]은 [운행거리 고정] 창을 거치지 않고 구간 조회 창을 곧바로 연다 - on_ok('period') / _period_first)
         ([계산 실행]은 실수로 누르는 일이 없도록 한 번 더 '실행할까요?' 하고 물은 뒤 실행한다 - on_ok('run'))
         (고정값 차량이 '처리 차량' 선택에 없으면 이번 실행에만 처리 차량에 추가한다 - _add_pinned_cars, 메인 화면으로 돌아오면 원래 선택으로 복원)
         [계산 실행]을 누르면 값을 settings 에 적용·저장하고 ('run' | 'pin' | 'rebuild' | 'cancel', 고정값) 을 돌려준다.
         처리가 끝나도 이 창은 뒤에 남아 있다가 resume() 으로 다시 활성화된다.
[이 파일을 고치는 경우] 첫 화면의 배치, 단추, 안내 문구, 실행 흐름을 바꿀 때.
[불러다 쓰는 파일] main.py
[이 파일이 부르는 파일] ui_paths, ui_pin, ui_fillup, ui_journal, ui_report, ui_screen, settings, specs, storage, engine, winutil, widgets
"""
import re
from datetime import datetime
import settings
import env_store
from engine import parse_mileage_data
from specs import BTN_DEFAULT_BG, BTN_DEFAULT_FG, SETTING_SPECS, _SETTING_DEFAULTS, _setting_to_text, _text_to_setting, parse_pin_date
from storage import _read_config, _save_settings, _set_paths, _delete_run_date_entries, _run_date_entries, load_run_date_history
from ui_fillup import ask_fillup
from ui_journal import ask_journal
from ui_paths import _PATH_SAVE_MSG, ask_paths
from ui_pin import PIN_BACK, PIN_CANCEL, ask_pinned_values
from ui_report import ask_report
from ui_screen import ask_screen_options
from widgets import _CarPicker, _CheckValue, _pick_run_date
# 메인 화면 표에서 뺀 설정 항목: 화면에는 없고 값은 항상 '꺼짐'(날짜 없음 / V 해제)으로 고정한다. 그 자리(같은 줄)에는 아래 단추를 둔다.
_HIDDEN_FIXED = {'FORCE_PERIOD_DATE': '', 'REPROCESS_LAST_PERIOD': 'False'}
_HIDDEN_BUTTON = {'FORCE_PERIOD_DATE': ('구간 조회로 입력', 'period'), 'REPROCESS_LAST_PERIOD': ('운행거리 고정', 'pin')}     # 줄 -> (단추 이름, on_ok 에 넘길 동작)


def _move_row_after(specs, name, after):
    """표(설정 항목 목록)에서 name 줄을 after 줄 바로 아래로 옮긴 새 목록. 항목이 없으면 그대로. (specs.py 의 순서는 바뀌지 않고, 이 화면에 나오는 순서만 바뀐다)"""
    names = [s[0] for s in specs]
    if name not in names or after not in names:
        return list(specs)
    item = specs[names.index(name)]
    rest = [s for s in specs if s[0] != name]
    k = [s[0] for s in rest].index(after)
    return rest[:k + 1] + [item] + rest[k + 1:]


SETTING_SPECS = _move_row_after(SETTING_SPECS, 'BASE_SEED', 'REPROCESS_LAST_PERIOD')     # [난수 시드(BASE_SEED)] 줄을 [운행거리 고정] 단추 줄 바로 아래로

# '처리 차량'은 처음에 비어 있다(아무 차량도 고르지 않음). [계산 실행]은 차량을 고른 뒤에만 되고, [구간 조회로 입력]·[운행거리 고정]은 비어 있으면 예전의 '전체'처럼 동작한다.
# 창을 다시 만들 때(화면 설정 확인 등)에도 고른 차량이 유지되도록 마지막 선택 글자를 여기에 기억한다.
_CARS_TEXT = {'v': ''}

# 난수 시드부터 마지막 설정 항목까지는 실수로 값을 바꾸지 않도록 처음에 잠가 둔다. 표 맨 아래 오른쪽 끝([실행 전 엑셀 창이 열려 있는지 감지] 줄의 오른쪽 끝)의
# [설정 비활성화] v 표시가 있는 동안 잠겨 있고, v 표시를 해제해야 값을 고칠 수 있다. ('실행 전 엑셀 창이 열려 있는지 감지' 칸은 표 밖 항목이라 잠그지 않는다)
_LOCK_AT = [s[0] for s in SETTING_SPECS].index('BASE_SEED') if any(s[0] == 'BASE_SEED' for s in SETTING_SPECS) else len(SETTING_SPECS)


def _shade(hexv, amount=0.12):
    """단추를 누를 때·올릴 때 보이는 색: 바탕이 밝으면 조금 어둡게, 어두우면 조금 밝게."""
    h = hexv.lstrip('#')
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    lum = 0.299 * r + 0.587 * g + 0.114 * b
    k = -amount if lum > 128 else amount
    f = (lambda c: max(0, min(255, int(round(c + (255 - c) * k if k > 0 else c * (1 + k))))))
    return '#%02X%02X%02X' % (f(r), f(g), f(b))


def _apply_button_colors(tk, root):
    """메인 화면의 모든 단추(tk.Button)에 화면 설정 > '단추 색상'에서 정한 색을 입힌다. 단추는 글자(이름)로 찾는다.
    기본값(#F0F0F0 / #000000) 그대로인 단추는 건드리지 않아 예전 모양 그대로다. 단추를 올리거나 누를 때의 색은 정한 색에서 자동으로 만든다."""
    cols = getattr(settings, 'BUTTON_COLORS', None) or {}

    def walk(w):
        for ch in w.winfo_children():
            try:
                if isinstance(ch, tk.Button):
                    c = cols.get(str(ch.cget('text')))
                    if c:
                        bg, fg = c.get('bg', BTN_DEFAULT_BG), c.get('fg', BTN_DEFAULT_FG)
                        if (bg.upper(), fg.upper()) != (BTN_DEFAULT_BG.upper(), BTN_DEFAULT_FG.upper()):
                            ch.configure(bg=bg, fg=fg, activebackground=_shade(bg), activeforeground=fg, disabledforeground=_shade(fg, 0.45))
            except Exception:
                pass
            walk(ch)
    walk(root)


class _NoChildren:
    def winfo_children(self):
        return []


class _FixedValue:
    """표에서 뺀 설정 항목의 대역. 화면에는 나타나지 않지만 값을 읽고 쓰는 기존 코드(collect·reset 등)는 그대로 동작한다. 값은 항상 고정(꺼짐)."""
    frame = _NoChildren()

    def __init__(self, text):
        self._text = text

    def get(self):
        return self._text

    def set(self, _text):
        pass

    def config(self, **_kw):
        pass

    configure = config

    def bind(self, *_a, **_kw):
        pass


from winutil import _FrozenRedraw, _SETTINGS_UI, _disable_widgets, _enable_dpi_awareness, _fade_out, _fit_window_content, _hide_until_ready, _make_title_banner, _place_on_primary, _primary_screen_size, _restore_widgets, _schedule_fade_in, _sfont, _title_text, _keep_original_ui, _build_banner     # _build_banner: 배너 그림·제목·부제목 (화면 설정 > 메인 화면)


def ask_runtime_settings(valid_cars, notice='', loader=None):
    """실행 설정 창. 기본값 = 코드 상단의 현재 설정값. [실행] 시 이번 실행에만 전역 설정을 덮어쓴다.
    반환: 'run' / 'pin' / 'cancel'(취소·창 닫기), tkinter 가 없으면 None(기본값 그대로 진행)."""
    try:
        import tkinter as tk
        from tkinter import ttk, messagebox
    except ImportError:
        return None, {}
    g = vars(settings)
    if not _SETTING_DEFAULTS:
        _SETTING_DEFAULTS.update({name: g[name] for name, _l, _k in SETTING_SPECS})
    defaults = _SETTING_DEFAULTS                                  # 코드 기본값
    current = {name: g[name] for name, _l, _k in SETTING_SPECS}   # 창에 처음 보일 값(뒤로가기 시 직전 선택값)



# ----------------------------------------------------------------------
# 메인 화면 설정(세컨 타이틀) 동대문구 치수과 출장소
#-----------------------------------------------------------------------

    _enable_dpi_awareness()
    root = win = tk.Tk()                 # 설정 창이 곧 프로그램의 주 창 (보이지 않는 기준 창의 자식이 아니므로 최소화가 정상 동작)
    _hide_until_ready(win)               # 다 만들 때까지 투명하게 (조정되는 모습이 보이지 않게)
    win.title(f"{_title_text(win)}  (ver.1.0)  2026-11-23  [2026.10.22개발]   ** Designed by PDY **")  # 버전 등록
    # 창 제목줄은 운영체제가 그리므로 글꼴/색을 못 바꾼다 -> 창 안쪽 맨 위에 크고 진한 파란 제목 배너를 둔다
    banner = tk.Frame(win)
    banner.grid(row=0, column=0, columnspan=3, sticky='ew', padx=10, pady=(8, 0))
    _build_banner(tk, banner, 21)                                   # 배너 그림·제목·부제목: 화면 설정 > 메인 화면 (문구·크기·굵기·색·위치·좌우 상하 이동)
    tk.Frame(win, height=3, bg='#1F4FD8').grid(row=1, column=0, columnspan=3, sticky='ew', padx=10, pady=(0, 4))
    win.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))      # 화면 설정 > 메인 화면 > '모든 창 항상 맨 위에 표시' 체크
    tk.Button(win, text="화면 설정", command=lambda: on_screen()                 # "기본값" 머리글 바로 위 (같은 칸 폭)
              ).grid(row=2, column=2, padx=(0, 10), pady=(6, 2), sticky='ew')
    for c, h in enumerate(("항목", "설정값", "기본값")):
        tk.Label(win, text=h, font=_sfont(win, '맑은 고딕', 10, 'bold'), bg='#DCE6F5', fg='#1F2F5C',  # 폰트 및 폰트 크기 설정
                 relief='ridge', bd=2, pady=4).grid(row=3, column=c, padx=(10 if c == 0 else 0, 10 if c == 2 else 0), sticky='ew')

    boxes = {}

    # "실행구간 날짜 설정"에 날짜가 있을 때만 바로 아래 "날짜 마지막 구간 갱신"을 쓸 수 없게(회색, V 해제) 한다.
    # 날짜가 없으면 곧바로 다시 누를 수 있고, 잠그기 직전에 선택해 둔 V 표시 여부로 돌아간다.
    # 값 연결(trace)만으로 모든 위젯 변경을 잡지 못하는 Tk 환경도 있어, 직접 실행 뒤에도 매 0.2초 상태를 확인한다.
    # 시험 전용 스위치 DRIVINGLOG_ORIGINAL_UI 가 켜져 있으면 이 기능을 끄고 분리 전 원본과 똑같이 동작한다.
    _date_lock = {'locked': False, 'saved': None}

    def _set_check_enabled(chk, enabled):
        for child in chk.frame.winfo_children():
            try:
                child.configure(state='normal' if enabled else 'disabled')
            except Exception:
                pass

    def _sync_date_lock(*_args):
        if _keep_original_ui():
            return
        date_box, chk = boxes.get('FORCE_PERIOD_DATE'), boxes.get('REPROCESS_LAST_PERIOD')
        if date_box is None or chk is None:
            return
        has_date = bool(date_box.get().strip())
        if has_date and not _date_lock['locked']:
            _date_lock['locked'], _date_lock['saved'] = True, chk.get()
            chk.set('False')
            _set_check_enabled(chk, False)
        elif not has_date and _date_lock['locked']:
            _date_lock['locked'] = False
            chk.set(_date_lock['saved'])
            _set_check_enabled(chk, True)

    def _poll_date_lock():
        try:
            _sync_date_lock()
            win.after(200, _poll_date_lock)
        except Exception:
            pass
    lock_var = tk.BooleanVar(value=True)         # v 표시 = 난수 시드부터 아래 설정값을 바꿀 수 없음 (처음에는 v 표시)
    for r, (name, label, kind) in enumerate(SETTING_SPECS, start=4):
        if kind == 'footer_check':               # 표 밖: 마지막 줄 = "이 설정값을 다음에도 계속 사용" 체크 바로 위
            cb = _CheckValue(tk, win, text=label)
            try:                                                      # 칸 안쪽 여백(4px)을 없애 아래 '이 설정값을 다음에도 계속 사용' 체크와 시작점을 맞춘다 (widgets.py 를 고치지 않아도 되는 방식)
                for _w in cb.frame.winfo_children():
                    _w.pack_configure(padx=0)
            except Exception:
                pass
            cb.set(_setting_to_text(current[name], kind))
            cb.grid(row=r, column=0, columnspan=2, padx=10, pady=(8, 0), sticky='w')
            tk.Checkbutton(win, text="설정 비활성화", variable=lock_var, command=lambda: apply_lock()          # 같은 줄 오른쪽 끝: v 표시가 있는 동안 난수 시드부터 아래 설정값은 바꿀 수 없다
                           ).grid(row=r, column=2, padx=(0, 10), pady=(8, 0), sticky='e')
            boxes[name] = cb
            continue
        if name in _HIDDEN_BUTTON:               # 표에서 뺀 항목: 그 줄에 단추를 둔다 ([구간 조회로 입력] 다음 줄에 [운행거리 고정])
            _txt, _act = _HIDDEN_BUTTON[name]
            boxes[name] = _FixedValue(_HIDDEN_FIXED[name])
            tk.Button(win, text=_txt, command=lambda a=_act: on_ok(a)).grid(row=r, column=0, columnspan=3, padx=10, pady=2, sticky='ew')
            continue
        if kind == 'bool':
            vals, ro = ['아니오', '예'], 'readonly'
        elif isinstance(kind, tuple):
            vals, ro = kind[1], 'readonly'
        elif kind == 'cars':
            vals, ro = ['전체'] + list(valid_cars), 'normal'
        else:
            vals, ro = [_setting_to_text(defaults[name], kind)], 'normal'
        if kind == 'cars':                       # 처리 차량: 체크박스 창에서 여러 대를 고르는 선택기
            cb = _CarPicker(tk, win, valid_cars)
        elif kind == 'check':                    # v 표시(체크박스)
            cb = _CheckValue(tk, win)
        else:
            cb = ttk.Combobox(win, values=vals, width=22, state=ro, justify='center')
        if kind in ('int', 'seed'):              # 키 입력 단계에서 정수 이외의 글자는 아예 막는다
            cb.config(validate='key', validatecommand=(win.register(lambda P: re.fullmatch(r'[0-9]*', P) is not None), '%P'))
        elif kind == 'date':                     # 날짜: 숫자와 '-' 만 입력 가능
            cb.config(validate='key', validatecommand=(win.register(lambda P: re.fullmatch(r'[0-9-]*', P) is not None), '%P'))
            if not _keep_original_ui():
                date_var = tk.StringVar()
                cb.configure(textvariable=date_var)
                date_var.trace_add('write', _sync_date_lock)
                for _ev in ('<KeyRelease>', '<FocusOut>', '<<ComboboxSelected>>'):
                    cb.bind(_ev, _sync_date_lock, add='+')
        elif kind == 'float_or_none':            # 소수점은 이 항목만 허용
            cb.config(validate='key', validatecommand=(win.register(lambda P: re.fullmatch(r'[0-9]*\.?[0-9]*', P) is not None), '%P'))
        cb.set(_CARS_TEXT['v'] if kind == 'cars' else _setting_to_text(current[name], kind))      # 처리 차량은 처음에 비어 있다 (예전 '전체' 기본값 없음)
        tk.Label(win, text=label, anchor='w', relief='groove', bd=1, padx=6, pady=3
                 ).grid(row=r, column=0, padx=(10, 0), pady=1, sticky='ew')
        cb.grid(row=r, column=1, padx=4, pady=1, sticky='ew')
        if kind == 'date' and not _keep_original_ui():
            tk.Button(win, text="날짜 이력", command=lambda: on_date_history()
                      ).grid(row=r, column=2, padx=(0, 10), pady=1, sticky='ew')
        elif name == 'ONLY_CARS':               # [처리 차량] 줄의 '기본값' 칸 자리: 현재 설정값으로 계산을 실행하는 단추 (차량을 먼저 골라야 하고, 확인창이 먼저 나온다)
            btn_run = tk.Button(win, text="계산 실행", command=lambda: on_ok())
            btn_run.grid(row=r, column=2, padx=(0, 10), pady=1, sticky='ew')
        else:
            tk.Label(win, text=_setting_to_text(defaults[name], kind) or '(비움)', fg='#555555', bg='#F2F2F2',
                     relief='groove', bd=1, padx=6, pady=3, anchor='center'
                     ).grid(row=r, column=2, padx=(0, 10), pady=1, sticky='ew')
        boxes[name] = cb
    _sync_date_lock()
    if not _keep_original_ui():
        win.after(200, _poll_date_lock)

    # 설정 잠금: 난수 시드부터 마지막 '표 안' 설정 항목까지의 값 칸을 잠그거나 푼다 (잠그기 전의 칸 상태(readonly/normal)를 기억했다가 되돌린다).
    # '실행 전 엑셀 창이 열려 있는지 감지'(표 밖 v 칸, footer_check)는 잠그지 않는다.
    lock_names = [nm for _i, (nm, _l, _k) in enumerate(SETTING_SPECS) if _i >= _LOCK_AT and _k != 'footer_check']
    _orig_state = {}

    def apply_lock():
        locked = bool(lock_var.get())
        for nm in lock_names:
            w = boxes.get(nm)
            if w is None:
                continue
            try:
                if hasattr(w, 'frame'):                                   # v 표시 칸(_CheckValue)
                    _set_check_enabled(w, not locked)
                else:                                                     # 콤보박스
                    _orig_state.setdefault(nm, str(w.cget('state')))
                    w.configure(state='disabled' if locked else _orig_state[nm])
            except Exception:
                pass
    apply_lock()

    done = tk.BooleanVar(value=False)    # True 가 되면 설정 창 대기를 끝낸다
    saved_states = {}                    # 처리 중 비활성화한 요소의 원래 상태 (메인 화면 복귀 때 복원)
    result = {'action': 'cancel', 'pinned': {}}       # 'run' 바로 실행 / 'pin' 고정 입력 창 / 'cancel' 프로그램 종료(창 닫기 포함)
    extended = {'orig': None}                          # 고정값 때문에 처리 차량을 늘렸다면 원래 선택 (메인 화면으로 돌아올 때 복원)

    def reset():
        skipped = False
        for name, _l, kind in SETTING_SPECS:
            if lock_var.get() and name in lock_names:                     # 잠겨 있는 항목은 기본값 복원으로도 바뀌지 않는다
                skipped = skipped or boxes[name].get() != _setting_to_text(defaults[name], kind)
                continue
            boxes[name].set('' if kind == 'cars' else _setting_to_text(defaults[name], kind))      # 처리 차량은 기본값 복원 때도 비움
        if skipped:
            messagebox.showinfo("기본값 복원", "'설정 비활성화'에 v 표시가 있어 난수 시드부터 아래 항목은 기본값으로 되돌리지 않았습니다.\n"
                                "되돌리려면 v 를 해제한 뒤 다시 누르세요.", parent=win)
        if not _keep_original_ui():
            _date_lock['locked'] = False                 # 기본값 복원 때는 잠그기 전 값 대신 기본값을 사용
            _set_check_enabled(boxes['REPROCESS_LAST_PERIOD'], True)
            _sync_date_lock()

    def cancel_all():
        """프로그램 종료."""
        result['action'], result['pinned'] = 'cancel', {}
        done.set(True)

    def freeze():
        """실행으로 넘어갈 때: 설정 창(메인 화면)은 뒤에 그대로 남기고, 입력은 막는다."""
        try:
            win.grab_release()
        except Exception:
            pass
        win.attributes('-topmost', False)
        _disable_widgets(win, saved_states)
        done.set(True)

    def collect():
        """입력값을 검사해 {이름: 값} 반환. 오류가 있으면 알리고 None."""
        new, errors = {}, []
        for name, label, kind in SETTING_SPECS:
            try:
                new[name] = _text_to_setting(boxes[name].get(), kind, valid_cars)
            except ValueError as e:
                errors.append(f"{label}: {e}")
        if new.get('FORCE_PERIOD_DATE') and not _keep_original_ui():
            new['REPROCESS_LAST_PERIOD'] = False
        if not errors and new.get('FORCE_PERIOD_DATE'):
            only = new.get('ONLY_CARS')
            if not only or len(only) != 1:
                errors.append("강제 실행 날짜: 위의 '처리 차량'에서 차량을 한 대만 선택해야 합니다.")
        if errors:
            messagebox.showerror("입력 오류", "\n".join(errors), parent=win)
            return None
        _CARS_TEXT['v'] = boxes['ONLY_CARS'].get().strip()                 # 고른 차량을 기억 (창을 다시 만들어도 유지)
        return new

    def finish(new, action, pinned=None):
        """설정을 적용(+체크 시 저장)하고 실행 단계로 넘어간다. (설정 창은 뒤에 유지)"""
        g.update(new)
        if save_var.get():                                    # 체크: 저장해서 계속 사용 (코드 기본값과 같으면 저장분 삭제)
            print(f"[안내] {_save_settings(new if _keep_original_ui() else {**new, 'FORCE_PERIOD_DATE': defaults['FORCE_PERIOD_DATE']})}")
        else:
            print("[안내] 설정값은 이번 실행에만 적용합니다. (저장된 설정은 그대로)")
        result['action'] = action
        result['pinned'] = pinned or {}
        freeze()

    def _period_first(mileage):
        """[구간 조회로 입력]: 구간 조회 창을 곧바로 열고, [입력한 값 적용]으로 받은 값을 고정값 입력 창의 입력 줄(_PIN_DRAFT)에 넣는다.
        (이미 입력해 둔 줄은 구간 조회 창에 미리 채워지고, 같은 차량·날짜는 값만 바뀐다. 입력 창 안의 [구간 조회로 입력] 과 같은 규칙)
        구간 조회 창에서 취소하면 False -> 메인 화면 그대로."""
        import ui_pin                                   # 필요할 때만 불러온다 (_PIN_DRAFT 는 ui_pin 의 입력 줄 보관 목록)
        _PIN_DRAFT = ui_pin._PIN_DRAFT
        year_of = {c: (mileage[c]['records'][-1]['date'][:4] if mileage[c]['records'] else str(datetime.now().year)) for c in mileage}
        def norm(c, d):
            c, d = c.strip(), d.strip()
            dd = parse_pin_date(d, year_of[c]) if c in year_of and d else None
            return (c, dd) if dd else None
        existing = {}
        for c, d, k in _PIN_DRAFT:
            key = norm(c, d)
            if key and k.strip():
                existing[key] = k.strip()
        picked = ui_pin._ask_period_pins(tk, ttk, messagebox, win, mileage, year_of, existing)
        if not picked:
            return False
        draft = [row for row in _PIN_DRAFT if row[0].strip() or row[1].strip() or row[2].strip()]     # 비어 있는 줄은 지우고 넣는다
        added = updated = 0
        for car, d, v in picked:
            for i, (c_, d_, _k) in enumerate(draft):
                if norm(c_, d_) == (car, d):                                                           # 같은 차량·날짜 줄이면 값만 바꾼다
                    draft[i] = (car, d, str(v))
                    updated += 1
                    break
            else:
                draft.append((car, d, str(v)))
                added += 1
        _PIN_DRAFT[:] = draft
        print(f"[안내] 구간 조회로 고정값 {added}건을 넣었습니다." + (f" (같은 차량·날짜 {updated}건은 값만 바꿈)" if updated else ""))
        return True

    def _add_pinned_cars(pinned):
        """고정값 차량이 '처리 차량'으로 고른 차량에 없으면 이번 실행에만 처리 차량에 추가한다.
        (그렇지 않으면 처리 대상에서 빠져 고정값이 적용되지 않는다 - 고정값 입력 창에서 고른 차량은 '처리 차량' 선택과 무관하게 처리한다)
        설정 파일에는 저장하지 않고, 처리가 끝나 메인 화면으로 돌아오면(resume) 원래 선택으로 되돌린다. '전체'(None)이면 할 일이 없다."""
        only = g.get('ONLY_CARS')
        extra = sorted(c for c, d in (pinned or {}).items() if d and only is not None and c not in only)
        if not extra:
            return
        extended['orig'] = set(only)
        g['ONLY_CARS'] = set(only) | set(extra)
        print(f"[안내] 고정값 차량 {', '.join(extra)} 는 '처리 차량'에 없지만, 고정값을 적용하려고 이번 실행에만 처리 차량에 추가합니다. (설정에는 저장되지 않음)")
        if g.get('FORCE_PERIOD_DATE'):
            print("[안내] 처리 차량이 두 대 이상이 되어 '실행구간 날짜'는 이번 실행에서 쓰이지 않습니다.")

    def on_fillup():
        """[주유 기록]: 차량번호·날짜(달력)·ODO 를 입력해 운행거리 엑셀에 한 줄 기록하는 창을 연다. (이 설정 창은 뒤에 그대로 남는다)"""
        ask_fillup(win)

    def on_journal():
        """[일지 작성]: 차량·날짜를 정하고 용무·목적지 12칸을 입력해 새 차량운행일지 파일을 만드는 창을 연다. (이 설정 창은 뒤에 그대로 남는다)"""
        ask_journal(win)

    def on_report():
        """[통합 출력]: 일지 xlsx 전체 시트를 읽어 결과 엑셀 한 파일로 모으는 창을 연다. 출력 차량 목록은 [처리 차량]과 같은 목록(valid_cars)을 자동으로 넘긴다. (이 설정 창은 뒤에 그대로 남는다)"""
        ask_report(win, valid_cars)

    def on_ok(action='run'):
        new = collect()
        if new is None:
            return
        if action not in ('pin', 'period'):
            # [계산 실행]: 차량을 먼저 골라야 한다. ([구간 조회로 입력]·[운행거리 고정]은 비어 있으면 예전의 '전체'처럼 그대로 동작)
            if action == 'run' and not boxes['ONLY_CARS'].get().strip():
                messagebox.showwarning("차량 선택", "[계산 실행] 전에 '처리 차량'의 [차량 선택 ▼]으로\n계산할 차량을 먼저 선택하세요.", parent=win)
                return
            # [계산 실행]: 실수로 눌렀을 수 있으므로 한 번 더 확인한다. 아니오 -> 설정 적용·저장 없이 메인 화면 그대로
            if action == 'run' and not messagebox.askyesno("실행 확인", "현재 설정값으로 실행합니다.\n\n실행할까요?", parent=win):
                return
            finish(new, action)
            return
        # [운행거리 고정] / [구간 조회로 입력]: 이 설정 창을 뒤에 둔 채 그 위에 입력 창을 띄운다
        # (고정값 입력 창의 [실행]에는 이미 '최종 확인'이 있어 여기서는 다시 묻지 않는다)
        if loader is None:                                    # (안전장치) 설정만 적용하고 main 이 입력 창을 열게 함
            finish(new, 'pin')
            return
        mileage, err = loader()
        if err:
            notice_var.set(f"{err}\n[경로 입력]에서 경로를 확인하세요.")
            messagebox.showerror("파일 읽기 실패", err, parent=win)
            return
        notice_var.set('')
        cars_now = sorted(mileage.keys())
        valid_cars[:] = cars_now
        boxes['ONLY_CARS']['values'] = ['전체'] + cars_now
        if action == 'period' and not _period_first(mileage):     # [구간 조회로 입력]: 구간 조회 창부터 열고, 취소하면 메인 화면 그대로
            return
        res = ask_pinned_values(mileage, ask_first=False, parent=win)
        if res == PIN_BACK:                                   # 뒤로가기: 설정 창 그대로 유지
            return
        if res == PIN_CANCEL:                                 # 종료: 프로그램 종료
            cancel_all()
            return
        finish(new, 'pin', res)
        _add_pinned_cars(res)                                     # 고정값 차량은 '처리 차량' 선택과 무관하게 이번 실행에 포함

    save_var = tk.BooleanVar(value=True)
    tk.Checkbutton(win, variable=save_var, anchor='w', justify='left',
                   text="이 설정값을 다음에도 계속 사용 (체크 해제 시 한번만 적용)"
                   ).grid(row=len(SETTING_SPECS) + 4, column=0, columnspan=3, padx=10, pady=(8, 0), sticky='w')
    n_saved = len(_read_config().get('_settings') or {})
    # tk.Label(win, fg='gray', anchor='w',
    #          text=(f"저장된 설정 {n_saved}개 적용 중")
    #          ).grid(row=len(SETTING_SPECS) + 5, column=0, columnspan=3, padx=12, sticky='w')

    notice_var = tk.StringVar(value='' if getattr(ask_runtime_settings, '_paths_ok', False) else notice)
    tk.Label(win, textvariable=notice_var, fg='#C00000', wraplength=640, justify='left'
             ).grid(row=len(SETTING_SPECS) + 8, column=0, columnspan=3, padx=10, pady=(0, 8), sticky='w')

    def _prune_selected_cars(cars):
        """새 차량 목록(cars)에 없는 차량을 [처리 차량] 선택에서 뺀다. 빠진 차량 목록을 돌려준다.
        '전체'/비어 있음은 그대로 둔다. 고른 차량이 전부 없어지면 비운다(다시 고르도록)."""
        cur = boxes['ONLY_CARS'].get().strip()
        if cur in ('', '전체'):
            return []
        picked = [c for c in re.split(r'[,\s]+', cur) if c]
        kept = [c for c in picked if c in cars]
        dropped = [c for c in picked if c not in cars]
        if dropped:
            boxes['ONLY_CARS'].set(', '.join(kept))
        return dropped

    def _after_paths(save_msg=''):
        """새 경로를 적용한 뒤 메인 화면을 갱신한다: 새 경로의 운행거리 파일을 다시 읽어 차량 목록([처리 차량] 선택 목록, 값 검사), 골라 둔 차량 중 새 목록에 없는 것(뺌),
        빨간 안내 글, main 이 보관한 운행거리/처리 기록 읽은 내용, 날짜 잠금 상태를 갱신한다. ([경로 입력]과 [환경설정 불러오기]가 함께 쓴다)"""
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
            notice_var.set(f"{err}\n[경로 입력]에서 경로를 확인하세요.")
            messagebox.showwarning("경로 적용", f"경로는 적용했지만 읽기에 문제가 있습니다.\n{err}\n\n{save_msg}", parent=win)
            return
        notice_var.set('')
        ask_runtime_settings._paths_ok = True                 # 이후 화면을 다시 만들 때 예전 오류 안내가 되살아나지 않게
        extra = f"\n[처리 차량]에서 목록에 없는 차량을 뺐습니다: {', '.join(dropped)}" if dropped else ''
        messagebox.showinfo("경로 적용", f"경로를 적용하고 화면을 갱신했습니다.\n인식된 차량 {len(cars)}대: {', '.join(cars)}{extra}\n\n{save_msg}", parent=win)

    def on_paths():
        """[경로 입력] -> [확인](저장 포함): 새 경로를 적용하고, 새 경로의 운행거리 파일을 다시 읽어 메인 화면을 자동으로 갱신한다."""
        new = ask_paths(win)
        if new is None:
            return
        _set_paths(new)                                       # 새 경로 적용 (이번 실행만 / 저장 모두)
        _after_paths(_PATH_SAVE_MSG[0] if _PATH_SAVE_MSG else '')

    def on_date_history():
        """이전에 실행한 '실행구간 날짜'를 골라 불러온다. 날짜 이력은 날짜 입력 칸에만 넣는다."""
        picked = _pick_run_date(tk, messagebox, win, lambda: _run_date_entries(load_run_date_history()), _delete_run_date_entries)
        if not picked:
            return
        car, d = picked
        boxes['FORCE_PERIOD_DATE'].set(d)
        if car in valid_cars:
            boxes['ONLY_CARS'].set(car)
        _sync_date_lock()                                  # 불러온 날짜로 즉시 잠근다 (다음 키 입력을 기다리지 않음)

    def on_screen():
        """화면 설정 창(풀다운)을 열고, 확인하면 새 크기·색상으로 메인 화면을 다시 만든다. 표에 입력해 둔 값은 유지."""
        ok_ = ask_screen_options(win)
        if env_store.take_paths_changed():                    # [환경설정 불러오기]로 경로가 바뀌었으면 [경로 입력]과 같은 방식으로 메인 화면을 갱신
            _after_paths('[환경설정 불러오기]로 경로를 적용했습니다.')
        if not ok_:
            return
        keep = {}
        _CARS_TEXT['v'] = boxes['ONLY_CARS'].get().strip()
        for name, _l, kind in SETTING_SPECS:
            try:
                keep[name] = _text_to_setting(boxes[name].get(), kind, valid_cars)
            except ValueError:
                pass
        g.update(keep)
        _fade_out(win)                                                     # 서서히 사라진 뒤 새 크기·색상의 창이 서서히 나타남
        result['action'], result['pinned'] = 'rebuild', {}
        done.set(True)

    bar = tk.Frame(win)
    bar.grid(row=len(SETTING_SPECS) + 6, column=0, columnspan=3, pady=10, padx=12, sticky='ew')
    tk.Button(bar, text="기본값 복원", command=reset).pack(side='left', padx=6)
    tk.Button(bar, text="경로 입력", command=on_paths).pack(side='left', padx=6)
    tk.Button(bar, text="주유 기록", command=on_fillup).pack(side='left', padx=6)                          # [경로 입력] 오른쪽: 운행거리 엑셀에 주유 ODO 를 직접 기록
    tk.Button(bar, text="일지 작성", command=on_journal).pack(side='left', padx=6)                        # [주유 기록] 오른쪽: 새 차량운행일지 파일을 직접 작성
    tk.Button(bar, text="통합 출력", command=on_report).pack(side='left', padx=6)                        # [일지 작성] 오른쪽: 일지 전체 시트를 결과 엑셀 한 파일로 모음
    tk.Button(bar, text="프로그램 종료", width=12, command=cancel_all).pack(side='right')   # 오른쪽 끝: 프로그램 종료
    tk.Label(win, fg='gray', justify='center',
             text="\n[주유 기록]: 차량·날짜·ODO 를 운행거리 엑셀에 기록            [일지 작성]: 새 일지 파일 직접 작성 \n[통합 출력]: 일지 전체를 결과 엑셀 한 파일로 모음                                                                "   # 윗줄과 센터를 맞추기 위해 공간을 만듬.
             ).grid(row=len(SETTING_SPECS) + 7, column=0, columnspan=3, pady=(0, 8))
    _apply_button_colors(tk, win)                       # 화면 설정 > '단추 색상' 에서 정한 색을 모든 단추에 입힌다
    win.protocol("WM_DELETE_WINDOW", cancel_all)        # 창을 닫으면 종료(프로그램 종료)
    win._forced_size = None                              # 코드 상단 MAIN_WINDOW_WIDTH/HEIGHT 로 지정한 크기 (None = 자동)
    _table_rows = [4 + i for i, (_n, _l, _k) in enumerate(SETTING_SPECS) if _k != 'footer_check']
    if settings.MAIN_WINDOW_WIDTH > 0 and settings.MAIN_WINDOW_HEIGHT > 0:
        _sw, _sh = _primary_screen_size(win)
        _w = max(settings.WINDOW_MIN_LIMIT[0], min(int(settings.MAIN_WINDOW_WIDTH), _sw))      # 너무 작거나 화면보다 크지 않게
        _h = max(settings.WINDOW_MIN_LIMIT[1], min(int(settings.MAIN_WINDOW_HEIGHT), _sh))
        win._forced_size = (_w, _h)
        win.geometry(f"{_w}x{_h}")
        if settings.FIT_CONTENT_TO_WINDOW:
            _fit_window_content(win, _w, _h, _table_rows)                    # 내용을 설정한 크기에 딱 맞게 (창이 뜨기 전에 한 번)
    if not settings.MAIN_WINDOW_RESIZABLE:
        win.resizable(False, False)                                          # 설정한 크기로 고정 (늘리거나 줄일 수 없음)
    _place_on_primary(win, minimizable=True, center=True, exact_center=True)   # 처음 시작하면 무조건 주 모니터 정중앙에 배치 + 활성화 (최소화 단추 사용 가능)
    win.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))             # 배치 함수 뒤에도 설정값에 맞춘다
    _schedule_fade_in(win)                                                # 화면에 그려진 뒤 서서히 나타남

    # 창을 마우스로 늘리거나 줄이면(크기 조절 가능일 때) 손을 멈춘 뒤 한 번만 글자 크기를 맞춘다.
    # 창은 사라지지 않고, 맞춰 보는 중간 과정은 화면에 그리지 않은 채 완성된 모습을 한 번에 그린다.
    if settings.FIT_CONTENT_TO_WINDOW and settings.MAIN_WINDOW_RESIZABLE:
        _rs = {'size': None, 'job': None}

        def _rs_arm():                                                       # 창이 완전히 뜬 뒤의 크기를 기준으로 삼는다 (뜨는 중의 크기 변동은 무시)
            _rs['size'] = (win.winfo_width(), win.winfo_height())

        def _rs_apply():
            _rs['job'] = None
            cw, ch = win.winfo_width(), win.winfo_height()
            if not settings.FONT_FOLLOW_WINDOW_SIZE or _rs['size'] is None or cw < 100 or ch < 100:
                return
            if abs(cw - _rs['size'][0]) <= 2 and abs(ch - _rs['size'][1]) <= 2:
                return
            _rs['size'] = (cw, ch)
            with _FrozenRedraw(win):                                         # 중간 과정은 그리지 않고
                _fit_window_content(win, cw, ch, _table_rows)                # 바뀐 크기에 맞는 글자 크기를 계산한 뒤
                win.update_idletasks()                                       # 끝나면 완성된 모습을 한 번에 그림

        def _rs_cfg(e):
            if e.widget is win and _rs['size'] is not None and settings.FONT_FOLLOW_WINDOW_SIZE:
                if abs(e.width - _rs['size'][0]) > 2 or abs(e.height - _rs['size'][1]) > 2:
                    if _rs['job']:
                        win.after_cancel(_rs['job'])
                    _rs['job'] = win.after(settings.FONT_FOLLOW_DELAY_MS, _rs_apply)  # 끄는 동안은 미루고, 멈춘 뒤 한 번만
        win.after(1200, _rs_arm)
        win.bind('<Configure>', _rs_cfg, add='+')

    def wait_user():
        """사용자가 [실행]/[운행거리 고정]/[종료]를 누를 때까지 기다린 뒤 (action, pinned) 반환."""
        root.wait_variable(done)
        if result['action'] in ('run', 'pin'):           # 실행으로 넘어가도 설정 창은 뒤에 유지
            _SETTINGS_UI.update(root=root, win=win, resume=resume)
        else:
            _SETTINGS_UI.clear()
            root.destroy()
        changed = {n: g[n] for n, _l, _k in SETTING_SPECS if g[n] != defaults[n]}
        if changed:
            print(f"[안내] 이번 실행에서 변경한 설정: {changed}")
        return result['action'], result['pinned']

    def resume(reopen_pin=False):
        """처리 현황 창을 닫은 뒤 호출: 메인 화면을 다시 활성화해 다음 입력을 받는다. (프로그램은 종료되지 않음)
        reopen_pin=True 이면 [운행거리 고정]을 다시 누른 것처럼 고정값 입력 창을 곧바로 다시 연다.
        (고정값을 입력하고 [실행]했더니 엑셀 경고가 떠서 돌아온 경우: 설정값은 이 창에 그대로 남아 있고, 고정값은 입력 창이 복원한다)"""
        _restore_widgets(saved_states)
        if extended['orig'] is not None:                 # 이번 실행에만 늘렸던 처리 차량을 원래 선택으로 되돌린다
            g['ONLY_CARS'] = extended['orig']
            extended['orig'] = None
        result['action'], result['pinned'] = 'cancel', {}
        done.set(False)
        win.deiconify()                      # 최소화되어 있었다면 다시 펼침
        win.attributes('-topmost', True)
        win.lift()
        win.focus_force()
        win.after(400, lambda: win.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True))))
        if reopen_pin:
            win.after(150, lambda: on_ok('pin'))             # 설정 창이 활성화된 뒤 고정값 입력 창을 다시 연다
        return wait_user()

    return wait_user()
