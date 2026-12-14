# -*- coding: utf-8 -*-
"""ui_pin.py - 운행거리 고정값 입력 창

[역할] - ask_pinned_values : 차량번호/날짜/km 를 입력해 특정 일지의 운행거리를 고정 (구간 조회로 입력/이전 입력 불러오기/이전 이력 지우기 포함)
                               [입력값 전체 지우기]: 입력해 둔 줄을 한 번에 모두 지운다(뒤로가기로 남겨 둔 입력 초안도 함께). [이전 이력 지우기]는 이력 파일을 지우는 별개의 단추다.
       - _ask_period_pins    : 차량번호+날짜로 구간을 조회해, 그 구간의 연번·차량번호·날짜·현재 운행거리·고정할 값·목적지(개수와 내용)를
                               표로 보여 주고 '고정할 값'을 적은 날만 고정값으로 돌려주는 창. 모양은 첫 화면의 항목/설정값/기본값 표처럼 단순하고
                               '목적지' 칸은 창의 가로 크기에 맞춰 늘어나고 줄어든다. 창은 메인 화면 정중앙에 뜨고 크기가 달라지면 다시 맞춘다(_recenter / _keep_centered).
                               - 맨 윗줄: 왼쪽 [차량번호·날짜·조회·조회 이력 관리], 오른쪽 [사용 설명][운행거리 색 설정][설정] 단추가 같은 높이.
                               - [입력값 전체 지우기]: 조회한 모든 구간의 '고정할 값'과 미리 채워져 있던 값(existing)을 한 번에 지운다.
                               - [설정] 단추: 화면 설정 창을 모든 메뉴(메인 화면·색상·글자·현황 화면·구간 조회 화면)와 함께 열고(처음 열리는 메뉴는 '구간 조회 화면'),
                                 [확인]/[저장] 후 이 창에 즉시 다시 그린다. (_open_screen_settings) 구간 조회 화면 값은 곧바로 반영되고, 나머지 메뉴 값은 저장·적용되지만
                                 이미 떠 있는 첫 화면·현황 창에는 다음에 열 때 반영된다.
                               - '현재 운행거리(km)' 칸은 값이 클수록 눈에 띄는 색으로 칠한다: 6단계, 기본 40 이상 엷은 초록 / 50 이상 엷은 노랑 / 60 이상 엷은 분홍 / 70 이상 엷은 빨강,
                                 5·6단계는 기본 기준값 0(사용 안 함). 기준값과 색은 [운행거리 색 설정] 단추(_ask_km_colors), 화면 설정의 '구간 조회 화면' 메뉴,
                                 settings.py 의 PIN_KM_T1~T6 / PIN_KM_C1~C6 에서 바꾼다(기준값 0 = 그 단계 사용 안 함). 항목 표는 specs.py 의 UI_SPECS.
                                 글자색은 배경색에 맞춰 검정/흰색 중 더 잘 보이는 쪽으로 자동 정한다 - _km_levels / _km_style / _readable_text
                               - 연번은 구간마다 1부터, 맨 위 컬럼명은 스크롤해도 고정, 마우스 휠은 창이 선택돼 있으면 어디서든 목록 스크롤(_wheel_scroller / _sync_scrollregion)
                               - [기간 조회]: 차량과 시작~마지막 날짜로 겹치는 모든 구간을 한 표에 (별도의 '기간 조회 이력', on_range / on_range_history)
                                 (주의: tk.Entry 에는 set() 이 없다 - 날짜 칸 값을 넣을 때는 put_text() 를 쓴다. Combobox 와 StringVar 만 set() 이 있다)
                               - [마지막 처리 조회]: 마지막 실행에서 처리한 모든 구간을 차량별 -> 날짜별로 정렬해 한 표에 보여 준다.
       - _show_help            : [사용 설명] 창 - _HELP_SECTIONS 의 설명을 제목별로 보여 주는 읽기 전용 창 (기능이나 단추 이름을 바꾸면 이 글도 함께 고친다)
       - _ask_km_colors        : [운행거리 색 설정] 창 - 6단계의 기준값(km 이상)과 배경색을 고치고 미리보기로 확인, 저장 여부 선택, 기본값 복원
       - _manage_history       : 이력 관리 창의 공통 틀 (체크 목록, 차량 필터, 하나를 고르면 나머지는 비활성화, 선택 조회/삭제)
       - _manage_query_history : 구간 조회(날짜) 이력 관리 창     - _manage_range_history : 기간 조회 이력 관리 창
       - _pick_pinned_history : 이전 이력을 체크 목록으로 골라 불러오거나 지우는 창
       - _ask_pinned_console   : tkinter 가 없을 때 쓰는 콘솔 입력
[이 파일을 고치는 경우] 고정값 입력 창의 열, 단추, 문구, 이력 선택 방식을 바꿀 때.
[불러다 쓰는 파일] ui_main.py, main.py
[이 파일이 부르는 파일] pin_period.py, specs.py, storage.py, winutil.py, settings.py, ui_screen.py([설정] 단추를 누를 때만)
"""
import os
import re
from datetime import datetime
import settings
import specs
from pin_period import (check_pins, find_period, last_periods_from_log, period_distance, period_log_dates, read_day_info)
from specs import BTN_DEFAULT_BG, BTN_DEFAULT_FG, UI_SPECS, _UI_DEFAULTS, _color_to_text, _text_to_color, _ui_get, _ui_set, _ui_values, parse_pin_date
from storage import (_delete_history_entries, _delete_period_query_entries, _delete_range_query_entries, _history_entries, _period_query_entries,
                     _range_query_entries, _save_ui, load_last_run, load_period_query_history, load_pinned_history, load_range_query_history,
                     remember_period_query, remember_range_query)
from winutil import (_center_on_parent, _hide_until_ready, _make_anchor_root, _monitor_work_area, _outer_box, _place_on_primary, _schedule_fade_in)


PIN_BACK = '__BACK__'          # 운행거리 고정 창에서 창 오른쪽 위 X (이전 화면으로)


PIN_CANCEL = '__CANCEL__'      # 프로그램 종료를 뜻하는 값 (운행거리 고정 창에는 이제 종료 단추가 없다. main.py·ui_main.py 가 이 값을 알아보므로 남겨 둔다)


_PIN_DRAFT = []                # (엑셀 경고로 되돌아올 때) 입력 중이던 줄 (차량, 날짜, km) 보관 -> 다시 들어오면 복원
_PIN_AUTO = {'next': False}    # 구간 조회 창에서 [입력한 값 적용]을 눌러 값을 받았다는 표시. 다음에 열리는 고정값 입력 창이 [실행] 단계(최종 확인)를 바로 진행한다.


def _pick_pinned_history(tk, ttk, messagebox, parent, entries, title, ok_text, intro):
    """이전 고정값 내역을 체크박스 목록으로 보여 주고, 체크한 항목들을 [(차량, 날짜, km), ...] 로 반환한다. 취소하면 None.
    차량별로 걸러 볼 수 있고, 전체 선택/전체 해제 단추가 있다. 목록이 길면 스크롤된다."""
    dlg = tk.Toplevel(parent)
    dlg.title(title)
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.grab_set()
    result = {'sel': None}
    tk.Label(dlg, justify='left', text=intro).grid(row=0, column=0, columnspan=2, padx=10, pady=(8, 4), sticky='w')

    cars_all = sorted({e[0] for e in entries})
    top = tk.Frame(dlg)
    top.grid(row=1, column=0, columnspan=2, padx=10, sticky='ew')
    tk.Label(top, text="차량 필터:").pack(side='left')
    flt = ttk.Combobox(top, values=['전체'] + cars_all, width=10, state='readonly', justify='center')
    flt.set('전체')
    flt.pack(side='left', padx=6)
    cnt_var = tk.StringVar(value='')
    tk.Label(top, textvariable=cnt_var, fg='#555555').pack(side='right')

    canvas = tk.Canvas(dlg, width=360, height=min(26 * max(len(entries), 3), 300), highlightthickness=1, highlightbackground='#999999')
    sb = tk.Scrollbar(dlg, orient='vertical', command=canvas.yview)
    canvas.configure(yscrollcommand=sb.set)
    canvas.grid(row=2, column=0, padx=(10, 0), pady=6, sticky='nsew')
    sb.grid(row=2, column=1, padx=(0, 10), pady=6, sticky='ns')
    inner = tk.Frame(canvas)
    canvas.create_window((0, 0), window=inner, anchor='nw')
    inner.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
    canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-e.delta / 120), 'units'))

    checks = []                                                    # [(항목, BooleanVar, Checkbutton)]
    for e in entries:
        var = tk.BooleanVar(value=False)
        cb = tk.Checkbutton(inner, variable=var, anchor='w', justify='left',
                            text=f"{e[0]}    {e[1]}    {e[2]}km")
        cb.bind('<MouseWheel>', lambda ev: canvas.yview_scroll(int(-ev.delta / 120), 'units'))
        checks.append((e, var, cb))

    def refresh(_e=None):                                          # 필터에 맞는 항목만 보이게
        want = flt.get()
        r = 0
        for e, var, cb in checks:
            if want in ('', '전체') or e[0] == want:
                cb.grid(row=r, column=0, sticky='w', padx=6, pady=1)
                r += 1
            else:
                cb.grid_remove()
        cnt_var.set(f"{r}건 표시 / 전체 {len(checks)}건")
        canvas.yview_moveto(0)

    def visible():
        want = flt.get()
        return [(e, var) for e, var, _cb in checks if want in ('', '전체') or e[0] == want]

    def set_all(flag):                                             # 지금 보이는 항목만 전체 선택/해제
        for _e, var in visible():
            var.set(flag)

    def on_ok():
        picked = [e for e, var, _cb in checks if var.get()]
        if not picked:
            messagebox.showwarning("안내", "체크한 항목이 없습니다.", parent=dlg)
            return
        result['sel'] = picked
        dlg.destroy()

    flt.bind('<<ComboboxSelected>>', refresh)
    bar = tk.Frame(dlg)
    bar.grid(row=3, column=0, columnspan=2, padx=10, pady=(0, 10), sticky='ew')
    tk.Button(bar, text="전체 선택", command=lambda: set_all(True)).pack(side='left', padx=2)
    tk.Button(bar, text="전체 해제", command=lambda: set_all(False)).pack(side='left', padx=2)
    tk.Button(bar, text=ok_text, width=12, command=on_ok).pack(side='left', padx=(14, 2))
    tk.Button(bar, text="취소", width=8, command=dlg.destroy).pack(side='right')
    dlg.columnconfigure(0, weight=1)
    refresh()
    _center_on_parent(dlg, parent)
    parent.wait_window(dlg)
    return result['sel']


# 표 모양: 첫 화면(항목/설정값/기본값 표)과 같은 단순한 스타일. 색은 settings.py 의 PIN_* (코드 기본값) 또는 화면 설정 창의 '구간 조회 화면' 메뉴에서 정한 값.
# 아래 _PIN_DEFAULTS 는 settings.py 에 그 항목이 없을 때만 쓰는 예비 값이다. (원래 값은 settings.py)
_PIN_DEFAULTS = {'PIN_WINDOW_WIDTH': 0, 'PIN_WINDOW_HEIGHT': 0, 'PIN_HEAD_BG': '#DCE6F5', 'PIN_HEAD_FG': '#1F2F5C',
                 'PIN_CAR_BG': '#BFD3EE', 'PIN_CAR_BG2': '#F6DDB0', 'PIN_CAR_FG': '#1F2F5C', 'PIN_CARNO_BG': '#E6EEF9',
                 'PIN_CARNO_BG2': '#FCF1DC', 'PIN_PERIOD_BG': '#F2F2F2', 'PIN_PERIOD_FG': '#555555', 'PIN_RO_BG': '#F2F2F2', 'PIN_RO_FG': '#555555',
                 'PIN_KM_T1': 40, 'PIN_KM_C1': '#DFF5DF', 'PIN_KM_T2': 50, 'PIN_KM_C2': '#FFF7BF',     # 현재 운행거리 색: 엷은 초록 / 엷은 노랑
                 'PIN_KM_T3': 60, 'PIN_KM_C3': '#FFD6E5', 'PIN_KM_T4': 70, 'PIN_KM_C4': '#F78987',     # 엷은 분홍 / 엷은 빨강
                 'PIN_KM_T5': 0, 'PIN_KM_C5': '#8E24AA', 'PIN_KM_T6': 0, 'PIN_KM_C6': '#212121'}       # 5·6단계: 기본 기준값 0 = 사용 안 함 (보라 / 짙은 회색)
_KM_LEVEL_COUNT = 6                                                                 # 현재 운행거리 색 단계 수 (specs.py UI_SPECS 의 PIN_KM_T1~T6 / C1~C6 과 같아야 함)
_KM_LEVEL_KEYS = [(f'PIN_KM_T{i}', f'PIN_KM_C{i}') for i in range(1, _KM_LEVEL_COUNT + 1)]   # 각 단계의 (기준값 항목, 색 항목)
_PERIOD_HEADERS = ("연번", "차량번호", "날짜", "현재 운행거리(km)", "고정할 값", "목적지 수", "목적지")
_NCOLS = len(_PERIOD_HEADERS)
_DEST_COL = 6                  # '목적지' 열 번호: 이 열이 창의 남는 가로 폭을 차지한다
_ENTRY_COL = 4                 # '고정할 값' 입력칸이 있는 열
_KM_COL = 3                    # '현재 운행거리(km)' 열 (값에 따라 색을 바꾸는 열)
_ENTRY_PAD = 8                 # 입력칸 좌우 여백 합계(px) - 머리글과 열 폭을 맞출 때 더한다
_DEST_MIN_WRAP = 200           # 목적지 글자가 줄바꿈되는 최소 폭(px)
_DEST_FALLBACK_OTHER = 560     # 다른 열들의 폭을 알 수 없을 때(시험 환경 등) 쓰는 값(px)
_GAP_CAR = 16                  # 차량과 차량 사이 빈 줄 높이(px)
_GAP_PERIOD = 8                # 같은 차량의 구간과 구간 사이 빈 줄 높이(px)
_RANGE_CONFIRM_OVER = 6        # [기간 조회]로 읽을 구간이 이 개수를 넘으면 (일지를 많이 읽어 오래 걸리므로) 먼저 물어본다
_LAST_LABEL = "마지막 처리 (전체)"      # '조회한 구간' 목록에 들어가는 [마지막 처리 조회] 결과의 이름
_SCREEN_TAB = "구간 조회 화면"          # [설정] 단추로 화면 설정 창을 열 때 처음 열려 있게 할 메뉴 이름 (specs.py UI_SPECS 의 탭 이름과 같아야 함). 다른 메뉴도 모두 보인다.
_CLEAR_ALL_TEXT = "입력값 전체 지우기"   # 고정값 입력 창과 구간 조회 창에 똑같이 있는 단추 이름

def _pin_shade(hexv, amount=0.12):
    """단추를 누를 때·올릴 때 보이는 색: 바탕이 밝으면 조금 어둡게, 어두우면 조금 밝게. (메인 화면 단추와 같은 규칙)"""
    h = hexv.lstrip('#')
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    lum = 0.299 * r + 0.587 * g + 0.114 * b
    k = -amount if lum > 128 else amount
    f = (lambda c: max(0, min(255, int(round(c + (255 - c) * k if k > 0 else c * (1 + k))))))
    return '#%02X%02X%02X' % (f(r), f(g), f(b))


def _color_pin_button(btn, attr='PIN_BUTTON_COLORS'):
    """창의 단추 하나에 화면 설정 > '단추 색상'에서 정한 색을 입힌다. attr: 묶음별 설정 이름
    (PIN_BUTTON_COLORS = '운행거리 고정' 묶음, PERIOD_BUTTON_COLORS = '구간 조회로 입력' 묶음). 단추는 글자(이름)로 찾는다.
    기본값(#F0F0F0 / #000000) 그대로면 건드리지 않아 예전 모양 그대로다."""
    try:
        c = (getattr(settings, attr, None) or {}).get(str(btn.cget('text')))
        if not c:
            return
        bg, fg = c.get('bg', BTN_DEFAULT_BG), c.get('fg', BTN_DEFAULT_FG)
        if (bg.upper(), fg.upper()) != (BTN_DEFAULT_BG.upper(), BTN_DEFAULT_FG.upper()):
            btn.configure(bg=bg, fg=fg, activebackground=_pin_shade(bg), activeforeground=fg, disabledforeground=_pin_shade(fg, 0.45))
    except Exception:
        pass


def _color_pin_buttons_in(widget, attr):
    """widget 안의 모든 단추(tk.Button)에 _color_pin_button 을 적용한다. (안쪽 칸까지)"""
    try:
        kids = widget.winfo_children()
    except Exception:
        return
    for ch in kids:
        try:
            if ch.winfo_class() == 'Button':
                _color_pin_button(ch, attr)
        except Exception:
            pass
        _color_pin_buttons_in(ch, attr)


# [사용 설명] 창에 보이는 글: (제목, [줄, ...]). 대괄호 [ ] 안의 이름은 창에 실제로 있는 단추 이름과 같아야 한다 (단추 이름을 바꾸면 여기도 고칠 것).
_HELP_TITLE = "구간 조회로 고정값 입력 - 사용 설명"
_HELP_SECTIONS = [
    ("1. 이 창은 무엇을 하나요?",
     ["특정 날짜가 아니라 '주유 구간' 전체를 한 번에 보고, 고정하고 싶은 날의 운행거리만 골라 한꺼번에 고정값으로 넣는 창입니다.",
      "구간 = 시작 주유일(포함) ~ 다음 주유일(제외). 주유일 당일은 다음 구간에 속합니다."]),
    ("2. 날짜 하나로 조회하기",
     ["차량번호를 고르고 날짜를 입력한 뒤 [조회]를 누르면, 그 날짜가 속한 구간의 모든 날짜가 표로 나옵니다. (날짜 입력 칸에서 Enter 도 됩니다)",
      "날짜는 2026-10-14 / 10-14 처럼 쓸 수 있습니다. 조회한 (차량, 날짜)는 이력에 남고 [조회 이력 관리]에서 다시 조회하거나 지울 수 있습니다."]),
    ("3. 기간으로 조회하기",
     ["위에서 고른 차량번호에 시작 날짜와 마지막 날짜를 적고 [기간 조회]를 누르면, 그 기간과 겹치는 모든 구간이 한 표에 나옵니다.",
      "기간에 일부만 걸친 구간도 그 구간의 모든 날짜를 보여 줍니다. (고정값 합계 검사가 구간 전체를 기준으로 하기 때문입니다)",
      "구간이 많으면(7개 이상) 시간이 걸린다고 먼저 물어봅니다. 조회한 기간은 [기간 조회 이력 관리]에 따로 남고, 거기서 고르면 날짜 칸이 채워지고 바로 다시 조회됩니다."]),
    ("4. 마지막 처리 조회",
     ["'조회한 구간' 목록 오른쪽의 [마지막 처리 조회]는 마지막 실행에서 처리한 모든 구간을 차량별, 날짜별로 정렬해 한 표에 보여 줍니다.",
      "오랫동안 실행하지 않아 같은 차량의 구간 2~3개를 한꺼번에 처리했어도 구간마다 따로 구분됩니다.",
      "처리 기록이 아직 없으면 처리 로그에서 차량별 마지막 구간으로 대신 보여 주고, 그 사실을 안내합니다."]),
    ("5. 표 읽는 법",
     ["열: 연번 / 차량번호 / 날짜 / 현재 운행거리 / 고정할 값 / 목적지 수 / 목적지. 맨 위 열 이름은 목록을 스크롤해도 그대로 보입니다.",
      "연번은 구간마다 1부터 다시 시작하므로, 구간의 마지막 연번이 그 구간의 일지 개수입니다.",
      "'차량 ○○○○' 띠는 차량이 바뀔 때 나오고 차량마다 색이 번갈아 바뀝니다. '구간 시작 ~ 끝' 줄은 구간마다 나오며, 같은 차량의 구간 사이는 좁은 빈 줄로 구분됩니다.",
      "현재 운행거리는 일지에 저장된 값입니다. 읽을 수 없으면 - 로 표시됩니다."]),
    ("6. 고정할 값 입력하고 적용하기",
     ["고정하고 싶은 날의 '고정할 값' 칸에만 km(0 이상의 정수)를 적습니다. 비워 둔 날은 남은 거리를 자동으로 나눠 가집니다.",
      "고정값의 합계는 구간 총거리보다 클 수 없고, 구간의 모든 날을 고정했다면 합계가 총거리와 같아야 합니다. 표 아래 줄에 합계와 남는 거리가 표시됩니다.",
      "여러 구간을 이어서 조회해도 이미 적은 값은 유지됩니다. 다 적었으면 [입력한 값 적용]을 누르세요. 값을 적은 날이 모두 한꺼번에 고정값으로 들어갑니다. 닫으려면 [취소].",
      "이전에 적용했던 값이 남아 있어 처음부터 다시 적고 싶다면 [입력값 전체 지우기]를 누르세요. 조회한 모든 구간의 '고정할 값'이 한 번에 지워집니다. (한 번 더 확인합니다)"]),
    ("7. 현재 운행거리 칸의 색",
     ["현재 운행거리가 기준값 이상이면 칸에 색이 칠해집니다. 모두 6단계이며 기본값은 40 이상 엷은 초록, 50 이상 엷은 노랑, 60 이상 엷은 분홍, 70 이상 엷은 빨강입니다.",
      "5·6단계는 기본 기준값이 0(사용 안 함)입니다. 더 세분하고 싶을 때 기준값을 넣으면(예: 80, 90) 그 단계의 색이 적용됩니다.",
      "기준값(km)과 색은 [운행거리 색 설정]에서 바꿀 수 있습니다. 기준값 0 은 그 단계를 쓰지 않는다는 뜻이고, 단계 순서는 섞여도 되며 값이 클수록 큰 기준값의 색이 적용됩니다. 글자색은 배경에 맞춰 자동으로 정해집니다."]),
    ("8. 설정 단추",
     ["[사용 설명]: 지금 보고 계신 설명입니다.",
      "[운행거리 색 설정]: 위 7번의 6단계 기준값과 색을 바꿉니다. 미리보기로 확인하고 [확인]을 누르면 표에 바로 적용됩니다.",
      "[설정]: 화면 설정 창을 엽니다. 메인 화면·색상·글자·현황 화면·구간 조회 화면 메뉴가 모두 보이고, 처음에는 '구간 조회 화면' 메뉴가 열려 있습니다. [확인]은 이번 실행에만, [저장]은 적용하고 다음에도 계속 사용합니다.",
      "구간 조회 화면 메뉴의 값(창 크기, 색)은 이 창에 곧바로 적용됩니다. 메인 화면·색상·글자·현황 화면 메뉴의 값은 저장·적용되지만, 이미 떠 있는 첫 화면과 처리 현황 창에는 다음에 열 때 반영됩니다."]),
    ("9. 마우스 휠",
     ["이 창이 선택된 상태에서는 마우스 포인터가 어디에 있든 휠로 목록을 스크롤할 수 있습니다. 맨 위나 맨 아래에서는 더 움직이지 않습니다."]),
]


def put_text(entry, text):
    """tk.Entry 칸의 내용을 text 로 바꾼다. (tk.Entry 에는 set() 이 없으므로 지우고 다시 넣는다. set() 은 Combobox·StringVar 에만 있다)"""
    entry.delete(0, 'end')
    entry.insert(0, text)


def _recenter(win, parent):
    """win 을 parent(메인 화면) 정중앙에 다시 맞춘다. 창이 지금 실제로 차지하는 바깥 크기를 기준으로 하고, 그 모니터 밖으로는 나가지 않게 한다."""
    try:
        win.update_idletasks()
        parent.update_idletasks()
        _wx, _wy, ow, oh = _outer_box(win)
        px, py, pw, ph = _outer_box(parent)
        nx, ny = px + (pw - ow) // 2, py + (ph - oh) // 2
        area = _monitor_work_area(px + pw // 2, py + ph // 2)
        if area:
            nx = max(area[0], min(nx, area[2] - ow))
            ny = max(area[1], min(ny, area[3] - oh))
        win.geometry(f"+{nx}+{ny}")
    except Exception:
        pass


def _keep_centered(win, parent, track):
    """내용이 바뀌어 창 크기가 달라졌으면 정중앙에 다시 맞춘다. 사용자가 창을 직접 옮겼다면(마지막으로 맞춘 위치와 다르면) 건드리지 않는다.
    track = {'size': 마지막 크기, 'pos': 마지막으로 확인한 위치}. 처음 부르면 기준만 기록한다. (표를 그리기 직전과 직후에 부른다)"""
    try:
        win.update_idletasks()
        size, pos = (win.winfo_width(), win.winfo_height()), (win.winfo_x(), win.winfo_y())
    except Exception:
        return
    if track.get('size') is None:
        track['size'], track['pos'] = size, pos
        return
    if size == track['size']:
        return
    moved = pos != track['pos']
    track['size'] = size
    if moved:
        track['pos'] = pos
        return
    _recenter(win, parent)
    try:
        win.update_idletasks()
        track['size'], track['pos'] = (win.winfo_width(), win.winfo_height()), (win.winfo_x(), win.winfo_y())
    except Exception:
        pass


def _show_help(tk, parent):
    """[사용 설명] 창: _HELP_SECTIONS 의 설명을 제목별로 보여 주는 읽기 전용 창. [닫기] 또는 Esc 로 닫는다."""
    dlg = tk.Toplevel(parent)
    dlg.title(_HELP_TITLE)
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.grab_set()
    body = tk.Frame(dlg)
    body.grid(row=0, column=0, padx=10, pady=(10, 4), sticky='nsew')
    txt = tk.Text(body, wrap='word', width=92, height=30, padx=10, pady=8, relief='groove', bd=1)
    sb = tk.Scrollbar(body, orient='vertical', command=txt.yview)
    txt.configure(yscrollcommand=sb.set)
    txt.grid(row=0, column=0, sticky='nsew')
    sb.grid(row=0, column=1, sticky='ns')
    body.columnconfigure(0, weight=1)
    body.rowconfigure(0, weight=1)
    txt.tag_configure('h', font=('', 10, 'bold'), foreground='#1F2F5C', spacing1=10, spacing3=3)
    for heading, lines in _HELP_SECTIONS:
        txt.insert('end', heading + '\n', 'h')
        for ln in lines:
            txt.insert('end', '  ' + ln + '\n')
    txt.configure(state='disabled')                              # 읽기 전용
    tk.Button(dlg, text="닫기", width=10, command=dlg.destroy).grid(row=1, column=0, pady=(4, 10))
    dlg.bind('<Escape>', lambda ev: dlg.destroy())
    dlg.columnconfigure(0, weight=1)
    dlg.rowconfigure(0, weight=1)
    _center_on_parent(dlg, parent)
    parent.wait_window(dlg)


def _pin_cfg(name):
    """구간 조회 창의 크기·색상 값. settings.py(또는 화면 설정에서 바꾼 값)에 없으면 코드 기본값."""
    return getattr(settings, name, _PIN_DEFAULTS[name])


def _hex_rgb(color):
    """'#RRGGBB' 또는 '#RGB' -> (r, g, b). 형식이 틀리면 ValueError"""
    h = str(color).strip().lstrip('#')
    if len(h) == 3:
        h = ''.join(ch * 2 for ch in h)
    if len(h) != 6:
        raise ValueError(color)
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def _contrast_ratio(color_a, color_b):
    """두 색의 명암비 (1~21, 클수록 글자가 잘 보임. 4.5 이상이면 읽기 좋은 수준)"""
    def lum(rgb):
        lin = [(c / 255) / 12.92 if c / 255 <= 0.03928 else ((c / 255 + 0.055) / 1.055) ** 2.4 for c in rgb]
        return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]
    la, lb = lum(_hex_rgb(color_a)), lum(_hex_rgb(color_b))
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def _readable_text(bg):
    """배경색 bg 위에서 숫자가 가장 잘 보이는 글자색: 검정/흰색 중 명암비가 더 큰 쪽. 색을 못 읽으면 검정."""
    try:
        return '#FFFFFF' if _contrast_ratio('#FFFFFF', bg) > _contrast_ratio('#000000', bg) else '#000000'
    except (ValueError, TypeError):
        return '#000000'


def _km_levels():
    """현재 운행거리 색 단계들 [(기준값, 배경색), ...] 기준값이 작은 것부터. 기준값이 0 이하/비었거나 색이 비면 그 단계는 쓰지 않는다. (모두 6단계)"""
    levels = []
    for kt, kc in _KM_LEVEL_KEYS:
        try:
            t = float(_pin_cfg(kt))
        except (TypeError, ValueError):
            continue
        c = str(_pin_cfg(kc) or '').strip()
        if t > 0 and c:
            levels.append((t, c))
    return sorted(levels)


def _km_style(value):
    """현재 운행거리 값 -> 칸 모양(dict: bg, fg, font). 기준값 이상이면 그 단계의 색(여러 단계에 해당하면 가장 큰 기준값의 색),
    어느 기준에도 못 미치거나 값이 없으면 {} (기본 모양 그대로). 글자는 굵게, 글자색은 배경색에 맞춰 자동."""
    if value is None or isinstance(value, bool):
        return {}
    try:
        v = float(value)
    except (TypeError, ValueError):
        return {}
    hit = None
    for t, c in _km_levels():
        if v >= t:
            hit = c
    if hit is None:
        return {}
    return dict(bg=hit, fg=_readable_text(hit), font=('', 9, 'bold'))


def _ui_snapshot():
    """화면 설정 항목 전체의 현재 값. (저장할 때 '_ui' 전체를 새로 쓰므로, 일부만 넘기면 다른 화면 설정이 지워진다 -> 항상 전체를 넘긴다)
    settings.py 에 아직 없는 구간 조회 화면 항목은 코드 기본값으로 채운다."""
    out = {}
    for k, _l, _kind, _t in UI_SPECS:
        try:
            out[k] = _ui_get(k)
        except KeyError:
            out[k] = _PIN_DEFAULTS.get(k)
    return out


def _open_screen_settings(parent):
    """[설정] 단추: 화면 설정 창을 모든 메뉴(메인 화면·색상·글자·현황 화면·구간 조회 화면)와 함께 열고, 처음에는 '구간 조회 화면' 메뉴가 열려 있게 한다.
    화면 설정 창(ui_screen.ask_screen_options)이 메뉴를 만든 직후(창이 처음 그려질 때) 그 메뉴 단추를 눌러 둔다.
    - 화면 설정 창이 쓰는 메뉴 틀(_make_color_tabs)을 이 호출 동안만 한 겹 감싸서 처음 메뉴를 정한다. 호출이 끝나면 반드시 원래대로 돌려놓는다.
    - 메뉴를 고르지 못해도(틀의 구조가 다르면) 화면 설정 창은 처음 메뉴(메인 화면)로 정상적으로 열린다.
    반환: 화면 설정 창에서 [확인]/[저장]했으면 True, 아니면 False"""
    import ui_screen
    orig = getattr(ui_screen, '_make_color_tabs', None)

    def make(tk_, master):
        nb = orig(tk_, master)

        def pick():
            try:
                for btn, frame in nb.items:
                    if str(btn.cget('text')).strip() == _SCREEN_TAB:
                        nb.select(frame)
                        break
            except Exception:
                pass
        try:
            nb.after(0, pick)                                    # 모든 메뉴가 추가된 뒤(창이 열려 이벤트가 돌 때) 실행
        except Exception:
            pass
        return nb

    if orig is not None:
        ui_screen._make_color_tabs = make
    try:
        return bool(ui_screen.ask_screen_options(parent))
    finally:
        if orig is not None:
            ui_screen._make_color_tabs = orig


def _ask_km_colors(tk, ttk, messagebox, parent):
    """[운행거리 색 설정] 창. 현재 운행거리 색 6단계의 기준값(km 이상)과 배경색을 고치고, 오른쪽 미리보기로 글자가 잘 보이는지 확인한다.
    - 기준값: 0 이상의 정수 (0 = 그 단계를 쓰지 않음). 기본값은 1~4단계 40/50/60/70, 5·6단계는 0. 순서가 뒤섞여도 되며 값이 클수록 큰 기준값의 색이 적용된다.
    - 배경색: 목록에서 고르거나 #RRGGBB 를 직접 입력. 글자색은 자동.
    - [확인]: 값을 적용(+체크 시 저장). [기본값 복원]: 코드에 적힌 원래 값으로 되돌려 보여 준다(확인을 눌러야 적용).
    반환: 적용했으면 True, 취소/닫기는 False"""
    if not _UI_DEFAULTS:                                           # 코드에 적힌 원래 값을 처음 한 번 기억 (화면 설정 창과 같은 방식)
        _UI_DEFAULTS.update(_ui_snapshot())
    dlg = tk.Toplevel(parent)
    dlg.title("현재 운행거리 색 설정")
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.grab_set()
    result = {'ok': False}
    n = len(_KM_LEVEL_KEYS)
    tk.Label(dlg, justify='left', fg='#1F2F5C', font=('', 10, 'bold'),
             text="현재 운행거리(km)가 기준값 이상이면 그 단계의 배경색으로 칸을 칠합니다."
             ).grid(row=0, column=0, columnspan=5, padx=12, pady=(10, 2), sticky='w')
    tk.Label(dlg, justify='left', fg='#555555',
             text=f"모두 {n}단계. 기준값 0 = 그 단계를 쓰지 않음 (5·6단계는 기본 0). 여러 단계에 해당하면 가장 큰 기준값의 색이 적용됩니다. 글자색은 배경에 맞춰 자동으로 정해집니다."
             ).grid(row=1, column=0, columnspan=5, padx=12, pady=(0, 6), sticky='w')
    for c, h in enumerate(("단계", "기준값 (km 이상)", "배경색 (목록에서 고르거나 #RRGGBB 입력)", "색 선택", "미리보기")):
        tk.Label(dlg, text=h, **dict(font=('', 9, 'bold'), bg=_pin_cfg('PIN_HEAD_BG'), fg=_pin_cfg('PIN_HEAD_FG'), relief='ridge', bd=2, pady=4)
                 ).grid(row=2, column=c, padx=(12 if c == 0 else 0, 12 if c == 4 else 0), sticky='ew')
    km_values = [str(v) for v in getattr(specs, '_PIN_KM_LIST', [0, 30, 40, 50, 60, 70, 80, 90, 100])]
    only_digits = dlg.register(lambda P: P == '' or P.isdigit())
    boxes_t, boxes_c, previews = [], [], []

    def refresh(i):
        """i 번째 단계의 미리보기 칸을 지금 입력한 값으로 다시 칠한다."""
        try:
            color = _text_to_color(boxes_c[i].get())
        except ValueError:
            previews[i].config(text="색 오류", bg=_pin_cfg('PIN_RO_BG'), fg='#CC0000', font=('', 9, 'bold'))
            return
        t = boxes_t[i].get().strip()
        sample = "사용 안 함" if t in ('', '0') else t
        previews[i].config(text=sample, bg=color, fg=_readable_text(color), font=('', 9, 'bold'))

    def choose(i):
        """[선택]: Windows 색 선택 창을 열어 i 번째 단계의 배경색을 고른다. 취소하면 그대로."""
        from tkinter import colorchooser
        try:
            init = _text_to_color(boxes_c[i].get())
        except ValueError:
            init = '#FFFFFF'
        _rgb, hexv = colorchooser.askcolor(color=init, parent=dlg, title=f"{i + 1}단계 배경색")
        if hexv:
            boxes_c[i].set(_color_to_text(hexv.upper()))
            refresh(i)

    for i, (kt, kc) in enumerate(_KM_LEVEL_KEYS):
        r = 3 + i
        tk.Label(dlg, text=f"{i + 1}단계", relief='groove', bd=1, padx=6, pady=3).grid(row=r, column=0, padx=(12, 0), pady=2, sticky='ew')
        bt = ttk.Combobox(dlg, values=km_values, width=10, justify='center')
        try:                                                       # 소수 기준값(settings.py 에 직접 적은 경우)은 그대로 보여 줘서 조용히 잘리지 않게 한다 (확인 시 정수가 아니면 안내)
            f_ = float(_pin_cfg(kt))
            bt.set(str(int(f_)) if f_ == int(f_) else str(_pin_cfg(kt)))
        except (TypeError, ValueError):
            bt.set('0')
        bt.config(validate='key', validatecommand=(only_digits, '%P'))
        bt.grid(row=r, column=1, padx=6, pady=2)
        bc = ttk.Combobox(dlg, values=_ui_values(('color',)), width=28, justify='center')
        bc.set(_color_to_text(_pin_cfg(kc)))
        bc.grid(row=r, column=2, padx=6, pady=2, sticky='ew')
        tk.Button(dlg, text="선택", command=lambda k=i: choose(k)).grid(row=r, column=3, padx=(0, 6), pady=2)      # 배경색과 미리보기 사이: 색 선택 창
        pv = tk.Label(dlg, width=12, relief='groove', bd=1, pady=3)
        pv.grid(row=r, column=4, padx=(0, 12), pady=2, sticky='ew')
        boxes_t.append(bt)
        boxes_c.append(bc)
        previews.append(pv)
        for w in (bt, bc):
            w.bind('<<ComboboxSelected>>', lambda ev, k=i: refresh(k))
            w.bind('<KeyRelease>', lambda ev, k=i: refresh(k))
        refresh(i)

    save_var = tk.BooleanVar(value=True)
    tk.Checkbutton(dlg, variable=save_var, anchor='w', text="이 설정을 다음에도 계속 사용 (체크 해제 시 한번만 적용)"
                   ).grid(row=3 + n, column=0, columnspan=5, padx=10, pady=(8, 0), sticky='w')
    tk.Label(dlg, fg='gray', anchor='w', text=f"저장 위치: {settings.PATH_CONFIG_FILE}").grid(row=4 + n, column=0, columnspan=5, padx=12, sticky='w')

    def reset():
        for i, (kt, kc) in enumerate(_KM_LEVEL_KEYS):
            boxes_t[i].set(str(_UI_DEFAULTS.get(kt, _PIN_DEFAULTS[kt])))
            boxes_c[i].set(_color_to_text(_UI_DEFAULTS.get(kc, _PIN_DEFAULTS[kc])))
            refresh(i)

    def on_ok():
        new, errors = {}, []
        for i, (kt, kc) in enumerate(_KM_LEVEL_KEYS):
            txt = boxes_t[i].get().strip() or '0'
            try:
                tv = int(txt)
                if tv < 0:
                    raise ValueError
            except ValueError:
                errors.append(f"{i + 1}단계 기준값: 0 이상의 정수로 입력하세요. (입력값: {txt})")
                tv = None
            try:
                cv = _text_to_color(boxes_c[i].get())
            except ValueError as ex:
                errors.append(f"{i + 1}단계 배경색: {ex}")
                cv = None
            new[kt], new[kc] = tv, cv
        if errors:
            messagebox.showerror("입력 오류", "\n".join(errors), parent=dlg)
            return
        for k, v in new.items():
            _ui_set(k, v)
        if save_var.get():
            print(f"[안내] {_save_ui(_ui_snapshot())}")                     # 다른 화면 설정이 지워지지 않도록 전체 값을 넘긴다
        else:
            print("[안내] 운행거리 색 설정은 이번 실행에만 적용합니다. (저장된 설정은 그대로)")
        result['ok'] = True
        dlg.destroy()

    bar = tk.Frame(dlg)
    bar.grid(row=5 + n, column=0, columnspan=5, padx=10, pady=10, sticky='ew')
    tk.Button(bar, text="기본값 복원", command=reset).pack(side='left')
    tk.Button(bar, text="확인", width=8, command=on_ok).pack(side='left', padx=12)
    tk.Button(bar, text="취소", width=8, command=dlg.destroy).pack(side='right')
    dlg.columnconfigure(2, weight=1)
    _center_on_parent(dlg, parent)
    parent.wait_window(dlg)
    return result['ok']


def _pin_styles():
    """표의 칸 모양들. 화면 설정에서 색을 바꾸면 다음에 그릴 때부터 바뀐 색을 쓴다."""
    return {
        'head': dict(font=('', 9, 'bold'), bg=_pin_cfg('PIN_HEAD_BG'), fg=_pin_cfg('PIN_HEAD_FG'), relief='ridge', bd=2, pady=4),
        'cell': dict(relief='groove', bd=1, padx=6, pady=3),
        'ro': dict(bg=_pin_cfg('PIN_RO_BG'), fg=_pin_cfg('PIN_RO_FG'), relief='groove', bd=1, padx=6, pady=3),          # '기본값' 칸과 같은 모양
        'period': dict(bg=_pin_cfg('PIN_PERIOD_BG'), fg=_pin_cfg('PIN_PERIOD_FG'), relief='groove', bd=1, padx=6, pady=3),
    }


def _car_colors(idx):
    """idx 번째(0부터) 차량의 (띠 배경, 띠 글자, 차량번호 칸 배경). 차량이 바뀔 때마다 1 / 2 번 색을 번갈아 쓴다."""
    two = idx % 2 == 1
    return (_pin_cfg('PIN_CAR_BG2' if two else 'PIN_CAR_BG'), _pin_cfg('PIN_CAR_FG'), _pin_cfg('PIN_CARNO_BG2' if two else 'PIN_CARNO_BG'))


def _dest_wraplength(canvas_width, other_cols_width):
    """'목적지' 칸의 줄바꿈 폭 = 표 전체 폭 - 나머지 열 폭(여백 포함). 너무 좁아지지 않게 최소값을 둔다."""
    return max(_DEST_MIN_WRAP, int(canvas_width) - int(other_cols_width) - 24)


def _sync_scrollregion(canvas):
    """스크롤 범위 = (내용 크기, 보이는 창 크기) 중 큰 쪽. 내용이 창보다 짧을 때 위쪽에 빈 공간이 생기는 이동을 막는다."""
    try:
        bb = canvas.bbox('all')
        if not bb:
            return
        w = max(int(bb[2]), int(canvas.winfo_width()))
        h = max(int(bb[3]), int(canvas.winfo_height()))
    except (TypeError, ValueError):
        return
    canvas.configure(scrollregion=(0, 0, w, h))


def _wheel_scroller(canvas):
    """마우스 휠로 canvas 를 세로 스크롤하는 처리 함수. 창(Toplevel)에 묶어 두면 포인터가 어디에 있든 동작한다. 처리 후 'break' 로 다른 처리를 막는다.
    이미 맨 위인데 더 올리거나, 맨 아래인데 더 내리면(또는 내용이 창보다 짧으면) 움직이지 않는다."""
    def on_wheel(ev):
        try:
            d = int(ev.delta)
        except (TypeError, ValueError, AttributeError):
            return None
        if d == 0:
            return 'break'
        try:
            first, last = canvas.yview()
            if (first <= 0.0 and last >= 1.0) or (d > 0 and first <= 0.0) or (d < 0 and last >= 1.0):
                return 'break'
        except (TypeError, ValueError):
            pass
        steps = max(1, abs(d) // 120)
        canvas.yview_scroll(-steps if d > 0 else steps, 'units')
        return 'break'
    return on_wheel


def _manage_history(tk, ttk, messagebox, parent, title, intro, load, delete, key_of, text_of, result_of, confirm_text):
    """이력 관리 창의 공통 틀. 이력을 하나 체크하면 나머지는 비활성화되어 고를 수 없고(체크를 풀면 다시 고를 수 있음),
    그 하나를 [선택 조회]로 다시 조회하거나 [선택 삭제]로 이력에서 지운다. 차량별 필터(항목의 첫 값=차량), 연번 표시.
    load() -> 항목 목록(최근 것이 위)  /  delete([항목]) -> 지운 개수  /  key_of(항목) -> 고유 키  /  text_of(항목) -> 한 줄 글자
    result_of(항목) -> 선택 조회 때 돌려줄 값  /  confirm_text(항목) -> 삭제 확인 창에 보일 글자
    반환: [result_of(선택한 항목)] (항상 1개) / 그냥 닫으면 None"""
    dlg = tk.Toplevel(parent)
    dlg.title(title)
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.grab_set()
    result = {'sel': None}
    tk.Label(dlg, justify='left', text=intro).grid(row=0, column=0, columnspan=2, padx=10, pady=(8, 4), sticky='w')
    top = tk.Frame(dlg)
    top.grid(row=1, column=0, columnspan=2, padx=10, sticky='ew')
    tk.Label(top, text="차량 필터:").pack(side='left')
    flt = ttk.Combobox(top, values=['전체'], width=10, state='readonly', justify='center')
    flt.set('전체')
    flt.pack(side='left', padx=6)
    cnt_var = tk.StringVar(value='')
    tk.Label(top, textvariable=cnt_var, fg='#555555').pack(side='right')
    canvas = tk.Canvas(dlg, width=520, height=260, highlightthickness=1, highlightbackground='#999999')
    sb = tk.Scrollbar(dlg, orient='vertical', command=canvas.yview)
    canvas.configure(yscrollcommand=sb.set)
    canvas.grid(row=2, column=0, padx=(10, 0), pady=6, sticky='nsew')
    sb.grid(row=2, column=1, padx=(0, 10), pady=6, sticky='ns')
    inner = tk.Frame(canvas)
    canvas.create_window((0, 0), window=inner, anchor='nw')
    inner.bind('<Configure>', lambda ev: _sync_scrollregion(canvas))
    canvas.bind('<Configure>', lambda ev: _sync_scrollregion(canvas))
    on_wheel = _wheel_scroller(canvas)
    dlg.bind('<MouseWheel>', on_wheel)                 # 이 창이 선택돼 있으면 포인터 위치와 상관없이 목록 스크롤
    flt.bind('<MouseWheel>', on_wheel)
    flags = {}                                   # 키 -> BooleanVar
    boxes = {}                                   # 키 -> 지금 보이는 Checkbutton
    state = {'entries': []}

    def visible():
        want = flt.get()
        return [e for e in state['entries'] if want in ('', '전체') or e[0] == want]

    def sync(*_a):
        """하나라도 체크돼 있으면 체크된 것만 남기고 나머지는 비활성화, 아무것도 없으면 모두 다시 활성화"""
        chosen = [k for k in boxes if flags[k].get()]
        for k, cb in boxes.items():
            try:
                cb.config(state='disabled' if chosen and k not in chosen else 'normal')
            except Exception:
                pass

    def rebuild(ev=None):
        boxes.clear()
        if ev is not None:                       # 차량 필터를 바꾸면 선택을 모두 풀고 처음부터 다시 고른다
            for v in flags.values():
                v.set(False)
        state['entries'] = load()
        cars_all = sorted({e[0] for e in state['entries']})
        flt.config(values=['전체'] + cars_all)
        if flt.get() not in ['전체'] + cars_all:
            flt.set('전체')
        for w in inner.winfo_children():
            w.destroy()
        vis = visible()
        for no, e in enumerate(vis, start=1):
            key = key_of(e)
            if key not in flags:
                flags[key] = tk.BooleanVar(value=False)
                flags[key].trace_add('write', sync)
            cb = tk.Checkbutton(inner, variable=flags[key], anchor='w', justify='left', text=f"{no:>2}.  {text_of(e)}")
            cb.grid(row=no - 1, column=0, sticky='w', padx=6, pady=1)
            boxes[key] = cb
        cnt_var.set(f"{len(vis)}건 표시 / 전체 {len(state['entries'])}건")
        canvas.yview_moveto(0)
        sync()

    def picked():
        return [e for e in visible() if key_of(e) in flags and flags[key_of(e)].get()]

    def clear_choice():
        for v in flags.values():
            v.set(False)

    def on_load():
        sel = picked()
        if not sel:
            messagebox.showwarning("안내", "선택한 항목이 없습니다.", parent=dlg)
            return
        result['sel'] = [result_of(sel[0])]
        dlg.destroy()

    def on_delete():
        sel = picked()
        if not sel:
            messagebox.showwarning("안내", "선택한 항목이 없습니다.", parent=dlg)
            return
        e = sel[0]
        if not messagebox.askyesno("조회 이력 지우기", f"다음 조회 이력을 지울까요?\n\n{confirm_text(e)}\n\n※ 지운 이력은 되돌릴 수 없습니다.", parent=dlg):
            return
        try:
            n = delete([e])
        except OSError as ex:
            messagebox.showerror("조회 이력 지우기", f"지우지 못했습니다.\n{ex}", parent=dlg)
            return
        flags.pop(key_of(e), None)
        print(f"[안내] {title} - 이력 {n}건을 지웠습니다.")
        rebuild()

    flt.bind('<<ComboboxSelected>>', rebuild)
    bar = tk.Frame(dlg)
    bar.grid(row=3, column=0, columnspan=2, padx=10, pady=(0, 10), sticky='ew')
    tk.Button(bar, text="선택 해제", command=clear_choice).pack(side='left', padx=2)
    tk.Button(bar, text="선택 조회", width=10, command=on_load).pack(side='left', padx=(14, 2))
    tk.Button(bar, text="선택 삭제", width=10, command=on_delete).pack(side='left', padx=2)
    tk.Button(bar, text="닫기", width=8, command=dlg.destroy).pack(side='right')
    dlg.columnconfigure(0, weight=1)
    dlg.rowconfigure(2, weight=1)
    rebuild()
    _center_on_parent(dlg, parent)
    parent.wait_window(dlg)
    return result['sel']


def _manage_query_history(tk, ttk, messagebox, parent):
    """구간 조회(차량 + 날짜 한 개) 이력 관리 창. 반환: [(차량, 조회한 날짜)] / 그냥 닫으면 None"""
    def line(e):
        return f"{e[0]}  조회일 {e[1]}  (구간 {e[2]} ~ {e[3]})  {e[4]}"
    return _manage_history(tk, ttk, messagebox, parent, "구간 조회 이력 관리",
                           "이력을 하나 선택하면 나머지는 선택할 수 없게 됩니다. (선택을 풀면 다시 고를 수 있습니다)",
                           lambda: _period_query_entries(load_period_query_history()), _delete_period_query_entries,
                           lambda e: (e[0], e[1]), line, lambda e: (e[0], e[1]), line)


def _manage_range_history(tk, ttk, messagebox, parent):
    """기간 조회(차량 + 시작 날짜 ~ 마지막 날짜) 이력 관리 창. 반환: [(차량, 시작, 마지막)] / 그냥 닫으면 None"""
    def line(e):
        return f"{e[0]}  기간 {e[1]} ~ {e[2]}  (조회 {e[3]})"
    return _manage_history(tk, ttk, messagebox, parent, "기간 조회 이력 관리",
                           "기간 조회 이력입니다. 하나를 선택하면 나머지는 선택할 수 없게 됩니다. (선택을 풀면 다시 고를 수 있습니다)",
                           lambda: _range_query_entries(load_range_query_history()), _delete_range_query_entries,
                           lambda e: (e[0], e[1], e[2]), line, lambda e: (e[0], e[1], e[2]), line)


def _page_order(files):
    """같은 날짜 일지들을 장 순서로 정렬한다: 첫 장(번호 없음) -> '-1' -> '-2' ... (예: 07월17일, 07월17일-1, 07월17일-2).
    가장 짧은 이름을 첫 장으로 보고, 그 뒤에 '-숫자' 가 붙은 이름을 숫자 순서로 놓는다. 어느 쪽도 아니면 이름순. files = 일지 정보 dict 목록(filename 포함)"""
    stems = [(re.sub(r'\.xlsx$', '', f['filename'], flags=re.I), f) for f in files]
    base = min((s for s, _f in stems), key=len)

    def key(sf):
        s, _f = sf
        if s == base:
            return (0, s)
        m = re.fullmatch(r'-(\d+)', s[len(base):]) if s.startswith(base) else None
        return (int(m.group(1)) if m else 10 ** 6, s)
    return [f for _s, f in sorted(stems, key=key)]


def _day_pages(car, start, end):
    """구간(start <= 날짜 < end)의 일지를 날짜별로 모은다 -> {'YYYY-MM-DD': [일지 경로(장 순서), ...]}.
    같은 날짜 일지가 여러 장이면(예: 07월17일, 07월17일-1, 07월17일-2) 모든 장을 담는다. 폴더를 못 찾거나 읽지 못하면 {} (그때는 첫 장만 쓴다)."""
    try:
        import engine
        folder = engine.find_car_folder(car)
        if not folder:
            return {}
        items = engine.collect_log_files(folder, car, str(start)[:4])
    except Exception:
        return {}
    by_date = {}
    for it in items:
        if start <= it['date'] < end:
            by_date.setdefault(it['date'], []).append(it)
    return {d: [f['path'] for f in _page_order(v)] for d, v in by_date.items()}


def _ask_period_pins(tk, ttk, messagebox, parent, mileage, year_of, existing):
    """구간 조회 창. 차량번호+날짜 -> 그 날짜가 속한 주유 구간의 일지를 모두 보여 준다.
    표(열 순서): 연번 / 차량번호 / 날짜 / 현재 운행거리 / 고정할 값 / 목적지 수 / 목적지.  '고정할 값'을 적은 날만 고정값으로 돌려준다.
    - [입력값 전체 지우기]: 조회한 모든 구간의 '고정할 값'을 한 번에 지우고(확인 질문 있음), 미리 채워져 있던 값(existing)도 비운다.
    - 창은 메인 화면(부모) 정중앙에 뜨고, 처음 조회해 표가 그려지거나 크기 설정이 바뀌어 창 크기가 달라지면 다시 정중앙에 맞춘다. (_recenter / _keep_centered)
    - 맨 윗줄(line1): 왼쪽 [차량번호·날짜·조회·조회 이력 관리], 오른쪽 [사용 설명][운행거리 색 설정][설정] 단추를 한 줄에 같은 높이(세로 가운데)로 놓는다.
    - 사용 방법 설명은 창에 늘어놓지 않고 [사용 설명] 단추로 설명 창을 연다. (_show_help / _HELP_SECTIONS)
    - 연번은 구간마다 1부터 다시 시작한다. (그 구간의 일지가 몇 개인지 바로 알 수 있도록)
    - '현재 운행거리' 칸은 기준값 이상이면 6단계 색(기본 40 초록 / 50 노랑 / 60 분홍 / 70 빨강, 5·6단계는 기본 사용 안 함)으로 칠한다. (_km_style)
      [운행거리 색 설정] 단추로 기준값과 색을 바로 고친다. (_ask_km_colors)
    - 컬럼명(머리글)은 목록 위에 따로 놓여 있어 목록을 스크롤해도 그 자리에 보인다. (열 폭은 목록과 맞춘다)
    - 마우스 휠: 이 창이 선택돼 있으면 포인터가 어디에 있든 목록이 스크롤된다. 맨 위/맨 아래에서는 더 움직이지 않는다.
    - 버튼 배치: 첫 줄 [조회][조회 이력 관리](날짜 조회) + 오른쪽 끝 [사용 설명][운행거리 색 설정][설정], 둘째 줄 [기간 조회][기간 조회 이력 관리](기간 조회, 별도 이력),
      '조회한 구간' 목록 오른쪽 옆에 [마지막 처리 조회], 맨 아래 [입력한 값 적용][입력값 전체 지우기] ... [취소]
    - [기간 조회]: 차량번호를 고르고 시작 날짜 ~ 마지막 날짜를 적으면, 그 기간과 겹치는 모든 구간(구간 전체)을 한 표에 보여 준다.
      조회에 성공한 (차량, 기간)은 '기간 조회 이력'(기간 조회 JSON)에 남고, [기간 조회 이력 관리]에서 다시 조회하거나 지울 수 있다.
    - [설정] 단추: 화면 설정 창을 모든 메뉴(메인 화면·색상·글자·현황 화면·구간 조회 화면)와 함께 열고 처음에는 '구간 조회 화면' 메뉴를 열어 둔다. (_open_screen_settings)
      [확인]은 이번 실행에만, [저장]은 적용하고 다음에도 계속 사용한다. 구간 조회 화면 메뉴의 값은 이 창에 곧바로 적용되고,
      나머지 메뉴의 값은 저장·적용되지만 이미 떠 있는 첫 화면·현황 창에는 다음에 열 때 반영된다.
      차량이 바뀔 때마다 차량 띠와 차량번호 칸 색을 두 가지로 번갈아 칠해 차량을 구분한다. (색 값: settings.py PIN_*)
    구분: 차량마다 '차량 ○○○○' 띠, 구간마다 '구간 시작 ~ 끝 (총거리·일지·목적지)' 줄을 두고, 차량 사이는 넓게, 같은 차량의 구간 사이는 좁게 비운다.
    [마지막 처리 조회]: 마지막 실행에서 처리한 모든 (차량, 구간)을 차량 -> 날짜 순으로 정렬해 한 표에 보여 준다.
    - 조회한 (차량, 날짜)는 이력(구간 조회 JSON)에 남고, [조회 이력 관리]에서 다시 조회하거나 지울 수 있다.
    - 여러 구간을 이어서 조회해도 앞에서 입력한 값은 유지되고, '조회한 구간' 목록에서 골라 다시 볼 수 있다.
    - existing: {(차량, 날짜): km 글자}  이미 메인 입력 창에 있는 값 -> 같은 날이면 미리 채워 준다.
    반환: [(차량, 날짜, km), ...] / 취소하면 None"""
    cars = sorted(mileage.keys())
    dlg = tk.Toplevel(parent)
    dlg.title("구간 조회로 고정값 입력")
    _hide_until_ready(dlg)                                      # 다 만들고 정중앙에 놓은 뒤 서서히 보이게 (처음 뜰 때 위치가 튀지 않게)
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.grab_set()
    result = {'sel': None}
    periods = {}              # (차량, 시작일, 끝일) -> {'dist','days','cur','dests','vars'}
    labels = {}               # 조회한 구간 목록의 글자 -> [구간 키, ...]
    multi = {}                # 여러 구간을 한 번에 보는 항목(마지막 처리/기간 조회)의 글자 -> 안내 문구
    state = {'keys': [], 'width': 820, 'colw': None, 'info': None, 'label': None, 'sized': False}
    track = {'size': None, 'pos': None}                          # 창이 늘어났을 때 다시 정중앙에 맞추기 위한 기록 (_keep_centered)
    fit_w = {'heads': [], 'dest': []}      # 맨 위 머리글들 / 지금 보이는 표의 목적지 칸들 (폭 맞춤용)
    col_cells = [[] for _ in range(_DEST_COL)]      # 지금 보이는 표의 열별 칸들 (머리글과 열 폭을 맞추기 위해)

    query_box = tk.Frame(dlg)
    query_box.grid(row=1, column=0, columnspan=2, padx=10, pady=(8, 0), sticky='ew')
    line1 = tk.Frame(query_box)
    line1.pack(side='top', fill='x')
    top = tk.Frame(line1)
    top.pack(side='left', anchor='center')
    tk.Label(top, text="차량번호").pack(side='left')
    cb_car = ttk.Combobox(top, values=cars, width=10, justify='center')
    cb_car.pack(side='left', padx=(4, 10))
    tk.Label(top, text="날짜").pack(side='left')
    e_date = tk.Entry(top, width=14, justify='center')
    e_date.pack(side='left', padx=(4, 10))
    btn_query = tk.Button(top, text="조회", width=8)
    btn_query.pack(side='left')
    btn_hist = tk.Button(top, text="조회 이력 관리", width=14)
    btn_hist.pack(side='left', padx=(10, 0))
    btns = tk.Frame(line1)                                                       # 같은 줄 오른쪽 끝 단추 묶음 (위쪽 여백 없이 가운데 맞춤)
    btns.pack(side='right', anchor='center')
    btn_screen = tk.Button(btns, text="설정", width=10)                         # 화면 설정 창(모든 메뉴, 처음엔 '구간 조회 화면')
    btn_screen.pack(side='right', padx=(10, 0))
    btn_km = tk.Button(btns, text="운행거리 색 설정", width=14)                 # [설정] 왼쪽 옆: 현재 운행거리 색 기준값·색을 바로 고침
    btn_km.pack(side='right', padx=(10, 0))
    btn_help = tk.Button(btns, text="사용 설명", width=10)                      # [운행거리 색 설정] 왼쪽 옆: 사용 방법 설명 창
    btn_help.pack(side='right', padx=(10, 0))
    range_row = tk.Frame(query_box)                      # 위에서 고른 차량번호 + 시작 날짜 ~ 마지막 날짜
    range_row.pack(side='top', fill='x', pady=(6, 0))
    tk.Label(range_row, text="기간 조회 (위에서 고른 차량)   시작 날짜").pack(side='left')
    e_from = tk.Entry(range_row, width=14, justify='center')
    e_from.pack(side='left', padx=(4, 6))
    tk.Label(range_row, text="~  마지막 날짜").pack(side='left')
    e_to = tk.Entry(range_row, width=14, justify='center')
    e_to.pack(side='left', padx=(4, 10))
    btn_range = tk.Button(range_row, text="기간 조회", width=10)
    btn_range.pack(side='left')
    btn_range_hist = tk.Button(range_row, text="기간 조회 이력 관리", width=18)       # [기간 조회] 오른쪽 옆: 기간 조회만 따로 관리하는 이력
    btn_range_hist.pack(side='left', padx=(10, 0))

    sel_row = tk.Frame(dlg)
    sel_row.grid(row=2, column=0, columnspan=2, padx=10, pady=(6, 0), sticky='ew')
    tk.Label(sel_row, text="조회한 구간").pack(side='left')
    cb_period = ttk.Combobox(sel_row, values=[], width=44, state='readonly', justify='center')
    cb_period.pack(side='left', padx=6)
    btn_last = tk.Button(sel_row, text="마지막 처리 조회", width=14)                 # '조회한 구간' 목록 오른쪽 옆
    btn_last.pack(side='left', padx=(6, 0))
    info_var = tk.StringVar(value='')
    tk.Label(dlg, textvariable=info_var, justify='left').grid(row=3, column=0, columnspan=2, padx=10, pady=(4, 0), sticky='w')

    head_frame = tk.Frame(dlg)                           # 맨 위 컬럼명(머리글): 스크롤되는 목록 밖에 따로 두어 목록을 움직여도 그 자리에 고정된다
    head_frame.grid(row=4, column=0, padx=(10, 0), pady=(6, 0), sticky='ew')
    head_frame.columnconfigure(_DEST_COL, weight=1)
    for c, h in enumerate(_PERIOD_HEADERS):
        hl = tk.Label(head_frame, text=h, **_pin_styles()['head'])
        hl.grid(row=0, column=c, sticky='ew')
        fit_w['heads'].append(hl)

    canvas = tk.Canvas(dlg, width=860, height=340, highlightthickness=0)
    sb = tk.Scrollbar(dlg, orient='vertical', command=canvas.yview)
    canvas.configure(yscrollcommand=sb.set)
    canvas.grid(row=5, column=0, padx=(10, 0), pady=(0, 6), sticky='nsew')
    sb.grid(row=5, column=1, padx=(0, 10), pady=(0, 6), sticky='ns')
    inner = tk.Frame(canvas)
    win_id = canvas.create_window((0, 0), window=inner, anchor='nw')
    inner.columnconfigure(_DEST_COL, weight=1)                 # 남는 가로 폭은 '목적지' 열이 모두 차지
    inner.bind('<Configure>', lambda ev: _sync_scrollregion(canvas))
    on_wheel = _wheel_scroller(canvas)
    dlg.bind('<MouseWheel>', on_wheel)         # 이 창이 선택돼 있으면 포인터가 어디에 있든 목록 스크롤
    cb_car.bind('<MouseWheel>', on_wheel)      # 콤보 상자는 휠로 값이 바뀌므로 따로 막고 스크롤만 한다
    cb_period.bind('<MouseWheel>', on_wheel)

    def fit_dest(width):
        """표 전체 폭을 창(캔버스) 폭에 맞추고, 목적지 글자의 줄바꿈 폭을 그에 맞게 다시 정한다."""
        state['width'] = width
        try:
            other = sum(state['colw']) if state['colw'] else sum(int(h.winfo_reqwidth()) for h in fit_w['heads'][:_DEST_COL])
        except (TypeError, ValueError):
            other = _DEST_FALLBACK_OTHER
        wrap = _dest_wraplength(width, other)
        for lb in fit_w['dest']:
            lb.config(wraplength=wrap)

    def align_columns():
        """머리글 줄과 목록의 열 폭을 같게 맞춘다 (열마다 머리글·칸 중 가장 넓은 폭을 두 쪽의 최소 폭으로)."""
        try:
            widths = []
            for c in range(_DEST_COL):
                w = int(fit_w['heads'][c].winfo_reqwidth())
                for x in col_cells[c]:
                    w = max(w, int(x.winfo_reqwidth()) + (_ENTRY_PAD if c == _ENTRY_COL else 0))
                widths.append(w)
        except (TypeError, ValueError):
            state['colw'] = None
            return
        state['colw'] = widths
        for c, w in enumerate(widths):
            head_frame.columnconfigure(c, minsize=w)
            inner.columnconfigure(c, minsize=w)

    def on_canvas_resize(ev):
        canvas.itemconfigure(win_id, width=ev.width)           # 표(안쪽 틀)가 창 폭을 가득 채우도록 (머리글 줄도 같은 폭)
        fit_dest(ev.width)
        _sync_scrollregion(canvas)

    canvas.bind('<Configure>', on_canvas_resize)

    sum_var = tk.StringVar(value='')
    tk.Label(dlg, textvariable=sum_var, justify='left').grid(row=6, column=0, columnspan=2, padx=10, sticky='w')
    bar = tk.Frame(dlg)
    bar.grid(row=7, column=0, columnspan=2, padx=10, pady=8, sticky='ew')
    btn_ok = tk.Button(bar, text="입력한 값 적용", width=14)
    btn_ok.pack(side='left', padx=2)
    btn_clear = tk.Button(bar, text=_CLEAR_ALL_TEXT, width=16)             # 조회한 모든 구간의 '고정할 값'을 한 번에 지움
    btn_clear.pack(side='left', padx=(10, 2))
    tk.Button(bar, text="취소", width=8, command=dlg.destroy).pack(side='right')
    dlg.columnconfigure(0, weight=1)
    dlg.rowconfigure(5, weight=1)

    def entered(rec):
        return {d: v.get().strip() for d, v in rec['vars'].items() if v.get().strip()}

    def parse_km(text):
        try:
            f = float(text)
            v = int(f)
            if v < 0 or f != v:
                raise ValueError
            return v
        except ValueError:
            return None

    def refresh_summary(*_a):
        keys = state['keys']
        if not keys:
            sum_var.set('')
            return
        total_n = total_s = used = 0
        for key in keys:
            rec = periods[key]
            vals = {d: parse_km(t) for d, t in entered(rec).items()}
            bad = [d for d, v in vals.items() if v is None]
            if bad:
                sum_var.set(f"※ {key[0]} 0 이상의 정수가 아닌 값이 있습니다: {', '.join(bad)}")
                return
            r = check_pins(rec['dist'], list(rec['days']), vals)
            if r['errors']:
                sum_var.set(f"※ {key[0]} {key[1]} ~ {key[2]}: {r['errors'][0]}")
                return
            total_n += len(vals)
            total_s += r['sum']
            used += 1 if vals else 0
        if len(keys) == 1:
            rec = periods[keys[0]]
            r = check_pins(rec['dist'], list(rec['days']), {d: parse_km(t) for d, t in entered(rec).items()})
            if not total_n:
                sum_var.set(f"고정할 날이 없습니다. (구간 총거리 {rec['dist']}km)")
            else:
                tail = f", 나머지 {r['free']}일이 {r['remain']}km 를 나눠 가짐" if r['free'] else ""
                sum_var.set(f"고정 {total_n}일 합계 {total_s}km / 구간 총거리 {rec['dist']}km{tail}")
        elif not total_n:
            sum_var.set(f"고정할 날이 없습니다. (구간 {len(keys)}개)")
        else:
            sum_var.set(f"고정 {total_n}일 합계 {total_s}km (구간 {len(keys)}개 중 {used}개 구간에 입력)")

    def period_label(key):
        return f"{key[0]}  {key[1]} ~ {key[2]}"

    def gap(row, height):
        tk.Frame(inner, height=height).grid(row=row, column=0, columnspan=_NCOLS, sticky='ew')

    def show(keys, info=None, label=None):
        """keys 의 구간들을 차량 -> 시작일 순으로 한 표에 그린다. 차량이 바뀌면 '차량 ○○○○' 띠와 넓은 빈 줄,
        같은 차량 안에서 구간이 바뀌면 좁은 빈 줄을 넣고, 구간마다 '구간 시작 ~ 끝' 줄을 둔다. 연번은 구간마다 1부터 다시 센다.
        차량이 바뀔 때마다 차량 띠와 차량번호 칸의 색을 두 가지로 번갈아 칠한다. 현재 운행거리 칸은 값에 따라 단계별 색으로 칠한다.
        표를 그리면 창이 늘어날 수 있으므로 그리기 전·후 크기를 비교해 정중앙을 유지한다."""
        _keep_centered(dlg, parent, track)                      # 그리기 전 크기·위치 기록 (처음이면 기준만 기록)
        keys = sorted(set(keys))
        for w in inner.winfo_children():
            w.destroy()
        fit_w['dest'].clear()
        for cells in col_cells:
            cells.clear()
        state['keys'], state['info'], state['label'] = keys, info, label
        stl = _pin_styles()
        cb_period.set(label or (period_label(keys[0]) if len(keys) == 1 else _LAST_LABEL))
        n_days = sum(len(periods[k]['days']) for k in keys)
        n_dest = sum(len(periods[k]['dests'][d]) for k in keys for d in periods[k]['days'])
        n_cars = len({k[0] for k in keys})
        if info:
            info_var.set(f"{info}\n차량 {n_cars}대 / 구간 {len(keys)}개 / 일지 {n_days}일 / 목적지 합계 {n_dest}개")
        elif len(keys) == 1:
            car, s, e = keys[0]
            info_var.set(f"{car}   구간 {s} ~ {e} (다음 주유일 {e} 은 제외)\n"
                         f"구간 총거리 {periods[keys[0]]['dist']}km / 일지 {n_days}일 / 목적지 합계 {n_dest}개")
        else:
            info_var.set(f"차량 {n_cars}대 / 구간 {len(keys)}개 / 일지 {n_days}일 / 목적지 합계 {n_dest}개")
        row, prev_car, car_idx = 0, None, -1
        for key in keys:
            car, s, e = key
            rec = periods[key]
            if car != prev_car:
                if prev_car is not None:
                    gap(row, _GAP_CAR)                                   # 차량과 차량 사이: 넓은 빈 줄
                    row += 1
                car_idx += 1
                band_bg, band_fg, carno_bg = _car_colors(car_idx)        # 차량마다 색이 번갈아 바뀜 (차량번호 구분 색상)
                band_style = dict(stl['head'], bg=band_bg, fg=band_fg)
                tk.Label(inner, text=f"차량 {car}", anchor='w', **band_style).grid(row=row, column=0, columnspan=_NCOLS, sticky='ew')
                row += 1
                prev_car = car
            else:
                gap(row, _GAP_PERIOD)                                    # 같은 차량의 구간과 구간 사이: 좁은 빈 줄
                row += 1
            n_d = sum(len(rec['dests'][d]) for d in rec['days'])
            tk.Label(inner, anchor='w', text=f"구간 {s} ~ {e}     (총거리 {rec['dist']}km · 일지 {len(rec['days'])}일 · 목적지 {n_d}개)", **stl['period']
                     ).grid(row=row, column=0, columnspan=_NCOLS, sticky='ew')
            row += 1
            no = 0                                                       # 연번은 구간마다 1부터 다시 시작 (마지막 연번 = 그 구간의 일지 개수)
            for d in rec['days']:
                no += 1
                dests = rec['dests'][d]
                cur = rec['cur'].get(d)
                cells = [tk.Label(inner, text=str(no), **stl['cell']),
                         tk.Label(inner, text=car, **dict(stl['cell'], bg=carno_bg)),                 # 차량번호 칸: 차량 띠와 같은 계열의 색
                         tk.Label(inner, text=(f"{d} ({rec['pages'][d]}장)" if rec.get('pages', {}).get(d, 1) > 1 else d), **stl['cell']),     # 같은 날짜 일지가 여러 장이면 장 수 표시
                         tk.Label(inner, text='-' if cur is None else str(cur), **dict(stl['ro'], **_km_style(cur))),   # 현재 운행거리: 기준값 이상이면 단계별 색
                         tk.Entry(inner, width=14, justify='center', textvariable=rec['vars'][d]),
                         tk.Label(inner, text=str(len(dests)), **stl['ro'])]
                for c, w in enumerate(cells):
                    if c == _ENTRY_COL:
                        w.grid(row=row, column=c, padx=4, pady=1, sticky='ew')
                    else:
                        w.grid(row=row, column=c, sticky='nsew')
                    col_cells[c].append(w)
                dl = tk.Label(inner, text=' / '.join(dests) if dests else '-', justify='left', anchor='w', **stl['ro'])
                dl.grid(row=row, column=_DEST_COL, sticky='nsew')
                fit_w['dest'].append(dl)
                row += 1
        align_columns()                                         # 머리글 줄과 열 폭을 맞춤
        fit_dest(state['width'])                                # 지금 창 폭에 맞춰 목적지 줄바꿈 폭 지정
        _sync_scrollregion(canvas)
        canvas.yview_moveto(0)
        refresh_summary()
        _keep_centered(dlg, parent, track)                      # 그린 뒤 창이 늘어났으면 정중앙으로

    def apply_size():
        """화면 설정의 창 크기(PIN_WINDOW_WIDTH/HEIGHT, 0=자동)를 적용한다. 둘 다 0 이면 원래의 자동 크기로 되돌린다.
        창 크기를 실제로 바꿨으면 True (그때는 정중앙에 다시 맞춘다)"""
        try:
            w, h = int(_pin_cfg('PIN_WINDOW_WIDTH')), int(_pin_cfg('PIN_WINDOW_HEIGHT'))
        except (TypeError, ValueError):
            return False
        if w > 0 or h > 0:
            dlg.update_idletasks()
            try:
                w = w if w > 0 else int(dlg.winfo_reqwidth())
                h = h if h > 0 else int(dlg.winfo_reqheight())
            except (TypeError, ValueError):
                return False
            dlg.geometry(f"{w}x{h}")
            state['sized'] = True
            return True
        if state['sized']:
            dlg.geometry('')
            state['sized'] = False
            return True
        return False

    def apply_look():
        """화면 설정·운행거리 색 설정에서 바꾼 색·크기를 이 창에 바로 반영한다 (컬럼명 줄 색, 창 크기, 표 다시 그리기). 입력해 둔 값은 그대로 유지된다."""
        head = _pin_styles()['head']
        for hl in fit_w['heads']:
            hl.config(bg=head['bg'], fg=head['fg'])
        if apply_size():
            _recenter(dlg, parent)
            track['size'] = None                                 # 기준을 새 크기로 다시 잡는다
            _keep_centered(dlg, parent, track)
        if state['keys']:
            show(state['keys'], info=state['info'], label=state['label'])

    def on_screen():
        """[설정]: 화면 설정 창을 모든 메뉴와 함께 열고(처음엔 '구간 조회 화면'), [확인]/[저장]하면 이 창에 바로 적용한다."""
        if _open_screen_settings(dlg):
            apply_look()

    def on_km_colors():
        """[운행거리 색 설정]: 현재 운행거리 색의 기준값·색(6단계)을 고치는 창을 열고, 확인하면 표에 바로 적용한다."""
        if _ask_km_colors(tk, ttk, messagebox, dlg):
            apply_look()

    def on_help():
        """[사용 설명]: 이 창의 사용 방법 설명 창을 연다."""
        _show_help(tk, dlg)

    def on_clear():
        """[입력값 전체 지우기]: 지금까지 조회한 모든 구간(화면에 안 보이는 구간 포함)의 '고정할 값'을 한 번에 지운다.
        이 창을 열 때 미리 채워져 있던 값(existing)도 비워서, 이후 새로 조회하는 구간에 다시 채워지지 않게 한다. 지우기 전에 한 번 확인한다."""
        n = sum(len(entered(rec)) for rec in periods.values())
        if n == 0 and not existing:
            messagebox.showinfo("안내", "지울 '고정할 값'이 없습니다.", parent=dlg)
            return
        if not messagebox.askyesno(_CLEAR_ALL_TEXT, f"조회한 모든 구간의 '고정할 값' {n}건을 모두 지울까요?\n\n※ 지운 값은 되돌릴 수 없습니다. (조회 이력에는 영향이 없습니다)", parent=dlg):
            return
        for rec in periods.values():
            for v in rec['vars'].values():
                v.set('')
        existing.clear()
        refresh_summary()
        print(f"[안내] 구간 조회 창의 고정할 값 {n}건을 모두 지웠습니다.")

    def lookup(car, dt, remember=True):
        """조회를 실행하고 (구간 키, 오류 문구) 를 돌려준다. 성공하면 오류 문구는 ''. 같은 구간은 다시 읽지 않는다.
        remember=False 이면 조회 이력에는 남기지 않는다([마지막 처리 조회]·[기간 조회]용)."""
        if car not in mileage:
            return None, f"차량번호 '{car}' 가 운행거리 파일에 없습니다."
        d = parse_pin_date(dt, year_of.get(car, str(datetime.now().year)))
        if not d:
            return None, f"날짜 '{dt}' 형식 오류입니다. (예: 2026-10-14 / 10-14)"
        found = find_period(mileage[car]['records'], d)
        if found is None:
            return None, (f"{car} 의 {d} 은(는) 어느 주유 구간에도 속하지 않습니다.\n"
                          "(마지막 주유일 이후, 첫 기록 이전이거나, 주유일 당일이면 다음 구간에 속합니다)")
        prev, curr = found
        key = (car, prev['date'], curr['date'])
        if key not in periods:
            try:
                paths = period_log_dates(car, prev['date'], curr['date'])
            except LookupError as ex:
                return None, str(ex)
            if not paths:
                return None, f"{car} {prev['date']} ~ {curr['date']} 구간에 일지 파일이 없습니다."
            cur, dests, vars_, pages_n = {}, {}, {}, {}
            pages = _day_pages(car, prev['date'], curr['date'])         # 같은 날짜 일지가 여러 장이면 모든 장의 목적지를 읽는다
            for dd, pp in paths.items():
                files = pages.get(dd) or [pp]
                cur[dd], dests[dd] = read_day_info(files[0])            # 첫 장: 현재 운행거리와 목적지
                for extra in files[1:]:                                 # 둘째 장부터: 목적지를 이어 붙인다 (현재 운행거리가 첫 장에 없으면 이 장의 값)
                    try:
                        c2, d2 = read_day_info(extra)
                    except Exception as ex:
                        print(f"[경고] {car} {dd} 추가 장을 읽지 못해 건너뜁니다: {os.path.basename(extra)} ({ex})")
                        continue
                    dests[dd] = list(dests[dd]) + list(d2)
                    if cur[dd] is None:
                        cur[dd] = c2
                pages_n[dd] = len(files)
                vars_[dd] = tk.StringVar(value=existing.get((car, dd), ''))
                vars_[dd].trace_add('write', lambda *a, k=key: k in state['keys'] and refresh_summary())
            periods[key] = {'dist': period_distance(prev, curr), 'days': list(paths), 'cur': cur, 'dests': dests, 'vars': vars_, 'pages': pages_n}
        if period_label(key) not in labels:
            labels[period_label(key)] = [key]
            cb_period.config(values=list(labels))
        if remember:
            try:
                remember_period_query(car, d, prev['date'], curr['date'])       # 조회 이력에 남김
            except OSError as ex:
                print(f"[경고] 구간 조회 이력을 저장하지 못했습니다: {ex}")
        return key, ''

    def show_many(keys, label, info):
        """여러 구간을 한 번에 보는 항목([마지막 처리 조회]·[기간 조회])을 '조회한 구간' 목록에 등록하고 표시한다."""
        keys = sorted(set(keys))
        labels[label] = keys
        multi[label] = info
        cb_period.config(values=list(labels))
        show(keys, info=info, label=label)

    def on_query(_ev=None):
        key, err = lookup(cb_car.get().strip(), e_date.get().strip())
        if key is None:
            messagebox.showwarning("안내", err, parent=dlg)
            return
        show([key])

    def on_range(_ev=None):
        """위에서 고른 차량의 시작 날짜 ~ 마지막 날짜와 겹치는 모든 구간(구간 전체)을 차량 -> 날짜순으로 한꺼번에 보여 준다.
        성공하면 (차량, 기간)을 '기간 조회 이력'에 남긴다."""
        car = cb_car.get().strip()
        if car not in mileage:
            messagebox.showwarning("안내", "위에서 차량번호를 먼저 고르세요." if not car else f"차량번호 '{car}' 가 운행거리 파일에 없습니다.", parent=dlg)
            return
        ys = year_of.get(car, str(datetime.now().year))
        s, e = parse_pin_date(e_from.get().strip(), ys), parse_pin_date(e_to.get().strip(), ys)
        if not s or not e:
            messagebox.showwarning("안내", "시작 날짜와 마지막 날짜를 모두 올바르게 입력하세요. (예: 2026-10-01 / 10-01)", parent=dlg)
            return
        if s > e:
            messagebox.showwarning("안내", f"시작 날짜({s})가 마지막 날짜({e})보다 늦습니다.", parent=dlg)
            return
        recs_ = mileage[car]['records']
        cand = [(recs_[j - 1], recs_[j]) for j in range(1, len(recs_)) if recs_[j - 1]['date'] <= e and recs_[j]['date'] > s]   # 기간과 겹치는 구간
        if not cand:
            rng = f" (기록 범위 {recs_[0]['date']} ~ {recs_[-1]['date']})" if recs_ else ''
            messagebox.showwarning("안내", f"{car} 의 {s} ~ {e} 기간에 해당하는 구간이 없습니다.{rng}", parent=dlg)
            return
        new_n = sum(1 for p_, c_ in cand if (car, p_['date'], c_['date']) not in periods)
        if new_n > _RANGE_CONFIRM_OVER and not messagebox.askyesno(
                "기간 조회", f"{car} {s} ~ {e} 기간에는 구간이 {len(cand)}개 있습니다.\n일지를 많이 읽어야 해서 시간이 걸릴 수 있습니다. 계속할까요?", parent=dlg):
            return
        keys, errors = [], []
        for p_, c_ in cand:
            key, err = lookup(car, p_['date'], remember=False)
            if key is None:
                errors.append(f"{p_['date']} ~ {c_['date']}: {err.splitlines()[0]}")
            else:
                keys.append(key)
        if not keys:
            messagebox.showwarning("안내", "기간에 해당하는 구간을 불러오지 못했습니다.\n\n" + "\n".join(errors), parent=dlg)
            return
        try:
            remember_range_query(car, s, e)                                     # 기간 조회 이력에 남김 (구간 조회 이력과는 별개)
        except OSError as ex:
            print(f"[경고] 기간 조회 이력을 저장하지 못했습니다: {ex}")
        show_many(keys, f"기간 {car}  {s} ~ {e}", f"조회 기간 {car} {s} ~ {e} (기간과 겹치는 구간 전체를 표시)")
        if errors:
            messagebox.showwarning("안내", "불러오지 못한 구간이 있습니다.\n\n" + "\n".join(errors), parent=dlg)

    def on_range_history():
        """[기간 조회 이력 관리]: 이력에서 고른 (차량, 기간)을 위 입력칸에 채우고 바로 다시 기간 조회한다.
        (차량번호는 콤보 상자라 set(), 날짜 칸은 tk.Entry 라 put_text() 로 넣는다 - Entry 에는 set() 이 없다)"""
        sel = _manage_range_history(tk, ttk, messagebox, dlg)
        if not sel:
            return
        car, s, e = sel[0]
        cb_car.set(car)
        put_text(e_from, s)
        put_text(e_to, e)
        on_range()

    def on_last():
        """마지막 실행에서 처리한 모든 구간을 차량별 -> 날짜별로 정렬해 한꺼번에 보여 준다."""
        last = load_last_run()
        if last is not None:
            items, head = last['items'], f"마지막 처리 {last['when']}"
        else:                                                   # 아직 기록이 없으면 처리 로그에서 차량별 마지막 구간으로 대신한다
            items, head = last_periods_from_log(settings.FILES['log_file']), "마지막 처리 기록이 아직 없어 처리 로그의 차량별 마지막 구간으로 표시"
        if not items:
            messagebox.showwarning("안내", "마지막으로 처리한 구간 기록이 없습니다. (처리 로그도 비어 있습니다)", parent=dlg)
            return
        keys, errors = [], []
        for car, s, e in sorted(items):
            key, err = lookup(car, s, remember=False)
            if key is None:
                errors.append(f"{car} {s} ~ {e}: {err.splitlines()[0]}")
            else:
                keys.append(key)
        if not keys:
            messagebox.showwarning("안내", "마지막 처리 구간을 불러오지 못했습니다.\n\n" + "\n".join(errors), parent=dlg)
            return
        applied_now = (last or {}).get('pins') or {}            # 마지막 실행에서 적용한 고정값만 '고정할 값' 칸에 채운다 (예전 실행의 값·고정값 내역은 쓰지 않는다)
        filled = 0
        for key in keys:
            applied = applied_now.get(key[0]) or {}
            for dd, var in periods[key]['vars'].items():
                if dd in applied and not var.get().strip():
                    var.set(str(applied[dd]))
                    filled += 1
        if filled:
            head = f"{head}  /  마지막 실행에서 적용한 고정값 {filled}건을 '고정할 값'에 채워 두었습니다"
        show_many(keys, _LAST_LABEL, head)
        if errors:
            messagebox.showwarning("안내", "불러오지 못한 구간이 있습니다.\n\n" + "\n".join(errors), parent=dlg)

    def on_history():
        sel = _manage_query_history(tk, ttk, messagebox, dlg)
        if not sel:
            return
        car, d = sel[0]
        key, err = lookup(car, d)
        if key is None:
            messagebox.showwarning("안내", f"다시 조회하지 못했습니다.\n\n{car} {d}: {err.splitlines()[0]}", parent=dlg)
            return
        show([key])

    def on_pick_period(_ev=None):
        lab = cb_period.get()
        keys = labels.get(lab)
        if keys:
            show(keys, info=multi.get(lab), label=lab if lab in multi else None)

    def on_ok():
        picks = []
        for (car, s, e), rec in periods.items():
            txt = entered(rec)
            if not txt:
                continue
            vals = {}
            for d, t in txt.items():
                v = parse_km(t)
                if v is None:
                    messagebox.showwarning("안내", f"{car} {d}: '{t}' 는 0 이상의 정수여야 합니다.", parent=dlg)
                    return
                vals[d] = v
            r = check_pins(rec['dist'], rec['days'], vals)
            if r['errors']:
                messagebox.showwarning("안내", f"{car} {s} ~ {e}\n" + "\n".join(r['errors']), parent=dlg)
                return
            picks += [(car, d, v) for d, v in sorted(vals.items())]
        if not picks:
            messagebox.showwarning("안내", "'고정할 값' 칸에 값을 적은 날이 없습니다.", parent=dlg)
            return
        result['sel'] = picks
        dlg.destroy()

    btn_query.config(command=on_query)
    btn_range.config(command=on_range)
    btn_range_hist.config(command=on_range_history)
    btn_last.config(command=on_last)
    btn_hist.config(command=on_history)
    btn_screen.config(command=on_screen)
    btn_km.config(command=on_km_colors)
    btn_help.config(command=on_help)
    btn_clear.config(command=on_clear)
    btn_ok.config(command=on_ok)
    cb_period.bind('<<ComboboxSelected>>', on_pick_period)
    e_date.bind('<Return>', on_query)
    e_to.bind('<Return>', on_range)
    e_from.bind('<Return>', on_range)
    apply_size()                                                 # 저장된 창 크기가 있으면 처음부터 적용
    _color_pin_buttons_in(dlg, 'PERIOD_BUTTON_COLORS')   # 화면 설정 > 단추 색상 > 구간 조회로 입력 에서 정한 색을 이 창의 모든 단추에 입힌다
    _center_on_parent(dlg, parent)
    _schedule_fade_in(dlg)                                       # 정중앙에 놓은 뒤 서서히 보이게
    parent.wait_window(dlg)
    _PIN_AUTO['next'] = bool(result['sel'])                 # [입력한 값 적용]으로 값을 받았으면 고정값 입력 창의 [실행] 단계를 바로 진행하게 표시한다 (취소·값 없음이면 끈다)
    return result['sel']


def ask_pinned_values(mileage, ask_first=True, parent=None):
    """y/n 질문 -> y 이면 입력 창. 반환: {차량: {날짜: km}} (n/종료/오류면 {})."""
    auto_run = bool(_PIN_AUTO['next']) and bool(_PIN_DRAFT)       # 구간 조회 창에서 값을 받아 곧바로 온 경우: [실행] 단계(최종 확인)를 바로 진행한다
    _PIN_AUTO['next'] = False
    cars = sorted(mileage.keys())
    year_of = {c: (mileage[c]['records'][-1]['date'][:4] if mileage[c]['records']
                   else str(datetime.now().year)) for c in cars}
    try:
        import tkinter as tk
        from tkinter import ttk, messagebox
    except ImportError:
        return _ask_pinned_console(cars, year_of)

    root = None if parent is not None else _make_anchor_root(tk)   # parent(설정 창)가 있으면 그 위에 겹쳐 띄움
    use = (not ask_first) or messagebox.askyesno("운행거리 고정",
                              "특정 일지의 운행거리(금일누계)를 직접 지정하시겠습니까?\n\n"
                              "예(y): 차량번호/날짜/km 입력 창 열기\n아니오(n): 기존 방식으로 처리", parent=root)
    if not use:
        root.destroy()
        return {}

    if auto_run and parent is not None:
        # 메인 화면의 [구간 조회로 입력] 에서 [입력한 값 적용]으로 온 경우: 고정값 입력 창을 만들지 않고(보이지 않게) [실행]과 같은 입력 점검·최종 확인만 한다.
        # 입력 오류 확인이나 최종 확인에서 [아니오]/[취소]이면 아래에서 고정값 입력 창을 열어 그대로 고칠 수 있게 한다. (입력 줄은 _PIN_DRAFT 에 그대로 남아 있다)
        data_, errors_ = {}, []
        for idx_, (c_, dt_, km_) in enumerate(_PIN_DRAFT, 1):
            c_, dt_, km_ = str(c_).strip(), str(dt_).strip(), str(km_).strip()
            if not (c_ or dt_ or km_):
                continue
            if c_ not in mileage:
                errors_.append(f"{idx_}번째 줄: 차량번호 '{c_}' 가 운행거리 파일에 없습니다.")
                continue
            d_ = parse_pin_date(dt_, year_of[c_])
            if not d_:
                errors_.append(f"{idx_}번째 줄: 날짜 '{dt_}' 형식 오류")
                continue
            try:
                v_ = int(float(km_))
                if v_ < 0 or float(km_) != v_:
                    raise ValueError
            except ValueError:
                errors_.append(f"{idx_}번째 줄: km '{km_}' 는 0 이상의 정수여야 합니다.")
                continue
            if d_ in data_.get(c_, {}):
                errors_.append(f"{idx_}번째 줄: {c_} {d_} 가 중복입니다(마지막 값 사용).")
            data_.setdefault(c_, {})[d_] = v_
        go_ = True
        if errors_ and not messagebox.askyesno("입력 확인", "\n".join(errors_) + "\n\n문제 없는 줄만으로 계속할까요?", parent=parent):
            go_ = False
        elif not data_:
            messagebox.showwarning("안내", "유효한 입력이 없습니다.", parent=parent)
            go_ = False
        if go_:
            summary_ = "\n".join(f"{c}  {d}  {v}km" for c, dd in sorted(data_.items()) for d, v in sorted(dd.items()))
            if messagebox.askyesno("최종 확인", f"아래 값으로 고정합니다.\n\n{summary_}\n\n진행할까요?", parent=parent):
                _PIN_DRAFT.clear()
                return data_

    result = {'data': None, 'ret': PIN_CANCEL}
    win = tk.Toplevel(parent if parent is not None else root)
    win.title("운행거리 고정값 입력")
    win.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    win.grab_set()
    tk.Label(win, justify='left', text=(
        "고정할 일지의 '그날 운행거리(km)'를 입력하세요. (정수)\n"
        "날짜: 2026-10-14 / 10-14 / 10월 14일 형식 가능.  주유일 당일은 '다음 구간'에 속합니다.\n"
        "[구간 조회로 입력]: 차량·날짜를 조회하면 그 구간의 날짜·목적지가 모두 뜨고, 값을 적은 날만 여러 개 한꺼번에 고정됩니다.")
    ).grid(row=0, column=0, padx=8, pady=6, sticky='w')

    # 입력 줄이 많아도 맨 아래 버튼이 잘리지 않게: 머리글은 위에 고정, 입력 줄 목록은 스크롤되는 영역에 넣고 그 높이를 화면에 맞춘다.
    win.columnconfigure(0, weight=1)
    win.rowconfigure(2, weight=1)                       # 창 높이가 모자라면 입력 줄 영역만 줄어들고(스크롤바), 버튼 줄은 항상 보인다
    head_frame = tk.Frame(win)                          # 머리글 (스크롤해도 그 자리에 보임)
    head_frame.grid(row=1, column=0, padx=(8, 0), sticky='ew')
    for c in range(3):
        head_frame.columnconfigure(c, weight=1, uniform='col')
    for c, h in enumerate(("차량번호", "날짜", "운행거리(km)", "삭제")):
        tk.Label(head_frame, text=h, font=('', 9, 'bold')).grid(row=0, column=c, padx=3, pady=(0, 3), sticky='ew')
    canvas = tk.Canvas(win, highlightthickness=0, height=60)
    sb = tk.Scrollbar(win, orient='vertical', command=canvas.yview)
    canvas.configure(yscrollcommand=sb.set)
    canvas.grid(row=2, column=0, padx=(8, 0), sticky='nsew')
    sb.grid(row=2, column=1, padx=(0, 8), sticky='ns')
    body = tk.Frame(canvas)                             # 입력 줄들이 들어가는 틀 (canvas 안에서 스크롤)
    body_id = canvas.create_window((0, 0), window=body, anchor='nw')
    for c in range(3):
        body.columnconfigure(c, weight=1, uniform='col')
    on_wheel = _wheel_scroller(canvas)
    win.bind('<MouseWheel>', on_wheel)                  # 이 창이 선택돼 있으면 포인터가 어디에 있든 목록 스크롤 (맨 위/아래에서는 더 움직이지 않음)

    def sync_head():
        """머리글의 '삭제' 열 폭을 아래 줄들과 같게 맞춘다 (나머지 세 열은 같은 비율로 늘어나 자동으로 맞는다)."""
        try:
            head_frame.columnconfigure(3, minsize=int(body.grid_bbox(3, 0)[2]))
        except (tk.TclError, TypeError, ValueError, IndexError):
            pass

    def keep_on_screen():
        """창이 화면(작업 표시줄 위쪽) 밖으로 나가지 않도록 위로 올린다. 줄이 늘어나 창이 커졌을 때를 위한 것."""
        try:
            win.update_idletasks()
            x, y, w, h = _outer_box(win)
            area = _monitor_work_area(x + w // 2, y + h // 2)
            if not area:
                return
            nx, ny = max(area[0], min(x, area[2] - w)), max(area[1], min(y, area[3] - h))
            if (nx, ny) != (x, y):
                win.geometry(f"+{nx}+{ny}")
        except Exception:
            pass

    def fit(_ev=None):
        """입력 줄 영역의 높이를 정한다. 줄이 적으면 줄 수만큼, 많으면 화면에 들어가는 만큼만 보이고 나머지는 스크롤한다."""
        try:
            win.update_idletasks()
            need = int(body.winfo_reqheight())
            others = int(win.winfo_reqheight()) - int(canvas.winfo_reqheight())       # 입력 줄 영역을 뺀 나머지(설명·머리글·버튼 줄)
            try:
                _x, _y, _w, _h = _outer_box(win)
                area = _monitor_work_area(_x + _w // 2, _y + _h // 2)
                total = (area[3] - area[1]) if area else int(win.winfo_screenheight()) - 60
                chrome = max(0, _h - int(win.winfo_height())) if win.winfo_ismapped() else 40    # 제목줄·테두리
            except Exception:
                total, chrome = int(win.winfo_screenheight()) - 60, 40
            want = max(60, min(need, total - chrome - others - 16))
            changed = int(canvas.cget('height')) != want or int(canvas.cget('width')) != int(body.winfo_reqwidth())
            if changed:
                canvas.configure(height=want, width=int(body.winfo_reqwidth()))
            _sync_scrollregion(canvas)
            sync_head()
            if changed and win.winfo_ismapped():
                win.after_idle(keep_on_screen)
        except (tk.TclError, TypeError, ValueError):
            pass

    def on_canvas_resize(ev):
        """목록 폭을 창 폭에 맞추고, 내용이 보이는 높이보다 길 때만 스크롤바를 보인다."""
        try:
            canvas.itemconfigure(body_id, width=ev.width)
            _sync_scrollregion(canvas)
            if int(body.winfo_reqheight()) > int(ev.height) + 1:
                sb.grid()
            else:
                sb.grid_remove()
                canvas.yview_moveto(0)
            sync_head()
        except (tk.TclError, TypeError, ValueError):
            pass

    body.bind('<Configure>', fit)                       # 줄을 더하거나 지울 때마다 높이를 다시 맞춘다
    canvas.bind('<Configure>', on_canvas_resize)

    rows = []

    def regrid():
        for r, (cb, e_d, e_k, btn) in enumerate(rows, start=0):
            cb.grid(row=r, column=0, padx=3, pady=2, sticky='ew')
            e_d.grid(row=r, column=1, padx=3, pady=2, sticky='ew')
            e_k.grid(row=r, column=2, padx=3, pady=2, sticky='ew')
            btn.grid(row=r, column=3, padx=3, pady=2)

    def del_row(item):
        if item not in rows:
            return
        for w in item:
            w.destroy()
        rows.remove(item)
        regrid()

    def add_row(car="", date="", km=""):
        cb = ttk.Combobox(body, values=cars, width=12, justify='center')
        cb.bind('<MouseWheel>', on_wheel)               # 콤보 상자는 휠로 값이 바뀌므로 따로 막고 목록만 스크롤한다
        cb.set(car)
        e_d = tk.Entry(body, width=16, justify='center')
        e_k = tk.Entry(body, width=12, justify='center')
        e_d.insert(0, date)
        e_k.insert(0, str(km))
        btn = tk.Button(body, text="삭제", width=5)
        _color_pin_button(btn)                           # 화면 설정 > 단추 색상 > 운행거리 고정 의 '삭제' 색
        item = (cb, e_d, e_k, btn)
        btn.config(command=lambda it=item: del_row(it))
        rows.append(item)
        regrid()

    def add_row_visible():
        """[행 추가]: 새 줄을 더하고 목록을 맨 아래로 내려 새 줄이 바로 보이게 한다."""
        add_row()
        win.update_idletasks()
        canvas.yview_moveto(1.0)
        try:
            rows[-1][0].focus_set()
        except (IndexError, tk.TclError):
            pass

    def load_prev():
        """이전 입력 중 원하는 것만 골라서 불러온다."""
        entries = _history_entries(load_pinned_history())
        if not entries:
            messagebox.showinfo("안내", "저장된 이전 입력이 없습니다.", parent=win)
            return
        picked = _pick_pinned_history(tk, ttk, messagebox, win, entries, "이전 입력 불러오기", "선택 값 불러오기",
                                      "불러올 항목을 체크하세요. (여러 개 선택 가능)")
        if not picked:
            return
        for item in [it for it in rows if not (it[0].get().strip() or it[1].get().strip() or it[2].get().strip())]:
            del_row(item)                                   # 비어 있는 줄은 지우고 불러온다
        added = updated = 0
        for car, d, v in picked:
            same = next((it for it in rows if it[0].get().strip() == car and it[1].get().strip() == d), None)
            if same is not None:                            # 같은 차량·날짜가 이미 있으면 값만 이전 값으로 바꾼다
                same[2].delete(0, 'end')
                same[2].insert(0, str(v))
                updated += 1
            else:
                add_row(car, d, v)
                added += 1
        if not rows:
            add_row()
        print(f"[안내] 이전 입력 {added}건을 불러왔습니다." + (f" (같은 차량·날짜 {updated}건은 값만 바꿈)" if updated else ""))

    def clear_hist():
        """이전 이력 중 원하는 것만 골라서 지운다. (고정값 내역 파일에서 삭제)"""
        entries = _history_entries(load_pinned_history())
        if not entries:
            messagebox.showinfo("안내", "지울 이전 이력이 없습니다.", parent=win)
            return
        picked = _pick_pinned_history(tk, ttk, messagebox, win, entries, "이전 이력 지우기", "선택한 값 지우기",
                                      "지울 이력을 체크하세요. (전체 선택으로 모두 지울 수도 있습니다)\n※ 지운 이력은 되돌릴 수 없습니다. 지금 입력 중인 줄에는 영향이 없습니다.")
        if not picked:
            return
        if not messagebox.askyesno("이전 이력 지우기", f"선택한 {len(picked)}건을 이전 이력에서 지울까요?\n\n"
                                   + "\n".join(f"{c}  {d}  {v}km" for c, d, v in picked[:15])
                                   + (f"\n... 외 {len(picked) - 15}건" if len(picked) > 15 else ""), parent=win):
            return
        try:
            n = _delete_history_entries(picked)
        except OSError as e:
            messagebox.showerror("이전 이력 지우기", f"지우지 못했습니다.\n{e}", parent=win)
            return
        print(f"[안내] 이전 이력 {n}건을 지웠습니다. (남은 이력 {len(_history_entries(load_pinned_history()))}건)")
        messagebox.showinfo("이전 이력 지우기", f"{n}건을 지웠습니다.", parent=win)

    def norm_key(item):
        """줄 하나의 (차량, 정규화한 날짜). 날짜 형식이 틀리면 None"""
        c, d = item[0].get().strip(), item[1].get().strip()
        dd = parse_pin_date(d, year_of[c]) if c in year_of and d else None
        return (c, dd) if dd else None

    def from_period():
        """구간 조회 창에서 여러 날짜의 고정값을 한꺼번에 받아 와 입력 줄에 넣는다."""
        existing = {}
        for it in rows:
            k = norm_key(it)
            if k and it[2].get().strip():
                existing[k] = it[2].get().strip()
        picked = _ask_period_pins(tk, ttk, messagebox, win, mileage, year_of, existing)
        if not picked:
            return
        for item in [it for it in rows if not (it[0].get().strip() or it[1].get().strip() or it[2].get().strip())]:
            del_row(item)                                   # 비어 있는 줄은 지우고 넣는다
        added = updated = 0
        for car, d, v in picked:
            same = next((it for it in rows if norm_key(it) == (car, d)), None)
            if same is not None:                            # 같은 차량·날짜 줄이 있으면 값만 바꾼다
                same[1].delete(0, 'end')
                same[1].insert(0, d)
                same[2].delete(0, 'end')
                same[2].insert(0, str(v))
                updated += 1
            else:
                add_row(car, d, v)
                added += 1
        if not rows:
            add_row()
        print(f"[안내] 구간 조회로 고정값 {added}건을 넣었습니다." + (f" (같은 차량·날짜 {updated}건은 값만 바꿈)" if updated else ""))
        _PIN_AUTO['next'] = False                           # 이 창 안에서 받은 값은 예전처럼 입력 줄에 넣고, [실행]을 눌러야 진행한다

    def clear_all():
        """[입력값 전체 지우기]: 입력해 둔 줄을 모두 지우고 빈 줄 하나만 남긴다. 뒤로가기로 남겨 둔 입력 초안(_PIN_DRAFT)도 함께 비운다.
        (이전 이력 파일은 건드리지 않는다 - 그것은 [이전 이력 지우기]) 지우기 전에 한 번 확인한다."""
        filled = [it for it in rows if it[0].get().strip() or it[1].get().strip() or it[2].get().strip()]
        if not filled and not _PIN_DRAFT:
            messagebox.showinfo("안내", "지울 입력값이 없습니다.", parent=win)
            return
        if not messagebox.askyesno(_CLEAR_ALL_TEXT, f"입력한 {len(filled)}줄을 모두 지울까요?\n\n※ 지운 값은 되돌릴 수 없습니다. (이전 이력에는 영향이 없습니다)", parent=win):
            return
        for item in list(rows):
            del_row(item)
        _PIN_DRAFT[:] = []
        add_row()
        print(f"[안내] 고정값 입력 {len(filled)}줄을 모두 지웠습니다.")

    def on_ok():
        data, errors = {}, []
        for idx, (cb, e_d, e_k, _btn) in enumerate(rows, 1):
            car, dt, km = cb.get().strip(), e_d.get().strip(), e_k.get().strip()
            if not (car or dt or km):
                continue
            if car not in mileage:
                errors.append(f"{idx}번째 줄: 차량번호 '{car}' 가 운행거리 파일에 없습니다.")
                continue
            d = parse_pin_date(dt, year_of[car])
            if not d:
                errors.append(f"{idx}번째 줄: 날짜 '{dt}' 형식 오류")
                continue
            try:
                v = int(float(km))
                if v < 0 or float(km) != v:
                    raise ValueError
            except ValueError:
                errors.append(f"{idx}번째 줄: km '{km}' 는 0 이상의 정수여야 합니다.")
                continue
            if d in data.get(car, {}):
                errors.append(f"{idx}번째 줄: {car} {d} 가 중복입니다(마지막 값 사용).")
            data.setdefault(car, {})[d] = v
        if errors and not messagebox.askyesno("입력 확인", "\n".join(errors) + "\n\n문제 없는 줄만으로 계속할까요?", parent=win):
            return
        if not data:
            messagebox.showwarning("안내", "유효한 입력이 없습니다.", parent=win)
            return
        summary = "\n".join(f"{c}  {d}  {v}km" for c, dd in sorted(data.items()) for d, v in sorted(dd.items()))
        if messagebox.askyesno("최종 확인", f"아래 값으로 고정합니다.\n\n{summary}\n\n진행할까요?", parent=win):
            result['data'] = data
            result['ret'] = data
            win.destroy()

    def on_back():
        _PIN_DRAFT.clear()                              # 창을 닫아 이전 화면으로 나가면 입력하던 값은 남기지 않는다 (다시 열면 빈 창)
        result['ret'] = PIN_BACK
        win.destroy()

    if _PIN_DRAFT:                                      # main.py 가 엑셀 경고 때문에 되돌려 보내며 보관해 둔 줄: 이번에 한 번만 복원한다
        for c_, d_, k_ in list(_PIN_DRAFT):
            add_row(c_, d_, k_)
        _PIN_DRAFT.clear()                              # 복원한 뒤에는 비운다 (다음에 열 때 실행했던 값이 남지 않게)
    else:
        add_row()
    bar = tk.Frame(win)
    bar.grid(row=3, column=0, columnspan=2, pady=8, padx=8, sticky='ew')
    tk.Button(bar, text="구간 조회로 입력", command=from_period).pack(side='left', padx=4)
    tk.Button(bar, text="행 추가", command=add_row_visible).pack(side='left', padx=4)
    tk.Button(bar, text=_CLEAR_ALL_TEXT, command=clear_all).pack(side='left', padx=4)             # 입력해 둔 줄을 한 번에 모두 지움
    tk.Button(bar, text="이전 입력 불러오기", command=load_prev).pack(side='left', padx=4)
    tk.Button(bar, text="이전 이력 지우기", command=clear_hist).pack(side='left', padx=4)
    tk.Button(bar, text="실행", width=8, command=on_ok).pack(side='right', padx=4)      # 오른쪽 끝: 실행 ([뒤로가기]·[프로그램 종료] 단추는 없앴다. 이전 화면으로 가려면 창 오른쪽 위 X)
    for _b in bar.winfo_children():                      # 화면 설정 > 단추 색상 > 운행거리 고정 에서 정한 색을 아래 단추들에 입힌다
        _color_pin_button(_b)
    win.protocol("WM_DELETE_WINDOW", on_back)            # 오른쪽 위 X = 이전 화면(설정 창)으로 돌아감 (프로그램은 종료되지 않음)
    fit()                                                # 줄이 많아도 창이 화면을 넘지 않게 높이를 정한 뒤에 위치를 잡는다
    if parent is not None:                              # 설정 창을 뒤에 둔 채 그 정중앙에 겹쳐서 표시
        _center_on_parent(win, parent)
        keep_on_screen()
        parent.wait_window(win)
    else:
        _place_on_primary(win)                          # 주 모니터에 배치 + 활성화
        keep_on_screen()
        root.wait_window(win)
        root.destroy()
    return result['ret']


def _ask_pinned_console(cars, year_of):
    """tkinter 가 없을 때의 대체 입력: 파이썬 딕셔너리 문자열을 그대로 입력."""
    import ast
    if input("특정 일지의 운행거리를 직접 지정할까요? (y/n): ").strip().lower() != 'y':
        return {}
    print("예) {'1799': {'2026-10-14': 30, '10-15': 28}, '4474': {'10-02': 15}}")
    try:
        raw = ast.literal_eval(input("입력: ").strip())
        out = {}
        for car, dd in raw.items():
            car = str(car)
            for dt, km in dd.items():
                d = parse_pin_date(dt, year_of.get(car, str(datetime.now().year)))
                if car in year_of and d and int(km) >= 0:
                    out.setdefault(car, {})[d] = int(km)
                else:
                    print(f"[경고] 무시: {car} {dt} {km}")
        return out
    except Exception as e:
        print(f"[오류] 입력 해석 실패({e}) -> 기존 방식으로 처리합니다.")
        return {}
