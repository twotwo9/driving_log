# -*- coding: utf-8 -*-
"""ui_fillup.py - [주유기록] 창: 차량번호·날짜(달력)·ODO 를 입력해 운행거리 엑셀에 기록

[역할] - ask_fillup  : 주유기록 창. 차량번호를 고르고, 날짜를 달력으로 정하고(직접 입력도 가능), ODO(km)를 적은 뒤 [저장]을 누르면
                       운행거리 엑셀의 알맞은 칸에 ODO 와 계산한 운행거리를 기록한다. (엑셀 쓰기는 fillup_io.py)
                       - ODO 를 입력하는 동안 "입력한 ODO / 이번 운행거리 / 최근 구간 평균 운행거리 / 최근 구간별 운행거리"를 보여 주고,
                         평균과 많이 다르면 ODO 오타 의심 경고(주황)를, 기록할 수 없는 값이면 오류(빨강)를 보여 준다.
                       - 기록 전에 "차량·날짜·ODO·운행거리·기록 위치·이전 기록"을 보여 주고 한 번 더 확인한다. (이 단계는 엑셀을 띄우지 않아 빠르다)
                       - 기록 직전 파일은 백업 폴더에 복사된다. 저장 후에는 저장된 파일을 다시 읽어 값이 들어갔는지 확인한다.
                       - 엑셀은 처음 기록할 때 한 번만 띄워(보이지 않게) 창이 열려 있는 동안 재사용하고, 창을 닫을 때 종료한다. (fillup_io.ExcelHolder)
                         오래 걸리는 단계(엑셀 확인·기록 중)에는 창 아래에 진행 문구가 보이고 단추가 잠깐 잠긴다.
                       - 창은 기록 뒤에도 열려 있어 다른 차량이나 날짜를 이어서 기록할 수 있다. [닫기]로 닫는다.
                       - [기록 삭제]: 고른 차량·날짜의 ODO 를 엑셀에서 지운다. (삭제 규칙·엑셀 쓰기는 fillup_delete.py) 지우기 전에 내용을 보여 주고 한 번 더 확인하며,
                         삭제 직전 파일은 백업 폴더에 복사된다. 이 프로그램이 쓴 운행거리 칸만 함께 비우고, 다음 기록의 운행거리도 이전 기록 기준으로 고친다.
       - pick_date   : 달력 창. 이전/다음 달(‹ ›), 이전/다음 해(« »), [오늘], 날짜 단추 한 번 클릭으로 선택. 토요일은 파랑, 일요일은 빨강.
       - month_matrix / shift_month / parse_odo / context_hint : 달력 칸 계산, 달 이동, ODO 글자 해석, 입력 중 보여 주는 참고 문구 (화면 없이 시험 가능)
[이 파일을 고치는 경우] 주유기록 창의 모양, 달력, 안내 문구를 바꿀 때. 엑셀에 쓰는 규칙은 fillup_io.py, 칸 위치·평균 기준은 settings.py(MILEAGE_*, FILLUP_*).
[불러다 쓰는 파일] ui_main.py ([주유기록] 단추)
[이 파일이 부르는 파일] fillup_io.py, fillup_delete.py, engine.py(parse_mileage_data: 차량 목록·최근 기록), excel_io.py(_prepare_excel), specs.py, settings.py, winutil.py
"""
import calendar
import os
import subprocess
import time
from datetime import date, datetime
import settings
import fillup_io
import fillup_delete
from engine import parse_mileage_data
from excel_io import _prepare_excel
from specs import parse_pin_date
from winutil import _center_on_parent, _hide_until_ready, _schedule_fade_in

_WEEKDAYS = ("일", "월", "화", "수", "목", "금", "토")        # 달력은 일요일부터 시작
_WEEKDAY_FG = {0: '#C62828', 6: '#1565C0'}                       # 일요일 빨강 / 토요일 파랑
_DELTA_FG = '#1450B4'                                                       # '이번 운행거리' 줄 색: 조금 진한 파랑 (상태와 상관없이 항상)
_OVER_PREFIXES = ("※ 이전 기록보다", "※ 이번 운행거리")                    # ODO 경고 줄('이전 기록보다 … 늘었습니다' / '이번 운행거리 … 평균 … 배입니다·많이 작습니다')의 시작 글자: 이 줄들은 같은 빨간 굵은 글씨로 보인다
_HINT_FG = {'info': '#1F2F5C', 'warn': '#B26A00', 'error': '#C00000'}     # 참고 문구 색: 보통 / 오타 의심(주황) / 기록 불가(빨강)


def month_matrix(year, month):
    """달력 칸: 주(週)마다 7칸(일~토), 그 달이 아닌 칸은 0."""
    return calendar.Calendar(firstweekday=6).monthdayscalendar(year, month)


def shift_month(year, month, delta):
    """(year, month) 에서 delta 개월 이동한 (year, month)"""
    n = year * 12 + (month - 1) + delta
    return n // 12, n % 12 + 1


def parse_odo(text):
    """ODO 입력 글자 -> 숫자(km). '123,456' / '123456.5' / '123456km' 가능. 0 이하이거나 숫자가 아니면 None"""
    t = str(text).strip().lower().replace(',', '').replace(' ', '')
    if t.endswith('km'):
        t = t[:-2]
    try:
        v = float(t)
    except ValueError:
        return None
    if v != v or v in (float('inf'), float('-inf')) or v <= 0:
        return None
    return int(v) if v == int(v) else v


def _fmt(v):
    return f"{int(v):,}" if float(v) == int(v) else f"{v:,.1f}"


def same_day_notice(records, d):
    """선택한 날짜에 이미 기록이 있으면 그 알림 문구, 없으면 ''. (창에서 빨간 굵은 글씨로 따로 눈에 띄게 보여 준다)"""
    if d is None:
        return ""
    ds = d.strftime('%Y-%m-%d')
    same = [r for r in records if r['date'] == ds]
    return f"같은 날짜에 이미 {_fmt(same[0]['odo'])} km 가 기록되어 있습니다." if same else ""


def context_hint(records, d, odo):
    """입력 중 보여 줄 참고 문구. records=[{'date':'YYYY-MM-DD','odo':숫자}, ...] 날짜 순 (운행거리 파일에서 읽은 값).
    반환 (문구, 등급). 등급: 'info' 보통 / 'warn' ODO 오타 의심(운행거리가 최근 평균과 많이 다름) / 'error' 기록할 수 없는 값(이전 이하·다음 이상)
    ODO 를 입력했으면 입력한 ODO, 이번 운행거리(= ODO - 이전 기록), 최근 구간 평균 운행거리와의 차이, 최근 구간별 운행거리를 보여 준다."""
    if d is None:
        return "", 'info'
    ds = d.strftime('%Y-%m-%d')
    prev = [r for r in records if r['date'] < ds]
    nxt = [r for r in records if r['date'] > ds]
    same = [r for r in records if r['date'] == ds]
    lines, level = [], 'info'
    if odo is not None:
        lines.append(f"입력한 ODO: {_fmt(odo)} km")
    if prev:
        p = prev[-1]
        lines.append(f"이전 기록: {p['date']}  {_fmt(p['odo'])} km")
    if nxt:
        n = nxt[0]
        lines.append(f"다음 기록: {n['date']}  {_fmt(n['odo'])} km")
    if odo is not None:
        if prev and odo <= prev[-1]['odo']:
            lines.append(f"※ ODO 는 이전 기록({_fmt(prev[-1]['odo'])})보다 커야 합니다.")
            level = 'error'
        elif nxt and odo >= nxt[0]['odo']:
            lines.append(f"※ ODO 는 다음 기록({_fmt(nxt[0]['odo'])})보다 작아야 합니다.")
            level = 'error'
        elif prev:
            delta = odo - prev[-1]['odo']
            points = [(date.fromisoformat(r['date']), float(r['odo'])) for r in records]
            avg, dists = fillup_io.recent_average(points, d)
            line = f"이번 운행거리: {_fmt(delta)} km"
            if avg:
                line += f"   |   최근 {len(dists)}구간 평균: {_fmt(round(avg))} km  ({(delta / avg - 1) * 100:+.0f}%)"
            lines.append(line)
            if dists:
                lines.append("최근 구간별 운행거리(최근 순): " + " · ".join(_fmt(round(x)) for x in reversed(dists)) + " km")
            if delta >= settings.FILLUP_MAX_DELTA_KM:                          # fillup_io.make_plan 과 같은 순서: 너무 크게 늘면 그 경고를, 아니면 평균 비교 경고를
                lines.append(f"※ 이전 기록보다 {_fmt(delta)}km 늘었습니다. (경고 기준 {settings.FILLUP_MAX_DELTA_KM}km) 입력이 맞는지 확인하세요.")
                level = 'warn'
            else:
                w = fillup_io.distance_warning(delta, avg, len(dists))
                if w:
                    lines.append("※ " + w)
                    level = 'warn'
    return "\n".join(lines), level


def _split_delta(text):
    """참고 문구를 (앞부분, '이번 운행거리: … | 최근 N구간 평균 …' 줄, 뒷부분)으로 나눈다. 그 줄이 없으면 (전체, '', '').
    그 줄만 더 진하고 크게 보여 주려고 따로 나눈다. '최근 구간별 운행거리(최근 순)' 줄이 있으면 그 바로 아래에 오고, 없으면 원래 자리에 둔다."""
    lines = text.split("\n") if text else []
    for i, ln in enumerate(lines):
        if ln.startswith("이번 운행거리:"):
            rest = lines[:i] + lines[i + 1:]
            cut = i
            for j, other in enumerate(rest):
                if other.startswith("최근 구간별 운행거리"):
                    cut = j + 1
                    break
            return "\n".join(rest[:cut]), ln, "\n".join(rest[cut:])
    return text, "", ""


def _split_over(text):
    """글에서 ODO 경고 줄('※ 이전 기록보다 … 늘었습니다.' / '※ 이번 운행거리 … 평균 … 의 N배…')만 따로 떼어 (나머지, 그 줄들)로 돌려준다. 없으면 (전체, '')."""
    lines = text.split("\n") if text else []
    over = [ln for ln in lines if ln.startswith(_OVER_PREFIXES)]
    rest = [ln for ln in lines if not ln.startswith(_OVER_PREFIXES)]
    return "\n".join(rest), "\n".join(over)


def format_odo_input(text, pos):
    """ODO 칸에 쓴 글자를 3자리마다 ',' 가 들어간 모양으로 고친다. 돌려주는 값: (새 글자, 새 커서 위치).
    숫자·쉼표·공백·소수점 한 개만 있는 글자만 고치고, 'km' 같은 다른 글자가 섞여 있으면 그대로 둔다. 커서는 앞에 있던 숫자 개수를 기준으로 제자리에 둔다."""
    import re
    if not re.fullmatch(r"[\d,\s]*(\.\d*)?", text):
        return text, pos
    pos = max(0, min(pos, len(text)))
    ip, dot, fp = text.partition('.')
    digits = re.sub(r'\D', '', ip)
    new = (f"{int(digits):,}" if digits else '') + dot + fp
    if new == text:
        return text, pos
    k = sum(1 for ch in text[:pos] if ch.isdigit())          # 커서 앞 숫자 개수 (소수점 앞뒤 모두)
    p = 0
    seen = 0
    while seen < k and p < len(new):
        if new[p].isdigit():
            seen += 1
        p += 1
    if '.' in text[:pos] and dot:
        p = max(p, new.index('.') + 1)
    return new, p


def pick_date(tk, parent, initial=None):
    """달력 창. 날짜 단추를 누르면 그 날짜(date)를 돌려주고, [닫기]/창 닫기는 None."""
    today = date.today()
    cur = initial or today
    state = {'y': cur.year, 'm': cur.month, 'res': None}
    dlg = tk.Toplevel(parent)
    dlg.title("날짜 선택")
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.resizable(False, False)
    dlg.grab_set()
    head = tk.Frame(dlg)
    head.grid(row=0, column=0, padx=8, pady=(8, 2), sticky='ew')
    title = tk.Label(head, text="", font=('', 11, 'bold'), width=12)
    body = tk.Frame(dlg)
    body.grid(row=1, column=0, padx=8, pady=2)

    def draw():
        for w in body.winfo_children():
            w.destroy()
        title.config(text=f"{state['y']}년 {state['m']}월")
        for c, name in enumerate(_WEEKDAYS):
            tk.Label(body, text=name, width=4, fg=_WEEKDAY_FG.get(c, '#333333'), font=('', 9, 'bold')).grid(row=0, column=c, pady=(0, 2))
        for r, week in enumerate(month_matrix(state['y'], state['m']), start=1):
            for c, day in enumerate(week):
                if not day:
                    continue
                dt = date(state['y'], state['m'], day)
                is_sel, is_today = dt == cur, dt == today
                tk.Button(body, text=str(day), width=3, relief='solid' if is_today else 'flat', bd=1 if is_today else 0,
                          bg='#1F6FEB' if is_sel else '#F4F4F4', fg='#FFFFFF' if is_sel else _WEEKDAY_FG.get(c, '#222222'),
                          font=('', 9, 'bold' if (is_sel or is_today) else 'normal'),
                          command=lambda d_=dt: choose(d_)).grid(row=r, column=c, padx=1, pady=1)

    def choose(d_):
        state['res'] = d_
        dlg.destroy()

    def move(delta):
        state['y'], state['m'] = shift_month(state['y'], state['m'], delta)
        draw()

    tk.Button(head, text="«", width=3, command=lambda: move(-12)).pack(side='left')
    tk.Button(head, text="‹", width=3, command=lambda: move(-1)).pack(side='left', padx=(2, 0))
    title.pack(side='left', expand=True)
    tk.Button(head, text="›", width=3, command=lambda: move(1)).pack(side='right')
    tk.Button(head, text="»", width=3, command=lambda: move(12)).pack(side='right', padx=(0, 2))
    foot = tk.Frame(dlg)
    foot.grid(row=2, column=0, padx=8, pady=(4, 8), sticky='ew')
    tk.Button(foot, text="오늘", width=8, command=lambda: choose(today)).pack(side='left')
    tk.Button(foot, text="닫기", width=8, command=dlg.destroy).pack(side='right')
    dlg.bind('<Escape>', lambda ev: dlg.destroy())
    draw()
    _center_on_parent(dlg, parent)
    parent.wait_window(dlg)
    return state['res']


def ask_fillup(parent=None):
    """주유기록 창을 연다. (모달) 기록할 때마다 엑셀에 쓰고, [닫기]로 닫는다. 반환값 없음."""
    import tkinter as tk
    from tkinter import ttk, messagebox
    path = settings.FILES['mileage_file']

    def load():
        try:
            return parse_mileage_data(path), None
        except Exception as e:
            return None, str(e)

    history, err = load()
    if err:
        messagebox.showerror("주유기록", f"운행거리 파일을 읽지 못했습니다.\n{err}\n\n[경로 입력]에서 경로를 확인하세요.", parent=parent)
        return
    if not history:
        messagebox.showerror("주유기록", "운행거리 파일에서 차량을 찾지 못했습니다.", parent=parent)
        return
    state = {'history': history}
    cars = sorted(history.keys())
    holder = fillup_io.ExcelHolder()                                       # 엑셀을 한 번만 띄워 재사용 (처음 기록할 때 띄우고, 창을 닫을 때 종료)

    dlg = tk.Toplevel(parent)
    dlg.title("주유 기록 - 운행거리(ODO) 입력")
    _hide_until_ready(dlg)
    dlg.attributes('-topmost', bool(getattr(settings, 'MAIN_ALWAYS_ON_TOP', True)))
    dlg.grab_set()
    tk.Label(dlg, justify='left', fg='#1F2F5C', font=('', 10, 'bold'),
             text="주유한 차량·날짜·ODO(km)를 입력하면 운행거리 엑셀 파일에 ODO 와 운행거리를 기록합니다."
             ).grid(row=0, column=0, columnspan=3, padx=14, pady=(12, 6), sticky='w')

    tk.Label(dlg, text="차량번호", anchor='w').grid(row=1, column=0, padx=(14, 6), pady=4, sticky='w')
    cb_car = ttk.Combobox(dlg, values=cars, width=14, state='readonly', justify='center')
    cb_car.grid(row=1, column=1, padx=4, pady=4, sticky='w')
    if len(cars) == 1:
        cb_car.set(cars[0])

    tk.Label(dlg, text="날짜", anchor='w').grid(row=2, column=0, padx=(14, 6), pady=4, sticky='w')
    date_row = tk.Frame(dlg)
    date_row.grid(row=2, column=1, columnspan=2, padx=4, pady=4, sticky='w')
    e_date = tk.Entry(date_row, width=14, justify='center')
    e_date.pack(side='left')
    e_date.insert(0, date.today().strftime('%Y-%m-%d'))
    btn_cal = tk.Button(date_row, text="달력", width=6)
    btn_cal.pack(side='left', padx=(6, 0))

    tk.Label(dlg, text="ODO (km)", anchor='w').grid(row=3, column=0, padx=(14, 6), pady=4, sticky='w')
    e_odo = tk.Entry(dlg, width=16, justify='right')
    e_odo.grid(row=3, column=1, padx=4, pady=4, sticky='w')
    tk.Label(dlg, text="차량 계기판의 누적 주행거리", fg='gray', anchor='w').grid(row=3, column=2, padx=(4, 14), sticky='w')

    info_var, hint_var, status_var = tk.StringVar(value=''), tk.StringVar(value=''), tk.StringVar(value='')
    delta_var, hint2_var, over_var = tk.StringVar(value=''), tk.StringVar(value=''), tk.StringVar(value='')     # 참고 문구를 [앞부분 / 이번 운행거리 줄(굵게·크게·파랑) / 뒷부분 / ODO 경고(빨강·굵게)]으로 나눠 보여 준다
    tk.Label(dlg, textvariable=info_var, justify='left', anchor='w', fg='#333333', wraplength=520).grid(row=4, column=0, columnspan=3, padx=14, pady=(8, 0), sticky='w')
    hint_box = tk.Frame(dlg)
    hint_box.grid(row=5, column=0, columnspan=3, padx=14, pady=(4, 0), sticky='w')
    same_var = tk.StringVar(value='')
    lbl_same = tk.Label(hint_box, textvariable=same_var, justify='left', anchor='w', fg=_HINT_FG['error'], font=('', 10, 'bold'), wraplength=520)   # 같은 날짜에 이미 기록이 있을 때: 빨간 굵은 글씨
    lbl_hint = tk.Label(hint_box, textvariable=hint_var, justify='left', anchor='w', fg=_HINT_FG['info'], wraplength=520)
    lbl_delta = tk.Label(hint_box, textvariable=delta_var, justify='left', anchor='w', fg=_DELTA_FG, font=('', 10, 'bold'), wraplength=520)   # '이번 운행거리: … | 최근 N구간 평균: …' 줄: 한 단계 더 진하고 크게, 진한 파랑 ('최근 구간별 운행거리' 줄 바로 아래)
    lbl_hint2 = tk.Label(hint_box, textvariable=hint2_var, justify='left', anchor='w', fg=_HINT_FG['info'], wraplength=520)
    lbl_over = tk.Label(hint_box, textvariable=over_var, justify='left', anchor='w', fg=_HINT_FG['error'], font=('', 9, 'bold'), wraplength=520)   # ODO 경고('이전 기록보다 … 늘었습니다' / '평균 … 의 N배…'): 항상 빨간 굵은 글씨

    def layout_hint():
        """같은 날짜 알림(맨 위, 빨간 굵은 글씨) -> 참고 앞부분 -> 이번 운행거리 줄 -> 참고 뒷부분 -> ODO 빨간 경고 순서로, 글이 있는 것만 차례로 보인다."""
        for lb in (lbl_same, lbl_hint, lbl_delta, lbl_hint2, lbl_over):
            lb.pack_forget()
        if same_var.get():
            lbl_same.pack(side='top', anchor='w', pady=(0, 3))
        for lb, var in ((lbl_hint, hint_var), (lbl_delta, delta_var), (lbl_hint2, hint2_var), (lbl_over, over_var)):
            if var.get():
                lb.pack(side='top', anchor='w')

    def show_same(text):
        """같은 날짜 기록 알림을 보이거나 숨긴다 (보일 때는 참고 문구 맨 위에 빨간 굵은 글씨로)."""
        same_var.set(text)
        layout_hint()
    tk.Label(dlg, fg='gray', justify='left', anchor='w', wraplength=520,
             text=f"기록 위치: 같은 날짜 줄이 있으면 그 줄의 차량 칸, 없으면 날짜 순서에 맞게 새 줄을 끼워 넣습니다.\n기록 삭제: 차량·날짜를 고르고 [기록 삭제]를 누르면 그 날짜의 ODO 를 지웁니다.\n파일: {path}"
             ).grid(row=6, column=0, columnspan=3, padx=14, pady=(8, 0), sticky='w')
    tk.Label(dlg, textvariable=status_var, justify='left', anchor='w', fg='#1F6FEB', font=('', 9, 'bold')).grid(row=7, column=0, columnspan=3, padx=14, pady=(6, 0), sticky='w')
    bar = tk.Frame(dlg)
    bar.grid(row=8, column=0, columnspan=3, padx=14, pady=12, sticky='ew')
    btn_ok = tk.Button(bar, text="저장", width=10)
    btn_ok.pack(side='left')
    btn_open = tk.Button(bar, text="파일 열기", width=10, command=lambda: on_open_file())      # 주유 기록(운행거리) 엑셀 파일을 바로 열어 확인
    btn_open.pack(side='left', padx=(8, 0))
    btn_del = tk.Button(bar, text="기록 삭제", width=10, command=lambda: on_delete())             # 고른 차량·날짜의 ODO 를 엑셀에서 지움
    btn_del.pack(side='left', padx=(8, 0))
    btn_close = tk.Button(bar, text="닫기", width=10, command=dlg.destroy)
    btn_close.pack(side='right')

    def busy(text):
        """오래 걸리는 단계 표시: 진행 문구를 보이고 단추를 잠근 뒤 화면을 바로 갱신한다. (이 동안 창이 멈춘 것처럼 보이지 않도록)"""
        status_var.set(text)
        for b in (btn_ok, btn_open, btn_del, btn_cal, btn_close):
            b.config(state='disabled')
        dlg.config(cursor='watch')
        dlg.update()

    def idle():
        status_var.set('')
        for b in (btn_ok, btn_open, btn_del, btn_cal, btn_close):
            b.config(state='normal')
        dlg.config(cursor='')

    def _parse_date(text):
        d = parse_pin_date(str(text).strip(), str(date.today().year))
        if not d:
            return None
        y, m, dd = (int(x) for x in d.split('-'))
        return date(y, m, dd)

    def cur_date():
        return _parse_date(e_date.get())

    def refresh(*_a):
        """고른 차량·날짜·ODO 에 맞춰 참고 문구를 갱신한다 (운행거리 파일에서 읽은 값 기준)."""
        car = cb_car.get().strip()
        if car not in state['history']:
            info_var.set("차량번호를 고르세요.")
            hint_var.set(''); delta_var.set(''); hint2_var.set(''); over_var.set('')
            show_same('')
            return
        v = state['history'][car]
        recs = v['records']
        name = v['info'].get('name')
        name = name if isinstance(name, str) and name.strip() and name.strip().lower() != 'nan' else ''
        last3 = "  |  ".join(f"{r['date']} {_fmt(r['odo'])}" for r in reversed(recs[-3:])) if recs else "기록 없음"
        info_var.set(f"{car}{(' (' + name + ')') if name else ''}\n최근 기록: {last3}")
        text, level = context_hint(recs, cur_date(), parse_odo(e_odo.get()))
        head, delta_line, tail = _split_delta(text)
        tail, over_line = _split_over(tail)
        hint_var.set(head); delta_var.set(delta_line); hint2_var.set(tail); over_var.set(over_line)
        for lb in (lbl_hint, lbl_hint2):
            lb.config(fg=_HINT_FG[level])                    # '이번 운행거리' 줄은 항상 진한 파랑, ODO 경고 줄은 항상 빨간 굵은 글씨
        show_same(same_day_notice(recs, cur_date()))

    def remember_locally(car, d, odo):
        """방금 기록한 값을 화면의 기록 목록에 바로 반영한다 (파일을 다시 읽지 않아 빠름). 같은 날짜가 있으면 값만 바꾼다."""
        recs = state['history'][car]['records']
        ds = d.strftime('%Y-%m-%d')
        recs[:] = [r for r in recs if r['date'] != ds] + [{'date': ds, 'odo': float(odo), 'is_start_marker': False}]
        recs.sort(key=lambda r: r['date'])

    def on_open_file():
        """주유 기록(운행거리) 엑셀 파일을 엑셀로 바로 연다. 열어 둔 채로는 [저장]할 수 없으니, 확인한 뒤 엑셀에서 닫아야 한다."""
        if not os.path.exists(path):
            messagebox.showerror("주유기록", f"운행거리 파일을 찾을 수 없습니다.\n{path}\n\n[경로 입력]에서 경로를 확인하세요.", parent=dlg)
            return
        try:
            if hasattr(os, 'startfile'):
                os.startfile(path)                                       # Windows: 연결된 프로그램(엑셀)으로 열기
            else:
                subprocess.Popen(['xdg-open', path])
        except OSError as e:
            messagebox.showerror("주유기록", f"파일을 열지 못했습니다.\n{path}\n{e}", parent=dlg)
            return
        status_var.set("운행거리 파일을 열었습니다. 엑셀에서 열어 둔 채로는 [저장]할 수 없으니, 확인한 뒤 엑셀에서 닫아 주세요.")

    def on_calendar():
        picked = pick_date(tk, dlg, cur_date())
        if picked:
            e_date.delete(0, 'end')
            e_date.insert(0, picked.strftime('%Y-%m-%d'))
            refresh()

    def on_record(_ev=None):
        car = cb_car.get().strip()
        d = cur_date()
        odo = parse_odo(e_odo.get())
        if car not in state['history']:
            messagebox.showwarning("주유기록", "차량번호를 고르세요.", parent=dlg)
            return
        if d is None:
            messagebox.showwarning("주유기록", f"날짜 '{e_date.get().strip()}' 형식이 올바르지 않습니다. (예: 2026-10-14 / 10-14) 달력으로 고를 수도 있습니다.", parent=dlg)
            return
        if odo is None:
            messagebox.showwarning("주유기록", f"ODO '{e_odo.get().strip()}' 는 0보다 큰 숫자여야 합니다. (예: 123456)", parent=dlg)
            return
        t0 = time.monotonic()
        if not holder.alive and settings.EXCEL_SAFETY_CHECK and not _prepare_excel(dlg):   # 엑셀이 열려 있으면 닫고 다시 하라고 안내 (우리가 띄워 둔 엑셀이 있으면 점검하지 않는다)
            return
        busy("기록 내용을 확인하는 중...")
        try:
            plan = fillup_io.preview(path, car, d, odo, holder=holder)
        except fillup_io.FillupError as e:
            idle()
            messagebox.showerror("주유기록", str(e), parent=dlg)
            return
        except Exception as e:
            idle()
            messagebox.showerror("주유기록", f"엑셀 파일을 읽는 중 오류가 났습니다.\n{e}", parent=dlg)
            return
        idle()
        if plan['errors']:
            messagebox.showerror("주유기록 - 기록할 수 없습니다", "\n".join(plan['errors']), parent=dlg)
            return
        if plan['action'] == 'same':
            messagebox.showinfo("주유기록", f"이미 같은 값이 기록되어 있습니다.\n\n{fillup_io.plan_text(plan)}", parent=dlg)
            return
        msg = fillup_io.plan_text(plan)
        if plan['warnings']:
            msg += "\n\n[주의]\n" + "\n".join("· " + w for w in plan['warnings'])
        msg += "\n\n엑셀 파일에 기록할까요? (기록 직전 파일은 백업 폴더에 복사됩니다)"
        if not messagebox.askyesno("주유 기록 확인", msg, parent=dlg, icon='warning' if plan['warnings'] else 'question'):
            return
        t1 = time.monotonic()
        busy("엑셀에 기록하는 중..." + ("" if holder.alive else " (처음에는 엑셀을 준비하느라 몇 초 걸립니다)"))
        try:
            done, backup = fillup_io.record(path, car, d, odo, expected=plan, holder=holder)
        except fillup_io.FillupError as e:
            idle()
            messagebox.showerror("주유기록 - 기록 실패", str(e), parent=dlg)
            return
        except Exception as e:
            idle()
            messagebox.showerror("주유기록 - 기록 실패", f"기록 중 오류가 났습니다.\n{e}", parent=dlg)
            return
        idle()
        col = fillup_io.col_letter(done['odo_col'])
        extra = f" / 운행거리 {_fmt(done['dist'])}km -> {fillup_io.col_letter(done['dist_col'])}열" if done['dist_action'] == 'write' else ''
        print(f"[안내] 주유기록: {car} {d} ODO {_fmt(odo)} -> {done['row']}행 {col}열 ({'새 줄 삽입' if done['action'] == 'insert' else '기존 줄'}){extra} / 백업: {backup} / 기록 {time.monotonic() - t1:.1f}초")
        messagebox.showinfo("주유기록", f"기록했습니다.\n\n{fillup_io.plan_text(done)}\n\n백업: {backup}", parent=dlg)
        remember_locally(car, d, odo)
        e_odo.delete(0, 'end')
        refresh()
        e_odo.focus_set()

    btn_cal.config(command=on_calendar)
    def remove_locally(car, d):
        """방금 지운 기록을 화면의 기록 목록에서도 바로 뺀다 (파일을 다시 읽지 않아 빠름)."""
        recs = state['history'][car]['records']
        ds = d.strftime('%Y-%m-%d')
        recs[:] = [r for r in recs if r['date'] != ds]

    def on_delete(_ev=None):
        """[기록 삭제]: 고른 차량·날짜의 ODO 를 운행거리 엑셀에서 지운다. 지울 내용을 보여 주고 확인한 뒤, 직전 파일을 백업하고 지운다."""
        car = cb_car.get().strip()
        d = cur_date()
        if car not in state['history']:
            messagebox.showwarning("주유 기록 삭제", "차량번호를 고르세요.", parent=dlg)
            return
        if d is None:
            messagebox.showwarning("주유 기록 삭제", f"날짜 '{e_date.get().strip()}' 형식이 올바르지 않습니다. (예: 2026-10-14 / 10-14) 달력으로 고를 수도 있습니다.", parent=dlg)
            return
        if not holder.alive and settings.EXCEL_SAFETY_CHECK and not _prepare_excel(dlg):
            return
        busy("삭제할 기록을 확인하는 중...")
        try:
            plan = fillup_delete.preview_delete(path, car, d, holder=holder)
        except fillup_io.FillupError as e:
            idle()
            messagebox.showerror("주유 기록 삭제", str(e), parent=dlg)
            return
        except Exception as e:
            idle()
            messagebox.showerror("주유 기록 삭제", f"엑셀 파일을 읽는 중 오류가 났습니다.\n{e}", parent=dlg)
            return
        idle()
        if plan['errors']:
            messagebox.showerror("주유 기록 삭제 - 삭제할 수 없습니다", "\n".join(plan['errors']), parent=dlg)
            return
        msg = fillup_delete.delete_text(plan)
        if plan['warnings']:
            msg += "\n\n[주의]\n" + "\n".join("· " + w for w in plan['warnings'])
        tail = "\n\n※ 삭제 직전 파일은 백업 폴더에 복사됩니다. 되돌리려면 그 백업 파일을 사용하세요."
        delete_row = False
        if plan['row_empty']:                                          # ODO 를 지우면 날짜만 남는 줄: 줄도 지울지 묻는다
            ans = messagebox.askyesnocancel(
                "주유 기록 삭제 확인",
                msg + "\n\n이 기록을 삭제할까요?\n[예]  ODO 를 지우고, 날짜만 남는 줄도 삭제\n[아니오]  ODO 만 지우고 날짜 줄은 남김\n[취소]  삭제하지 않음" + tail,
                parent=dlg, icon='warning', default='cancel')
            if ans is None:
                return
            delete_row = bool(ans)
        elif not messagebox.askyesno("주유 기록 삭제 확인", msg + "\n\n이 기록을 삭제할까요?" + tail, parent=dlg, icon='warning', default='no'):
            return
        t1 = time.monotonic()
        busy("엑셀에서 삭제하는 중..." + ("" if holder.alive else " (처음에는 엑셀을 준비하느라 몇 초 걸립니다)"))
        try:
            done, backup, row_deleted = fillup_delete.record_delete(path, car, d, expected=plan, delete_row=delete_row, holder=holder)
        except fillup_io.FillupError as e:
            idle()
            messagebox.showerror("주유 기록 삭제 - 삭제 실패", str(e), parent=dlg)
            return
        except Exception as e:
            idle()
            messagebox.showerror("주유 기록 삭제 - 삭제 실패", f"삭제 중 오류가 났습니다.\n{e}", parent=dlg)
            return
        idle()
        print(f"[안내] 주유기록 삭제: {car} {d} ODO {_fmt(done['old_odo'])} -> {done['row']}행 {fillup_io.col_letter(done['odo_col'])}열 ({'줄도 삭제' if row_deleted else '내용만 삭제'}) / 백업: {backup} / {time.monotonic() - t1:.1f}초")
        messagebox.showinfo("주유 기록 삭제", f"삭제했습니다.\n\n{fillup_delete.delete_text(done, row_deleted)}\n\n백업: {backup}", parent=dlg)
        remove_locally(car, d)
        refresh()

    btn_ok.config(command=on_record)
    cb_car.bind('<<ComboboxSelected>>', refresh)
    e_date.bind('<KeyRelease>', refresh)
    def on_odo_key(_ev=None):
        """ODO 칸에 쓰는 동안 3자리마다 ',' 를 넣는다 (커서 위치 유지). 그런 다음 참고 문구를 갱신한다."""
        try:
            txt = e_odo.get()
            new, p = format_odo_input(txt, e_odo.index('insert'))
            if new != txt:
                e_odo.delete(0, 'end')
                e_odo.insert(0, new)
                e_odo.icursor(p)
        except tk.TclError:
            pass
        refresh()
    e_odo.bind('<KeyRelease>', on_odo_key)
    e_odo.bind('<Return>', on_record)
    dlg.bind('<Escape>', lambda ev: dlg.destroy())
    refresh()
    _center_on_parent(dlg, parent)
    _schedule_fade_in(dlg)
    (e_odo if cb_car.get() else cb_car).focus_set()
    try:
        parent.wait_window(dlg)
    finally:
        holder.close()                                                     # 띄워 둔 엑셀이 있으면 종료 (없으면 아무것도 안 함)
