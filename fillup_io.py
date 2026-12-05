# -*- coding: utf-8 -*-
"""fillup_io.py - [주유기록] 운행거리 엑셀에 주유한 날의 ODO 와 운행거리를 기록 (기록 계획 세우기 + 엑셀 쓰기)

[역할] - make_plan     : 엑셀 칸 값(격자)을 보고 "어느 칸에 무엇을 쓸지"를 정한다. (엑셀 없이 시험할 수 있는 순수 계산)
                         같은 날짜 줄이 있으면 그 줄의 차량 칸에, 없으면 날짜 순서에 맞는 자리에 새 줄을 끼워 넣어 기록한다.
                         운행거리(= 이번 ODO - 이전 기록 ODO)도 계산해 settings.FILLUP_DISTANCE_COL_OFFSET 이 가리키는 칸(기본: 같은 차량의 비고 열)에 함께 쓴다.
                         그 칸에 이미 다른 내용이 있으면 덮어쓰지 않고 건너뛴다. 중간 날짜에 끼워 넣으면 다음 기록의 운행거리도 새 값으로 고친다
                         (그 칸이 이 프로그램이 계산해 쓴 값과 같을 때만).
       - recent_average / distance_status : 최근 구간들의 평균 운행거리와, 이번 운행거리가 평균과 많이 다른지(ODO 오타 의심) 판단 (창에서도 쓴다)
       - apply_plan    : 계획대로 시트에 쓴다 (새 줄 삽입, 날짜·ODO·운행거리 값, 이웃 줄의 서식 따라 하기)
       - read_grid     : 엑셀을 띄우지 않고 파일에서 바로 칸 값을 읽는다(openpyxl, 저장돼 있는 값). 확인 창에 보이는 계획과 저장 후 확인에 쓴다 -> 빠름
       - preview       : 계획만 세운다 (파일은 바뀌지 않음). 엑셀을 띄우지 않고 read_grid 로 읽는다. (읽지 못하면 엑셀로 읽는다)
       - record        : 기록 직전 파일을 백업하고, 엑셀(COM)로 열어 계획대로 쓰고 저장한 뒤, 저장된 파일을 다시 읽어 확인한다
       - ExcelHolder   : 주유기록 창이 열려 있는 동안 엑셀을 한 번만 띄워(처음 기록할 때) 계속 재사용하고, 창을 닫을 때 종료한다 (엑셀 시작·종료가 가장 오래 걸리므로)
       - ComSheet      : 엑셀(COM) 시트를 위 함수들이 쓰는 모양(grid / set_value / insert_row / 서식)으로 감싼 것
[칸 위치] settings.py 의 MILEAGE_* 값 (engine.parse_mileage_data 의 읽기 규칙과 같아야 한다)
          맨 왼쪽 열=날짜, 차량마다 (ODO, 비고) 두 열, 차량번호는 3행, 날짜·ODO 는 5행부터, 첫 번째 시트
[왜 쓸 때는 엑셀(COM)을 쓰나] openpyxl 로 저장하면 수식 칸의 계산 결과(캐시)가 지워져, 이 프로그램이 파일을 읽을 때(pandas) 그 칸이 비어 보일 수 있다.
          엑셀이 직접 저장하면 계산 결과가 함께 저장되므로 안전하다. (읽기만 하는 곳은 openpyxl 로 빠르게 읽는다)
[안전장치] 기록 전에 확인 창 / 파일 백업(settings.FILLUP_BACKUP_*) / 이미 값이 있는 칸은 덮어쓰기 전에 알림 /
          ODO 가 이전 기록 이하이거나 다음 기록 이상이면 기록하지 않음 / 운행거리가 최근 평균과 많이 다르면 경고 / 저장 후 파일을 다시 읽어 확인
[이 파일을 고치는 경우] 기록 위치 규칙, 운행거리 계산·기록 칸, 백업, 확인 항목, 엑셀 사용 방식을 바꿀 때. 화면은 ui_fillup.py.
[불러다 쓰는 파일] ui_fillup.py
[이 파일이 부르는 파일] settings.py, specs.py, excel_io.py (엑셀을 띄울 때만), openpyxl (파일 읽기)
"""
import os
import re
import shutil
from datetime import date, datetime, timedelta
import settings
from specs import parse_pin_date

_EXCEL_EPOCH = date(1899, 12, 30)          # 엑셀 날짜 번호의 0일


class FillupError(Exception):
    """기록할 수 없는 상황 (사용자에게 그대로 보여 줄 문구를 담는다)"""


# ---------------------------------------------------------------------
# 칸 값 해석
# ---------------------------------------------------------------------
def col_letter(c):
    """열 번호(1부터) -> 엑셀 열 글자 (1->A, 27->AA)"""
    s = ''
    while c > 0:
        c, rem = divmod(c - 1, 26)
        s = chr(65 + rem) + s
    return s


def cell_to_date(v):
    """칸 값 -> date (날짜가 아니면 None). 엑셀 날짜 번호(실수)·날짜·'2026-10-14' 같은 글자를 받는다."""
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return _EXCEL_EPOCH + timedelta(days=int(v)) if 36526 <= v < 73051 else None         # 2000-01-01 ~ 2099 사이만 날짜로 본다
    if isinstance(v, str) and v.strip():
        d = parse_pin_date(v.strip(), str(date.today().year))
        if d:
            y, m, dd = (int(x) for x in d.split('-'))
            return date(y, m, dd)
    return None


def cell_to_text(v):
    """칸 값 -> 글자 (차량번호 비교용: 1799.0 -> '1799')"""
    if v is None:
        return ''
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def cell_to_number(v):
    """칸 값 -> 숫자 (숫자가 아니거나 비었으면 None)"""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.replace(',', '').strip())
        except ValueError:
            return None
    return None


def _fmt_km(v):
    return f"{int(v):,}" if float(v) == int(v) else f"{v:,.1f}"


def _is_blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


# ---------------------------------------------------------------------
# 운행거리 평균·오타 점검 (엑셀 없이 계산, 창에서도 사용)
# ---------------------------------------------------------------------
def recent_distances(points, before, n=None):
    """points=[(date, odo), ...] (한 차량의 기록). before(date) 이전 기록만 써서, 바로 이어진 기록끼리의 운행거리(ODO 차이)를
    오래된 것부터 차례로 모아 마지막 n 개를 돌려준다. (0 이하 차이는 제외)"""
    n = int(n if n is not None else settings.FILLUP_AVG_COUNT)
    pts = sorted((d, float(o)) for d, o in points if d < before)
    diffs = [b[1] - a[1] for a, b in zip(pts, pts[1:])]
    diffs = [x for x in diffs if x > 0]
    return diffs[-n:] if n > 0 else diffs


def recent_average(points, before, n=None):
    """(평균 운행거리 또는 None, 평균에 쓴 구간별 운행거리 목록(오래된 것부터))"""
    ds = recent_distances(points, before, n)
    return (sum(ds) / len(ds) if ds else None), ds


def distance_status(delta, avg):
    """이번 운행거리(delta)가 평균(avg)과 많이 다른지: 'high'(너무 큼) / 'low'(너무 작음) / 'ok' / None(비교할 평균이 없음)"""
    if delta is None or avg is None or avg <= 0:
        return None
    ratio = delta / avg
    if ratio >= settings.FILLUP_AVG_WARN_HIGH:
        return 'high'
    if ratio <= settings.FILLUP_AVG_WARN_LOW:
        return 'low'
    return 'ok'


def distance_warning(delta, avg, n):
    """평균과 많이 다르면 경고 문구, 아니면 None"""
    st = distance_status(delta, avg)
    if st == 'high':
        return f"이번 운행거리 {_fmt_km(delta)}km 는 최근 {n}구간 평균 {_fmt_km(round(avg))}km 의 {delta / avg:.1f}배입니다. ODO 에 오타(자릿수·숫자)가 없는지 확인하세요."
    if st == 'low':
        return f"이번 운행거리 {_fmt_km(delta)}km 는 최근 {n}구간 평균 {_fmt_km(round(avg))}km 의 {delta / avg:.1f}배로 많이 작습니다. ODO 에 오타가 없는지 확인하세요."
    return None


# ---------------------------------------------------------------------
# 운행거리 칸의 내용
# ---------------------------------------------------------------------
def _dist_value(v):
    """엑셀 칸에 쓸 운행거리 값 (settings.FILLUP_DISTANCE_TEXT 가 있으면 글자, 없으면 숫자)"""
    if settings.FILLUP_DISTANCE_TEXT:
        return settings.FILLUP_DISTANCE_TEXT.format(km=_fmt_km(round(v, 1)))
    return int(v) if float(v) == int(v) else round(float(v), 1)


def _dist_matches(raw, v):
    """칸 내용(raw)이 운행거리 v 를 이 프로그램이 쓰는 방식으로 적은 것과 같은가"""
    if v is None or _is_blank(raw):
        return False
    if settings.FILLUP_DISTANCE_TEXT:
        return isinstance(raw, str) and raw.strip() == _dist_value(v)
    n = cell_to_number(raw)
    return n is not None and abs(n - float(v)) < 0.05


# ---------------------------------------------------------------------
# 기록 계획 (엑셀 없이 계산)
# ---------------------------------------------------------------------
def make_plan(grid, car, d, odo):
    """grid[r-1][c-1] = 엑셀 r행 c열 값. car=차량번호 글자, d=date, odo=숫자(km).
    반환 plan(dict): car, date, odo, odo_col, row, action('insert'|'fill'|'overwrite'|'same'), old(덮어쓸 때 기존 값),
                    prev/next((date, odo, row) 또는 None), delta(이전 기록과의 차이 = 이번 운행거리),
                    avg/avg_n(최근 평균 운행거리와 평균에 쓴 구간 수), fmt_ref('above'|'below'|None),
                    dist_col(운행거리를 쓸 열 또는 None) / dist(쓸 운행거리 또는 None) / dist_action('write'|'skip'|None),
                    next_fix({'row','value','old'}: 다음 기록의 운행거리를 새 값으로 고칠 때) / notes(참고) /
                    warnings(확인이 필요한 주의) / errors(있으면 기록 불가)"""
    S = settings
    plan = {'car': car, 'date': d, 'odo': odo, 'odo_col': None, 'row': None, 'action': None, 'old': None, 'prev': None, 'next': None,
            'delta': None, 'avg': None, 'avg_n': 0, 'fmt_ref': None, 'dist_col': None, 'dist': None, 'dist_action': None,
            'next_fix': None, 'notes': [], 'warnings': [], 'errors': []}
    nrows = len(grid)
    ncols = max((len(r) for r in grid), default=0)

    def at(r, c):
        return grid[r - 1][c - 1] if 1 <= r <= nrows and 1 <= c <= len(grid[r - 1]) else None

    c = S.MILEAGE_FIRST_CAR_COL
    while c + 1 <= ncols:                                          # engine.parse_mileage_data 와 같은 규칙: (ODO, 비고) 두 열이 모두 있는 차량만
        if cell_to_text(at(S.MILEAGE_CAR_ROW, c)) == car:
            plan['odo_col'] = c
            break
        c += S.MILEAGE_COL_STEP
    if plan['odo_col'] is None:
        plan['errors'].append(f"운행거리 엑셀의 {S.MILEAGE_CAR_ROW}행에서 차량번호 '{car}' 를 찾지 못했습니다.")
        return plan
    oc, dc, first = plan['odo_col'], S.MILEAGE_DATE_COL, S.MILEAGE_FIRST_DATA_ROW

    if S.FILLUP_WRITE_DISTANCE:
        off = int(S.FILLUP_DISTANCE_COL_OFFSET)
        if 1 <= off < S.MILEAGE_COL_STEP:
            plan['dist_col'] = oc + off
        else:                                                      # 다음 차량의 ODO 열을 건드리지 않도록 막는다
            plan['errors'].append(f"settings.py 의 FILLUP_DISTANCE_COL_OFFSET({off}) 은 1 이상, MILEAGE_COL_STEP({S.MILEAGE_COL_STEP}) 보다 작아야 합니다.")

    date_rows = [(r, cell_to_date(at(r, dc))) for r in range(first, nrows + 1)]
    date_rows = [(r, dt) for r, dt in date_rows if dt is not None]
    recs = [(dt, cell_to_number(at(r, oc)), r) for r, dt in date_rows]
    recs = [x for x in recs if x[1] is not None]                   # 이 차량의 (날짜, ODO, 행)

    same = next((r for r, dt in date_rows if dt == d), None)
    old_odo = None
    if same is not None:
        plan['row'] = same
        raw = at(same, oc)
        if _is_blank(raw):
            plan['action'] = 'fill'
        elif cell_to_number(raw) == float(odo):
            plan['action'] = 'same'
        else:
            plan['action'] = 'overwrite'
            plan['old'] = cell_to_number(raw) if cell_to_number(raw) is not None else raw
            old_odo = plan['old'] if isinstance(plan['old'], float) else None
            old_txt = _fmt_km(plan['old']) if isinstance(plan['old'], float) else plan['old']
            plan['warnings'].append(f"{d} 줄의 이 차량 칸에 이미 {old_txt} 가 적혀 있습니다. {_fmt_km(odo)} 로 바꿉니다.")
    else:
        bigger = [r for r, dt in date_rows if dt > d]
        plan['action'] = 'insert'
        plan['row'] = min(bigger) if bigger else (max(r for r, _ in date_rows) + 1 if date_rows else first)
        plan['fmt_ref'] = 'above' if (date_rows and any(r == plan['row'] - 1 for r, _ in date_rows)) else ('below' if bigger else None)

    before = [x for x in recs if x[0] < d]
    after = [x for x in recs if x[0] > d]
    if before:
        p = max(before, key=lambda x: x[0])
        plan['prev'] = p
        plan['delta'] = odo - p[1]
        if odo <= p[1]:
            plan['errors'].append(f"ODO {_fmt_km(odo)} 는 이전 기록({p[0]} {_fmt_km(p[1])})보다 커야 합니다.")
        elif plan['delta'] >= S.FILLUP_MAX_DELTA_KM:
            plan['warnings'].append(f"이전 기록보다 {_fmt_km(plan['delta'])}km 늘었습니다. (경고 기준 {S.FILLUP_MAX_DELTA_KM}km) 입력이 맞는지 확인하세요.")
        else:                                                      # 평균 운행거리와 비교해 ODO 오타 점검
            plan['avg'], ds = recent_average([(x[0], x[1]) for x in recs], d)
            plan['avg_n'] = len(ds)
            w = distance_warning(plan['delta'], plan['avg'], plan['avg_n'])
            if w:
                plan['warnings'].append(w)
    if after:
        n = min(after, key=lambda x: x[0])
        plan['next'] = n
        if odo >= n[1]:
            plan['errors'].append(f"ODO {_fmt_km(odo)} 는 다음 기록({n[0]} {_fmt_km(n[1])})보다 작아야 합니다.")
        else:
            plan['warnings'].append(f"이미 {n[0]} 기록이 있는 중간 날짜입니다. 이 날짜가 속한 주유 구간이 둘로 나뉩니다. (이미 처리한 구간이면 다시 계산이 필요할 수 있습니다)")
    if d > date.today():
        plan['warnings'].append(f"오늘({date.today()})보다 나중 날짜입니다.")

    # 운행거리 칸 (오류가 없을 때만)
    if plan['dist_col'] and not plan['errors'] and plan['action'] != 'same':
        dcol = plan['dist_col']
        prev_odo = plan['prev'][1] if plan['prev'] else None
        if plan['delta'] is not None and plan['delta'] > 0:
            plan['dist'] = plan['delta']
            raw = at(plan['row'], dcol) if plan['action'] != 'insert' else None
            old_dist = (old_odo - prev_odo) if (old_odo is not None and prev_odo is not None) else None       # 덮어쓰기 전에 이 프로그램이 계산해 썼을 값
            if _is_blank(raw) or _dist_matches(raw, old_dist):
                plan['dist_action'] = 'write'
            else:
                plan['dist_action'] = 'skip'
                plan['notes'].append(f"{col_letter(dcol)}{plan['row']} 칸에 이미 '{raw}' 가 있어 운행거리는 기록하지 않습니다.")
        else:
            plan['notes'].append("이전 기록이 없어 운행거리는 기록하지 않습니다.")
        if plan['next']:                                           # 중간에 끼워 넣으면 다음 기록의 운행거리(= 다음 ODO - 이 ODO)도 달라진다
            nrow = plan['next'][2]
            ref_old = old_odo if old_odo is not None else prev_odo   # 바꾸기 전에 다음 기록이 기준으로 삼던 ODO
            old_next = (plan['next'][1] - ref_old) if ref_old is not None else None
            raw_n = at(nrow, dcol)
            if _dist_matches(raw_n, old_next):                      # 이 프로그램이 계산해 쓴 값 그대로일 때만 새 값으로 고친다
                plan['next_fix'] = {'row': nrow, 'value': plan['next'][1] - odo, 'old': raw_n}
            elif not _is_blank(raw_n):
                plan['notes'].append(f"다음 기록({plan['next'][0]})의 운행거리 칸({col_letter(dcol)}{nrow})은 내용이 달라 그대로 둡니다.")
    return plan


def _row_after_insert(plan, row):
    """새 줄을 끼워 넣은 뒤의 행 번호 (끼워 넣은 줄 이후의 줄은 한 칸씩 밀린다)"""
    return row + 1 if plan['action'] == 'insert' and row >= plan['row'] else row


def plan_text(plan):
    """확인 창에 보여 줄 기록 내용"""
    col = col_letter(plan['odo_col'])
    where = {'insert': f"새 줄을 {plan['row']}행에 끼워 넣고 날짜와 {col}열(ODO)에 기록",
             'fill': f"{plan['row']}행(같은 날짜 줄)의 {col}열(ODO)에 기록",
             'overwrite': f"{plan['row']}행의 {col}열(ODO)을 바꿈",
             'same': f"{plan['row']}행의 {col}열에 이미 같은 값이 있음"}[plan['action']]
    lines = [f"차량번호: {plan['car']}", f"날짜: {plan['date']}", f"ODO: {_fmt_km(plan['odo'])} km", f"기록 위치: {where}"]
    if plan['prev']:
        lines.append(f"이전 기록: {plan['prev'][0]}  {_fmt_km(plan['prev'][1])} km")
        if plan['delta'] is not None and plan['delta'] > 0:
            avg = f"  (최근 {plan['avg_n']}구간 평균 {_fmt_km(round(plan['avg']))} km)" if plan['avg'] else ""
            lines.append(f"이번 운행거리: {_fmt_km(plan['delta'])} km{avg}")
    if plan['dist_action'] == 'write':
        lines.append(f"운행거리 기록: {col_letter(plan['dist_col'])}{plan['row']} 칸에 {plan['dist'] if settings.FILLUP_DISTANCE_TEXT == '' else _dist_value(plan['dist'])}")
    elif plan['dist_action'] == 'skip':
        lines.append("운행거리 기록: 건너뜀 (그 칸에 이미 내용이 있음)")
    if plan['next']:
        lines.append(f"다음 기록: {plan['next'][0]}  {_fmt_km(plan['next'][1])} km")
    if plan['next_fix']:
        lines.append(f"다음 기록의 운행거리도 {_fmt_km(plan['next_fix']['value'])} km 로 고침 ({col_letter(plan['dist_col'])}{_row_after_insert(plan, plan['next_fix']['row'])} 칸)")
    for n in plan['notes']:
        lines.append("참고: " + n)
    return "\n".join(lines)


def apply_plan(ws, plan):
    """계획대로 시트에 쓴다. ws 는 grid/set_value/insert_row/get_number_format/set_number_format 을 가진 시트(ComSheet 등)."""
    S = settings
    r, dc, oc = plan['row'], S.MILEAGE_DATE_COL, plan['odo_col']
    writes_dist = plan['dist_action'] == 'write' and plan['dist_col']
    if plan['action'] == 'insert':
        ws.insert_row(r)                                              # 이 줄 아래로 밀어내고 빈 줄을 만든다 (아래쪽 합계 줄 등은 그대로 밀림)
        ref = r - 1 if plan['fmt_ref'] == 'above' else (r + 1 if plan['fmt_ref'] == 'below' else None)
        for col in [dc, oc] + ([plan['dist_col']] if writes_dist else []):          # 이웃 줄의 서식(날짜 모양·숫자 모양)을 따라 한다
            fmt = ws.get_number_format(ref, col) if ref else None
            if not fmt and col == dc:
                fmt = S.FILLUP_DATE_FORMAT
            if fmt:
                ws.set_number_format(r, col, fmt)
        ws.set_value(r, dc, (plan['date'] - _EXCEL_EPOCH).days)
    odo = plan['odo']
    ws.set_value(r, oc, int(odo) if float(odo) == int(odo) else float(odo))
    if writes_dist:
        ws.set_value(r, plan['dist_col'], _dist_value(plan['dist']))
    if plan['next_fix']:
        ws.set_value(_row_after_insert(plan, plan['next_fix']['row']), plan['dist_col'], _dist_value(plan['next_fix']['value']))


def _check_written(ws, plan):
    """쓴 뒤 다시 읽어 날짜·ODO·운행거리가 맞는지 확인. 맞으면 None, 틀리면 문구"""
    g = ws.grid()
    r, oc = plan['row'], plan['odo_col']
    try:
        got_odo = cell_to_number(g[r - 1][oc - 1])
        got_date = cell_to_date(g[r - 1][settings.MILEAGE_DATE_COL - 1])
        got_dist = g[r - 1][plan['dist_col'] - 1] if plan['dist_action'] == 'write' else None
        nf = plan['next_fix']
        got_next = g[_row_after_insert(plan, nf['row']) - 1][plan['dist_col'] - 1] if nf else None
    except IndexError:
        return "쓴 칸을 다시 읽지 못했습니다."
    if got_odo != float(plan['odo']):
        return f"{r}행 {col_letter(oc)}열을 다시 읽으니 {got_odo} 입니다. (기록하려던 값 {plan['odo']})"
    if got_date != plan['date']:
        return f"{r}행의 날짜를 다시 읽으니 {got_date} 입니다. (기록하려던 날짜 {plan['date']})"
    if plan['dist_action'] == 'write' and not _dist_matches(got_dist, plan['dist']):
        return f"{r}행 {col_letter(plan['dist_col'])}열(운행거리)을 다시 읽으니 {got_dist!r} 입니다. (기록하려던 값 {plan['dist']})"
    if plan['next_fix'] and not _dist_matches(got_next, plan['next_fix']['value']):
        return f"다음 기록의 운행거리 칸을 다시 읽으니 {got_next!r} 입니다. (고치려던 값 {plan['next_fix']['value']})"
    return None


# ---------------------------------------------------------------------
# 파일 읽기 (엑셀을 띄우지 않음) - 빠름
# ---------------------------------------------------------------------
def read_grid(path):
    """운행거리 파일의 첫 번째 시트를 엑셀 없이 읽어 grid[r-1][c-1] 로 돌려준다 (openpyxl, 저장돼 있는 값). 맨 아래 빈 줄은 뺀다.
    엑셀이 그 파일을 열어 둔 채여도 읽을 수 있다. 읽지 못하면 예외를 그대로 낸다."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        try:
            ws.reset_dimensions()                                      # 파일에 적힌 시트 크기가 틀려도 실제 있는 줄만 읽도록
        except Exception:
            pass
        g = [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    while g and all(v is None for v in g[-1]):
        g.pop()
    return g


class _FileSheet:
    """read_grid 로 파일에서 바로 읽는 시트 (저장 후 확인용: _check_written 이 쓰는 grid() 만 있다)"""

    def __init__(self, path):
        self.path = path

    def grid(self):
        return read_grid(self.path)


# ---------------------------------------------------------------------
# 엑셀(COM)
# ---------------------------------------------------------------------
class ComSheet:
    """엑셀(COM) 시트를 make_plan/apply_plan 이 쓰는 모양으로 감싼다. (값은 Value2: 날짜는 번호, 숫자는 실수)"""

    def __init__(self, ws):
        self.ws = ws

    def grid(self):
        ur = self.ws.UsedRange
        nrows = int(ur.Row) + int(ur.Rows.Count) - 1
        ncols = int(ur.Column) + int(ur.Columns.Count) - 1
        vals = self.ws.Range(self.ws.Cells(1, 1), self.ws.Cells(nrows, ncols)).Value2
        if not isinstance(vals, tuple):                                # 칸이 하나뿐이면 값 하나가 온다
            return [[vals]]
        return [list(row) for row in vals]

    def set_value(self, r, c, v):
        self.ws.Cells(r, c).Value2 = v

    def insert_row(self, r):
        self.ws.Rows(r).Insert()

    def get_number_format(self, r, c):
        return self.ws.Cells(r, c).NumberFormat

    def set_number_format(self, r, c, fmt):
        self.ws.Cells(r, c).NumberFormat = fmt


class ExcelHolder:
    """엑셀을 필요할 때 한 번만 띄워 계속 재사용한다. 엑셀을 띄우고 끄는 데 몇 초씩 걸려서, 기록할 때마다 새로 띄우면 느리다.
    - app : 처음 쓸 때 엑셀을 (보이지 않게) 띄우고 그 뒤로는 같은 엑셀을 돌려준다.  - alive : 지금 띄워 둔 엑셀이 있는가
    - close() : 우리가 띄운 엑셀을 종료한다 (주유기록 창을 닫을 때 반드시 부른다)"""

    def __init__(self):
        self._session = None

    @property
    def alive(self):
        return self._session is not None

    @property
    def app(self):
        if self._session is None:
            from excel_io import ExcelSession
            try:
                s = ExcelSession()
                s.__enter__()
            except RuntimeError as e:                                  # pywin32 없음 등
                raise FillupError(str(e))
            except Exception as e:
                raise FillupError(f"엑셀을 실행하지 못했습니다: {e}")
            self._session = s
        return self._session.app

    def close(self):
        s, self._session = self._session, None
        if s is not None:
            try:
                s.__exit__(None, None, None)
            except Exception:
                pass


def make_backup(path):
    """기록 직전 파일을 백업 폴더(운행거리 파일과 같은 폴더 안)에 복사하고, 오래된 백업을 정리한다. 백업 파일 경로를 돌려준다."""
    src = os.path.abspath(path)
    folder = os.path.join(os.path.dirname(src), settings.FILLUP_BACKUP_DIRNAME)
    os.makedirs(folder, exist_ok=True)
    stem, ext = os.path.splitext(os.path.basename(src))
    dst = os.path.join(folder, f"{stem}_{datetime.now():%Y%m%d_%H%M%S}{ext}")
    n = 1
    while os.path.exists(dst):                                         # 같은 초에 두 번 기록해도 덮어쓰지 않음
        dst = os.path.join(folder, f"{stem}_{datetime.now():%Y%m%d_%H%M%S}_{n}{ext}")
        n += 1
    shutil.copy2(src, dst)
    pat = re.compile(re.escape(stem) + r"_\d{8}_\d{6}(_\d+)?" + re.escape(ext) + r"$")
    olds = sorted(f for f in os.listdir(folder) if pat.match(f))
    for f in olds[:-max(1, int(settings.FILLUP_BACKUP_KEEP))]:
        try:
            os.remove(os.path.join(folder, f))
        except OSError:
            pass
    return dst


def _run_in_excel(path, read_only, fn, holder=None):
    """엑셀로 운행거리 파일을 열고 fn(wb, ComSheet) 를 실행한 뒤 파일을 닫는다.
    holder 가 있으면 그 엑셀을 재사용하고(끝나도 종료하지 않음), 없으면 이번 한 번만 엑셀을 띄웠다가 종료한다."""
    if not os.path.exists(path):
        raise FillupError(f"운행거리 파일을 찾을 수 없습니다: {path}")
    own = holder is None
    if own:
        holder = ExcelHolder()
    try:
        app = holder.app
        full = os.path.normcase(os.path.abspath(path))
        for i in range(1, int(app.Workbooks.Count) + 1):               # 이미 엑셀에서 열려 있으면 닫아 버리지 않도록 중단
            try:
                if os.path.normcase(os.path.abspath(app.Workbooks(i).FullName)) == full:
                    raise FillupError("이 운행거리 파일이 엑셀에서 열려 있습니다. 엑셀에서 닫은 뒤 다시 시도하세요.")
            except FillupError:
                raise
            except Exception:
                continue
        wb = app.Workbooks.Open(os.path.abspath(path), UpdateLinks=0, ReadOnly=bool(read_only))
        try:
            if not read_only and wb.ReadOnly:
                raise FillupError("운행거리 파일이 읽기 전용으로만 열렸습니다. (다른 곳에서 열려 있거나 읽기 전용 파일일 수 있습니다)")
            return fn(wb, ComSheet(wb.Worksheets(1)))                 # engine.parse_mileage_data 처럼 첫 번째 시트
        finally:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
    except FillupError:
        raise
    except Exception:
        if not own:
            holder.close()                                             # 엑셀이 이상해졌을 수 있으니 재사용하던 엑셀을 버리고 다음에 새로 띄운다
        raise
    finally:
        if own:
            holder.close()


def preview(path, car, d, odo, holder=None):
    """파일을 바꾸지 않고 기록 계획만 세워 돌려준다. 엑셀을 띄우지 않고 파일에서 바로 읽는다(빠름). 읽지 못하면 엑셀로 읽는다."""
    if not os.path.exists(path):
        raise FillupError(f"운행거리 파일을 찾을 수 없습니다: {path}")
    try:
        grid = read_grid(path)
    except Exception:
        grid = None
    if grid is not None:
        return make_plan(grid, car, d, odo)
    return _run_in_excel(path, True, lambda wb, ws: make_plan(ws.grid(), car, d, odo), holder)


def record(path, car, d, odo, expected=None, holder=None):
    """백업 -> 엑셀로 열어 계획 다시 세움 -> 쓰기 -> 저장 -> (파일을 닫은 뒤) 저장된 파일을 읽어 값 확인.
    (plan, 백업 경로) 를 돌려준다. holder(ExcelHolder)를 주면 그 엑셀을 재사용해 더 빠르다.
    expected(미리 보여 준 계획)와 위치·동작이 달라졌으면(그 사이 파일이 바뀜) 쓰지 않고 FillupError."""
    backup = make_backup(path)

    def work(wb, ws):
        plan = make_plan(ws.grid(), car, d, odo)
        if plan['errors']:
            raise FillupError("\n".join(plan['errors']))
        if expected is not None and (plan['action'], plan['row'], plan['odo_col'], plan['dist_action'], bool(plan['next_fix'])) != \
                (expected['action'], expected['row'], expected['odo_col'], expected['dist_action'], bool(expected['next_fix'])):
            raise FillupError("확인한 뒤 엑셀 파일 내용이 바뀌었습니다. 처음부터 다시 시도하세요.")
        if plan['action'] != 'same':
            apply_plan(ws, plan)
            wb.Save()
        return plan
    plan = _run_in_excel(path, False, work, holder)
    if plan['action'] != 'same':                                       # 저장된 파일에서 날짜·ODO·운행거리가 실제로 들어갔는지 확인 (메모리가 아닌 파일 기준)
        try:
            bad = _check_written(_FileSheet(path), plan)
        except Exception:
            bad = _run_in_excel(path, True, lambda wb, ws: _check_written(ws, plan), holder)
        if bad:
            raise FillupError(f"기록 후 확인에 실패했습니다: {bad}\n백업 파일: {backup}")
    return plan, backup
