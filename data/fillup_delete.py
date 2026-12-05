# -*- coding: utf-8 -*-
"""fillup_delete.py - [주유 기록] 창의 [기록 삭제]: 운행거리 엑셀에 기록한 한 날짜의 ODO 를 지운다 (삭제 계획 세우기 + 엑셀 쓰기)

[역할] - make_delete_plan   : 엑셀 칸 값(격자)을 보고 "어느 칸을 비울지"를 정한다. (엑셀 없이 시험할 수 있는 순수 계산)
                              고른 차량·날짜의 ODO 칸을 비우고, 그 줄의 운행거리 칸은 이 프로그램이 계산해 쓴 값 그대로일 때만 비운다.
                              다음 기록의 운행거리(= 다음 ODO - 이 ODO)는 이 프로그램이 쓴 값 그대로일 때만 (다음 ODO - 이전 ODO)로 고친다. (이전 기록이 없으면 비움)
                              칸 내용이 다르면 건드리지 않고 알려 준다.
       - delete_text         : 확인 창에 보여 줄 삭제 내용
       - preview_delete      : 계획만 세운다 (파일은 바뀌지 않음)
       - record_delete       : 삭제 직전 파일을 백업하고, 엑셀(COM)로 열어 계획대로 비우고 저장한 뒤, 저장된 파일을 다시 읽어 확인한다
[안전장치] 확인 창 / 삭제 직전 백업(fillup_io.make_backup, 기록할 때와 같은 폴더·개수) / 숫자가 아닌 칸·이 프로그램이 쓰지 않은 운행거리 칸은 그대로 둠 /
          확인한 뒤 파일이 바뀌었으면 중단 / 저장 후 파일을 다시 읽어 확인
[이 파일을 고치는 경우] 삭제 규칙, 삭제 확인 문구를 바꿀 때. 기록(쓰기) 규칙은 fillup_io.py, 화면은 ui_fillup.py.
[불러다 쓰는 파일] ui_fillup.py
[이 파일이 부르는 파일] fillup_io.py, settings.py
"""
import os
import settings
import fillup_io
from fillup_io import (FillupError, col_letter, cell_to_date, cell_to_number, cell_to_text, _fmt_km, _is_blank,
                       _dist_matches, _dist_value)


def _at(grid, r, c):
    return grid[r - 1][c - 1] if 1 <= r <= len(grid) and 1 <= c <= len(grid[r - 1]) else None


def make_delete_plan(grid, car, d):
    """grid[r-1][c-1] = 엑셀 r행 c열 값. car=차량번호 글자, d=date.
    반환 plan(dict): car, date, odo_col, row, old_odo(지울 ODO), prev/next((date, odo, row) 또는 None),
                    dist_col(운행거리 열 또는 None) / dist_action('clear'|'skip'|None) / old_dist(지울 운행거리 칸 내용),
                    next_fix({'row','value'(None 이면 비움),'old'}: 다음 기록의 운행거리를 고칠 때), row_empty(비운 뒤 이 줄에 날짜만 남는가),
                    notes(참고) / warnings(확인이 필요한 주의) / errors(있으면 삭제 불가)"""
    S = settings
    plan = {'car': car, 'date': d, 'odo_col': None, 'row': None, 'old_odo': None, 'prev': None, 'next': None,
            'dist_col': None, 'dist_action': None, 'old_dist': None, 'next_fix': None, 'row_empty': False,
            'notes': [], 'warnings': [], 'errors': []}
    nrows = len(grid)
    ncols = max((len(r) for r in grid), default=0)

    c = S.MILEAGE_FIRST_CAR_COL
    while c + 1 <= ncols:                                          # fillup_io.make_plan 과 같은 규칙으로 차량 열을 찾는다
        if cell_to_text(_at(grid, S.MILEAGE_CAR_ROW, c)) == car:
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
        else:
            plan['notes'].append("운행거리 칸 위치 설정이 올바르지 않아 운행거리 칸은 건드리지 않습니다.")

    date_rows = [(r, cell_to_date(_at(grid, r, dc))) for r in range(first, nrows + 1)]
    date_rows = [(r, dt) for r, dt in date_rows if dt is not None]
    recs = [(dt, cell_to_number(_at(grid, r, oc)), r) for r, dt in date_rows]
    recs = [x for x in recs if x[1] is not None]                   # 이 차량의 (날짜, ODO, 행)

    same = next((r for r, dt in date_rows if dt == d), None)
    if same is None:
        plan['errors'].append(f"운행거리 엑셀에 {d} 날짜 줄이 없습니다.")
        return plan
    raw = _at(grid, same, oc)
    if _is_blank(raw):
        plan['errors'].append(f"{d} 줄({same}행)의 이 차량 칸({col_letter(oc)}{same})이 비어 있어 지울 기록이 없습니다.")
        return plan
    if cell_to_number(raw) is None:
        plan['errors'].append(f"{col_letter(oc)}{same} 칸의 내용 '{raw}' 은(는) 숫자가 아니라 ODO 기록으로 보지 않습니다. 지우지 않습니다.")
        return plan
    plan['row'] = same
    plan['old_odo'] = cell_to_number(raw)

    before = [x for x in recs if x[0] < d]
    after = [x for x in recs if x[0] > d]
    prev = max(before, key=lambda x: x[0]) if before else None
    nxt = min(after, key=lambda x: x[0]) if after else None
    plan['prev'], plan['next'] = prev, nxt
    prev_odo = prev[1] if prev else None

    dcol = plan['dist_col']
    if dcol:
        rawd = _at(grid, same, dcol)
        old_dist = (plan['old_odo'] - prev_odo) if prev_odo is not None else None       # 이 프로그램이 계산해 썼을 운행거리
        if _is_blank(rawd):
            plan['dist_action'] = None
        elif _dist_matches(rawd, old_dist):
            plan['dist_action'], plan['old_dist'] = 'clear', rawd
        else:
            plan['dist_action'] = 'skip'
            plan['notes'].append(f"{col_letter(dcol)}{same} 칸에 '{rawd}' 가 있어 그대로 둡니다. (이 프로그램이 쓴 운행거리가 아님)")
        if nxt:                                                    # 다음 기록의 운행거리(= 다음 ODO - 이 ODO)는 이전 기록 기준으로 바뀐다
            nrow = nxt[2]
            raw_n = _at(grid, nrow, dcol)
            old_next = nxt[1] - plan['old_odo']
            if _dist_matches(raw_n, old_next):
                new = (nxt[1] - prev_odo) if prev_odo is not None else None
                if new is not None and new <= 0:
                    plan['notes'].append(f"다음 기록({nxt[0]})의 운행거리 칸({col_letter(dcol)}{nrow})은 이전 기록과의 차이가 0 이하여서 그대로 둡니다.")
                else:
                    plan['next_fix'] = {'row': nrow, 'value': new, 'old': raw_n}
            elif not _is_blank(raw_n):
                plan['notes'].append(f"다음 기록({nxt[0]})의 운행거리 칸({col_letter(dcol)}{nrow})은 내용이 달라 그대로 둡니다.")

    empty = True                                                   # 비운 뒤 이 줄에 날짜만 남는지 (다른 칸에 내용이 있으면 줄은 지우지 않는다)
    for cc in range(1, ncols + 1):
        if cc in (dc, oc) or (cc == dcol and plan['dist_action'] == 'clear'):
            continue
        if not _is_blank(_at(grid, same, cc)):
            empty = False
            break
    plan['row_empty'] = empty

    if nxt:
        plan['warnings'].append(f"{d} 기록을 지우면 {prev[0] if prev else '처음'} ~ {nxt[0]} 주유 구간이 하나로 합쳐집니다. (이미 처리한 구간이면 다시 계산이 필요할 수 있습니다)")
    return plan


def delete_text(plan, delete_row=False):
    """확인 창에 보여 줄 삭제 내용 (delete_row: 날짜만 남는 줄도 함께 지울 때 True)"""
    oc = col_letter(plan['odo_col'])
    lines = [f"차량번호: {plan['car']}", f"날짜: {plan['date']}",
             f"지울 ODO: {_fmt_km(plan['old_odo'])} km  ({plan['row']}행 {oc}열)"]
    if plan['dist_action'] == 'clear':
        lines.append(f"운행거리 칸 비움: {col_letter(plan['dist_col'])}{plan['row']} ({plan['old_dist']})")
    elif plan['dist_action'] == 'skip':
        lines.append("운행거리 칸: 그대로 둠 (이 프로그램이 쓴 값이 아님)")
    if plan['prev']:
        lines.append(f"이전 기록: {plan['prev'][0]}  {_fmt_km(plan['prev'][1])} km")
    if plan['next']:
        lines.append(f"다음 기록: {plan['next'][0]}  {_fmt_km(plan['next'][1])} km")
    nf = plan['next_fix']
    if nf:
        what = "비움" if nf['value'] is None else f"{_fmt_km(nf['value'])} km 로 고침"
        lines.append(f"다음 기록의 운행거리 {what} ({col_letter(plan['dist_col'])}{nf['row']} 칸)")
    if plan['row_empty']:
        lines.append("이 줄은 ODO 를 지우면 날짜만 남습니다." + (" (줄도 함께 삭제)" if delete_row else ""))
    for n in plan['notes']:
        lines.append("참고: " + n)
    return "\n".join(lines)


def _key(plan):
    nf = plan['next_fix']
    return (plan['row'], plan['odo_col'], plan['old_odo'], plan['dist_action'], (nf['row'], nf['value']) if nf else None, plan['row_empty'])


def apply_delete_plan(ws, plan, delete_row=False):
    """계획대로 시트의 칸을 비운다. ws 는 set_value/clear_value/delete_row 를 가진 시트. 줄을 지웠으면 True.
    줄 삭제는 맨 마지막에 한다 (그 아래 줄 번호가 바뀌므로)."""
    r, oc, dcol = plan['row'], plan['odo_col'], plan['dist_col']
    ws.clear_value(r, oc)
    if plan['dist_action'] == 'clear':
        ws.clear_value(r, dcol)
    nf = plan['next_fix']
    if nf:
        if nf['value'] is None:
            ws.clear_value(nf['row'], dcol)
        else:
            ws.set_value(nf['row'], dcol, _dist_value(nf['value']))
    if delete_row and plan['row_empty']:
        ws.delete_row(r)
        return True
    return False


def check_deleted(grid, plan, row_deleted):
    """지운 뒤 다시 읽어 확인. 맞으면 None, 틀리면 문구"""
    r, oc, dc, dcol = plan['row'], plan['odo_col'], settings.MILEAGE_DATE_COL, plan['dist_col']
    if row_deleted:
        if cell_to_date(_at(grid, r, dc)) == plan['date']:
            return f"삭제한 줄({r}행)이 아직 남아 있습니다."
    else:
        v = _at(grid, r, oc)
        if not _is_blank(v):
            return f"{r}행 {col_letter(oc)}열을 다시 읽으니 {v!r} 입니다. (비워야 합니다)"
        if plan['dist_action'] == 'clear' and not _is_blank(_at(grid, r, dcol)):
            return f"{r}행 {col_letter(dcol)}열(운행거리)을 다시 읽으니 {_at(grid, r, dcol)!r} 입니다. (비워야 합니다)"
    nf = plan['next_fix']
    if nf:
        nrow = nf['row'] - 1 if row_deleted and nf['row'] > r else nf['row']
        got = _at(grid, nrow, dcol)
        if nf['value'] is None:
            if not _is_blank(got):
                return f"다음 기록의 운행거리 칸을 다시 읽으니 {got!r} 입니다. (비워야 합니다)"
        elif not _dist_matches(got, nf['value']):
            return f"다음 기록의 운행거리 칸을 다시 읽으니 {got!r} 입니다. (고치려던 값 {nf['value']})"
    return None


class _DelSheet:
    """fillup_io.ComSheet 에 칸 비우기·줄 삭제를 더한 시트 (엑셀 COM)"""

    def __init__(self, ws):
        self.ws = ws

    def grid(self):
        return self.ws.grid()

    def set_value(self, r, c, v):
        self.ws.set_value(r, c, v)

    def clear_value(self, r, c):
        self.ws.ws.Cells(r, c).ClearContents()                     # 값만 비운다 (칸 서식은 그대로)

    def delete_row(self, r):
        self.ws.ws.Rows(r).Delete()


def preview_delete(path, car, d, holder=None):
    """파일을 바꾸지 않고 삭제 계획만 세워 돌려준다. 엑셀을 띄우지 않고 파일에서 바로 읽는다(빠름). 읽지 못하면 엑셀로 읽는다."""
    if not os.path.exists(path):
        raise FillupError(f"운행거리 파일을 찾을 수 없습니다: {path}")
    try:
        grid = fillup_io.read_grid(path)
    except Exception:
        grid = None
    if grid is not None:
        return make_delete_plan(grid, car, d)
    return fillup_io._run_in_excel(path, True, lambda wb, ws: make_delete_plan(ws.grid(), car, d), holder)


def record_delete(path, car, d, expected=None, delete_row=False, holder=None):
    """백업 -> 엑셀로 열어 계획 다시 세움 -> 비우기 -> 저장 -> (파일을 닫은 뒤) 저장된 파일을 읽어 확인.
    (plan, 백업 경로, 줄을 지웠는가) 를 돌려준다. expected(미리 보여 준 계획)와 달라졌으면(그 사이 파일이 바뀜) 쓰지 않고 FillupError."""
    backup = fillup_io.make_backup(path)
    done = {}

    def work(wb, ws):
        plan = make_delete_plan(ws.grid(), car, d)
        if plan['errors']:
            raise FillupError("\n".join(plan['errors']))
        if expected is not None and _key(plan) != _key(expected):
            raise FillupError("확인한 뒤 엑셀 파일 내용이 바뀌었습니다. 처음부터 다시 시도하세요.")
        done['row_deleted'] = apply_delete_plan(_DelSheet(ws), plan, delete_row)
        wb.Save()
        return plan
    plan = fillup_io._run_in_excel(path, False, work, holder)
    try:
        bad = check_deleted(fillup_io._FileSheet(path).grid(), plan, done['row_deleted'])
    except Exception:
        bad = fillup_io._run_in_excel(path, True, lambda wb, ws: check_deleted(ws.grid(), plan, done['row_deleted']), holder)
    if bad:
        raise FillupError(f"삭제 후 확인에 실패했습니다: {bad}\n백업 파일: {backup}")
    return plan, backup, done['row_deleted']
