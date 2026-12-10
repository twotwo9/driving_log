# -*- coding: utf-8 -*-
"""pin_period.py - 운행거리 고정값을 "구간 단위"로 한꺼번에 입력하기 위한 계산 (화면 없음)

[역할] - find_period      : 차량 기록에서 날짜가 속한 주유 구간(시작 주유일 이상 ~ 다음 주유일 미만)을 찾는다.
       - period_log_dates : 그 구간에 일지(.xlsx)가 있는 날짜와 파일 경로를 모은다.
       - read_day_info    : 일지 한 장에서 '현재 운행거리(금일누계)'와 '목적지 목록'을 읽는다. (엑셀 없이 openpyxl 로, 읽기 전용)
       - read_day_km      : 위에서 운행거리만 (호환용)
       - check_pins       : 구간에서 입력한 고정값들이 구간 총거리와 맞는지 검사한다.
       - split_period_key / last_periods_from_log : 처리 로그의 구간 키('시작_to_끝')를 풀고, 차량별 마지막 처리 구간을 구한다.
[규칙] 엔진(engine.py)과 같다: 시작 주유일은 포함, 다음 주유일은 제외. 고정하지 않은 날은 남은 거리를 자동으로 나눠 가진다.
       목적지는 엔진과 같은 방식으로 읽는다: settings.CELL_MAPPING['목적지_열'] 셀부터 아래로 빈 칸 전까지(최대 100행). 한 칸 = 목적지 1개.
[이 파일을 고치는 경우] 구간을 찾는 기준, 일지에서 읽는 칸, 합계 검사 방식을 바꿀 때.
[불러다 쓰는 파일] ui_pin.py
[이 파일이 부르는 파일] settings.py (engine.py 는 필요할 때만 불러옴)
"""
import json
import re
import settings


def find_period(records, date):
    """records: [{'date','odo',...}, ...] (날짜순). date(YYYY-MM-DD) 가 속한 구간의 (시작 기록, 끝 기록). 없으면 None.
    주유일 당일은 '다음 구간'에 속한다. (마지막 주유일 이후 / 첫 기록 이전은 어느 구간에도 속하지 않음)"""
    for j in range(1, len(records)):
        if records[j - 1]['date'] <= date < records[j]['date']:
            return records[j - 1], records[j]
    return None


def period_distance(prev, curr):
    return int(round(curr['odo'] - prev['odo']))


def period_log_dates(car_no, start, end, collect=None, find_folder=None):
    """구간(start 이상 end 미만)에 일지 파일이 있는 날짜 -> 파일 경로 (날짜순 dict).
    차량 일지 폴더가 없으면 LookupError. (collect / find_folder 는 시험용으로 바꿔 끼울 수 있다)"""
    if collect is None or find_folder is None:
        import engine
        collect = collect or engine.collect_log_files
        find_folder = find_folder or engine.find_car_folder
    folder = find_folder(car_no)
    if not folder:
        raise LookupError(f"'{settings.TARGET_BASE_DIR}' 아래에서 {car_no} 차량 일지 폴더를 찾지 못했습니다.")
    found = {}
    for it in collect(folder, car_no, start[:4]):
        if start <= it['date'] < end and it.get('page', 0) == 0:       # 같은 날짜 일지가 여러 장이면 거리·연비가 기록되는 첫 장만
            found.setdefault(it['date'], it['path'])
    return dict(sorted(found.items()))


def _col_row(coord):
    m = re.match(r"([A-Z]+)(\d+)$", str(coord).strip(), re.I)
    if not m:
        raise ValueError(f"셀 주소 형식 오류: {coord}")
    return m.group(1).upper(), int(m.group(2))


def read_day_info(path):
    """일지 한 장에서 (현재 운행거리, 목적지 목록)을 읽는다.
    운행거리: settings.CELL_MAPPING['금일누계'] 칸의 값 (정수면 정수, 아니면 소수 첫째 자리). 없으면 None.
    목적지: settings.CELL_MAPPING['목적지_열'] 셀부터 빈 칸 전까지 [문자열, ...] (최대 100행).
    파일을 못 열면 (None, [])."""
    try:
        import openpyxl
        from openpyxl.utils import column_index_from_string
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.active
            v = ws[settings.CELL_MAPPING['금일누계']].value
            col, row = _col_row(settings.CELL_MAPPING['목적지_열'])
            dests = []
            ci = column_index_from_string(col)
            for (cell,) in ws.iter_rows(min_row=row, max_row=100, min_col=ci, max_col=ci, values_only=True):
                if cell is None or str(cell).strip() == '':
                    break
                dests.append(str(cell).strip())
        finally:
            wb.close()
        km = None
        if not (isinstance(v, bool) or v is None or str(v).strip() == ''):
            try:
                f = float(v)
                km = int(f) if f == int(f) else round(f, 1)
            except (TypeError, ValueError):
                km = None
        return km, dests
    except Exception:
        return None, []


def read_day_km(path):
    """일지 한 장의 현재 운행거리(금일누계). 읽지 못하면 None."""
    return read_day_info(path)[0]


def check_pins(period_dist, days, pins):
    """구간 총거리(period_dist), 구간의 일지 날짜들(days), 입력한 고정값 {날짜: km}(pins) 를 검사한다.
    반환: {'sum','remain','free','errors'}  - errors 가 비어 있어야 엔진이 이 값으로 계산할 수 있다.
      sum    : 고정값 합계 (일지가 없는 날짜의 값은 엔진이 버리므로 제외)
      remain : 구간 총거리 - 합계 (고정하지 않은 날 free 일에 자동으로 나눠 가짐)
      free   : 고정하지 않은 일지 날짜 수"""
    valid = {d: v for d, v in pins.items() if d in days}
    s = sum(valid.values())
    free = [d for d in days if d not in valid]
    remain = period_dist - s
    errors = []
    if remain < 0:
        errors.append(f"고정값 합계({s}km)가 구간 총거리({period_dist}km)보다 큽니다.")
    elif valid and not free and remain != 0:
        errors.append(f"구간의 모든 날을 고정했는데 합계({s}km)가 구간 총거리({period_dist}km)와 다릅니다. "
                      f"합계를 맞추거나 한 날 이상은 비워 두세요.")
    return {'sum': s, 'remain': remain, 'free': len(free), 'errors': errors}


def split_period_key(key):
    """처리 로그의 구간 키 '2026-10-08_to_2026-10-15' -> ('2026-10-08', '2026-10-15'). 형식이 다르면 None"""
    m = re.fullmatch(r"(\d{4}-\d{2}-\d{2})_to_(\d{4}-\d{2}-\d{2})", str(key).strip())
    return (m.group(1), m.group(2)) if m else None


def last_periods_from_log(log_path):
    """마지막 처리 기록 파일이 아직 없을 때의 대용: 처리 로그(.json)에서 차량마다 가장 최근에 처리한 구간 1개씩.
    [(차량, 시작일, 끝일), ...] (차량순). 파일이 없거나 깨졌으면 []"""
    try:
        with open(log_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        out = []
        for car, keys in data.items():
            parsed = [p for p in (split_period_key(k) for k in (keys or [])) if p]
            if parsed:
                s, e = max(parsed)
                out.append((str(car), s, e))
        return sorted(out)
    except (OSError, ValueError, TypeError, AttributeError):
        return []
