# -*- coding: utf-8 -*-
"""specs.py - 설정 항목 표와 값 변환 (화면·엑셀 없이 쓰는 순수 코드)

[역할] - SETTING_SPECS : 첫 화면(실행 설정 창)에 나오는 항목 표 (이름, 화면에 보일 문구, 종류)
       - UI_SPECS      : 화면 설정 창에 나오는 항목 표
       - 값 <-> 글자 변환 (예: True <-> '예'),  날짜 글자 해석 (예: '10월 14일' -> '2026-10-14')
[이 파일을 고치는 경우] 설정 항목을 추가/삭제하거나 화면에 보이는 문구, 선택 목록을 바꿀 때.
[불러다 쓰는 파일] storage.py, 화면 파일들(ui_*.py)
[이 파일이 부르는 파일] settings.py 만 (다른 파일을 부르지 않는다)
"""
import re
from datetime import datetime
import settings


# ================================================================
# 14-1. 실행 설정 창 (콤보박스) - 기본값은 이 파일 상단에 적힌 설정값
# ================================================================
SETTING_SPECS = [
    ('DRY_RUN',                '미리보기(DRY_RUN)',          'bool'),
    ('BASE_SEED',              '난수 시드(BASE_SEED, 비우면 매번 다름)', 'seed'),
    ('ONLY_CARS',              '처리 차량(ONLY_CARS)',          'cars'),
    ('FORCE_PERIOD_DATE',      '└ 실행구간 날짜 설정  (차량은 1대만 선택)', 'date'),
    ('REPROCESS_LAST_PERIOD',  '날짜 마지막 구간 갱신', 'check'),
    ('STRICT_CAP',             '상한 초과 시 실패(STRICT_CAP)', 'bool'),
    ('SURPLUS_SCOPE',          '잉여 분산 범위(SURPLUS_SCOPE)', ('choice', ['ALL_DAYS', 'POOL_ONLY'])),
    ('SUCTION_KEEP_FIXED',     '흡입준설 고정 유지',             'bool'),
    ('SUCTION_EXTRA_KM',       '흡입준설 추가거리(km)',          'int'),
    ('WARN_KM_PER_LOG',        '일지당 평균거리 경고(km)',       'int'),
    ('WARN_LOG_DAYS_THRESHOLD', '일지 수 경고 기준(일 이하)',     'int'),
    ('MAX_INFLATION_RATIO',    '3개 이상 날 최대 배율(비우면 무제한)', 'float_or_none'),
    ('STANDARD_MAX_COUNT_PER_DAY', '하루 합산 목적지 최대 개수',  'int'),
    ('FLEX_JITTER_KM',         "[흡입차량] 일지 '~' 날짜 흔들기 폭(km)",    'int'),
    ('FLEX_MIN_KM',            "[흡입차량] 일지 '~' 날짜 최소거리(km)",     'int'),
    ('BITJIKIMI_BASE_COUNT',   '[덤프] 빗물받이 지킴이 기준 조 갯수',            'int'),
    ('BITJIKIMI_BASE_DISTANCE', '[덤프] 잔토수거 기준 거리(km)',        'int'),
    ('BITJIKIMI_JITTER_KM',    '[덤프] 잔토수거 흔들기 폭(km)',         'int'),
    ('EXCEL_SAFETY_CHECK',     '실행 전 엑셀 창이 열려 있는지 감지 (미리보기는 제외)', 'footer_check'),   # 표 밖: "이 설정값을 다음에도 계속 사용" 체크 바로 위
]


_SETTING_DEFAULTS = {}         # 코드 상단의 원래 설정값(처음 한 번만 저장) -> [뒤로가기]로 돌아와도 "기본값"은 그대로


# =====================================================================
# 14-4. 화면 설정 (옵션 창): 창 크기·위치·표시 방식·현황 창 색상을 풀다운 메뉴로 설정
#       코드 상단의 값은 "기본값"이고, 여기서 바꾼 값은 '차량운행일지_경로설정.json' 의 '_ui' 에 저장된다.
# =====================================================================
_COLOR_PRESETS = [('검정', '#000000'), ('짙은 회색', '#202020'), ('회색', '#808080'), ('밝은 회색', '#C8C8C8'),
                  ('연한 회색', '#E6E6E6'), ('흰색', '#FFFFFF'), ('빨강', '#FF6B6B'), ('주황', '#FF9F43'),
                  ('노랑', '#FFE600'), ('연두', '#7EE787'), ('초록', '#3FB950'), ('하늘', '#8CCBFF'),
                  ('파랑', '#3EA6FF'), ('보라', '#B48EFF'), ('분홍', '#FF8FD0')]


_YES_NO = [('예', True), ('아니오', False)]


_PX_W = [0, 400, 480, 500, 560, 640, 720, 800, 900, 1000, 1100, 1200, 1400]


_PX_H = [0, 450, 600, 700, 780, 850, 870, 900, 950, 1000, 1050]


_PIN_PX_W = [0, 900, 1000, 1100, 1200, 1300, 1400, 1600]       # 구간 조회 화면 가로 보기 목록


_PIN_PX_H = [0, 500, 600, 700, 800, 900, 1000]               # 구간 조회 화면 세로 보기 목록


_PIN_KM_LIST = [0, 30, 40, 50, 60, 70, 80, 90, 100]          # 구간 조회 화면 '현재 운행거리' 색 기준값 보기 목록


# ---- 메인 화면 단추 색상 ----
# 메인 화면(첫 화면)의 모든 단추를 단추 이름(글자) 기준으로 색칠한다. 값은 settings.BUTTON_COLORS = {단추 이름: {'bg': 배경색, 'fg': 글자색}} (코드 상단에 없으면 여기서 만든다).
# 기본값(#F0F0F0 / #000000)은 Windows 기본 단추 색과 같아서, 기본값 그대로인 단추는 아무것도 바꾸지 않는다. 설정은 화면 설정 창의 '단추 색상' 메뉴에서 바꾼다.
MAIN_BUTTONS = ['계산 실행', '구간 조회로 입력', '운행거리 고정', '화면 설정', '기본값 복원', '경로 입력', '주유 기록', '일지 작성', '프로그램 종료', '차량 선택 ▼']
BTN_RENAMED = {'주유기록': '주유 기록', '일지작성': '일지 작성'}          # 단추 이름을 바꾼 것: 예전 이름으로 저장해 둔 색은 새 이름으로 옮겨 읽는다 (storage._init_saved_ui)
BTN_DEFAULT_BG, BTN_DEFAULT_FG = '#F0F0F0', '#000000'
if not isinstance(getattr(settings, 'BUTTON_COLORS', None), dict):
    settings.BUTTON_COLORS = {}
for _b in MAIN_BUTTONS:
    settings.BUTTON_COLORS.setdefault(_b, {})
    settings.BUTTON_COLORS[_b].setdefault('bg', BTN_DEFAULT_BG)
    settings.BUTTON_COLORS[_b].setdefault('fg', BTN_DEFAULT_FG)

# 메인 화면 표의 컬럼명 줄('항목 / 설정값 / 기본값') 배경색. settings.py 에 MAIN_HEAD_BG 를 적어 두면 그 값이 기본값이 되고, 없으면 아래 값을 쓴다.
# 화면 설정 창의 '메인 화면' 메뉴에서 바꾼다.
if not isinstance(getattr(settings, 'MAIN_HEAD_BG', None), str):
    settings.MAIN_HEAD_BG = '#C1E3FF'


# (키, 화면에 보일 이름, 종류, 탭)  종류: ('px', 보기목록) / ('float', 보기목록, 최소, 최대) / ('map', [(이름, 값)...]) / ('color',) / ('fontsize', 보기목록)
UI_SPECS = [
    ('MAIN_WINDOW_WIDTH',         '가로 크기 (px, 0=자동)',            ('px', _PX_W), '메인 화면'),
    ('MAIN_WINDOW_HEIGHT',        '세로 크기 (px, 0=자동)',            ('px', _PX_H), '메인 화면'),
    ('MAIN_WINDOW_RESIZABLE',     '창 크기 조절',                       ('map', [('고정 (조절 불가)', False), ('조절 가능', True)]), '메인 화면'),
    ('FONT_FOLLOW_WINDOW_SIZE',   '화면에 맞게 글자 비율 조정',            ('map', _YES_NO), '메인 화면'),     # 아래 UI_INLINE: '창 크기 조절' 줄 오른쪽에 체크로 표시
    ('CENTER_MAIN_WINDOW',        '모니터 좌우 중앙에 열기',            ('map', _YES_NO), '메인 화면'),
    ('MAIN_ALWAYS_ON_TOP',        '모든 창 항상 맨 위에 표시',          ('map', _YES_NO), '메인 화면'),     # UI_INLINE: '모니터 좌우 중앙에 열기' 줄 오른쪽에 체크로 표시
    ('FIT_CONTENT_TO_WINDOW',     '내용을 창 크기에 맞게 조정',           ('map', _YES_NO), '메인 화면'),
    ('FIT_FONT_SCALE_RANGE[0]',   '글자 크기 최소 배율',                ('float', [0.6, 0.7, 0.75, 0.8, 0.9, 1.0], 0.4, 1.0), '메인 화면'),
    ('FIT_FONT_SCALE_RANGE[1]',   '글자 크기 최대 배율',                ('float', [1.0, 1.2, 1.5, 1.8, 2.0], 1.0, 3.0), '메인 화면'),
    ('WINDOW_MIN_LIMIT[0]',       '설정 가능한 최소 가로 (px)',         ('px', [300, 360, 400, 480, 560, 640, 670, 720]), '메인 화면'),
    ('WINDOW_MIN_LIMIT[1]',       '설정 가능한 최소 세로 (px)',         ('px', [300, 360, 420, 450, 480, 540, 600]), '메인 화면'),
    ('SMOOTH_WINDOW_OPEN',        '창을 부드럽게 나타내기',             ('map', _YES_NO), '메인 화면'),
    ('MAIN_HEAD_BG',              '컬럼명 줄 배경색 (항목·설정값·기본값)', ('color',), '메인 화면'),


    ('LOG_BG',                    '배경색',                             ('color',), '색상·글자'),
    ('LOG_FG',                    '기본 글자색',                        ('color',), '색상·글자'),
    ('TAG:err',                   '[오류] 줄 글자색',                   ('color',), '색상·글자'),
    ('TAG:warn',                  '[경고] 줄 글자색',                   ('color',), '색상·글자'),
    ('TAG:info',                  '[안내] 줄 글자색',                   ('color',), '색상·글자'),
    ('TAG:ok',                    '성공·업데이트 완료 줄 글자색',       ('color',), '색상·글자'),
    ('TAG:car',                   '현황 창 차량 작업 진입 줄 글자색',         ('color',), '색상·글자'),
    ('TAG_CAR_FONT_SIZE',         '현황 창 작업 진입 줄 글자 크기',      ('fontsize', [10, 11, 12, 13, 14, 15, 16, 18, 20, 22, 24]), '색상·글자'),
    ('TAG:nodate',                '[날짜미인식] 줄 글자색',             ('color',), '색상·글자'),


    ('LOG_WINDOW_WIDTH',          '가로 크기 (px, 0=메인 화면과 같게)',   ('px', _PX_W), '현황 화면'),
    ('LOG_WINDOW_HEIGHT',         '세로 크기 (px, 0=메인 화면과 같게)',   ('px', _PX_H), '현황 화면'),
    ('LOG_WINDOW_MIN_SIZE[0]',    '최소 가로 (px)',                     ('px', [600, 800, 900, 1000, 1100, 1200]), '현황 화면'),
    ('LOG_WINDOW_MIN_SIZE[1]',    '최소 세로 (px)',                     ('px', [400, 600, 700, 800, 900, 1000]), '현황 화면'),
    ('LOG_WINDOW_RESIZABLE',      '창 크기 조절',                       ('map', [('조절 가능', True), ('고정 (조절 불가)', False)]), '현황 화면'),
    ('CENTER_LOG_WINDOW',         '크기를 따로 정했을 때 메인 화면 좌우 중앙에 맞추기', ('map', _YES_NO), '현황 화면'),


    # ---- "구간 조회로 고정값 입력" 창 (창 오른쪽 위 [설정] 단추에서 이 메뉴가 바로 열린다) ----
    ('PIN_WINDOW_WIDTH',          '가로 크기 (px, 0=자동)',             ('px', _PIN_PX_W), '구간 조회 화면'),
    ('PIN_WINDOW_HEIGHT',         '세로 크기 (px, 0=자동)',             ('px', _PIN_PX_H), '구간 조회 화면'),
    ('PIN_HEAD_BG',               '컬럼명 줄 배경색',                   ('color',), '구간 조회 화면'),
    ('PIN_HEAD_FG',               '컬럼명 줄 글자색',                   ('color',), '구간 조회 화면'),
    ('PIN_CAR_BG',                '차량 구분 띠 배경색 1 (차량번호 구분 색상)', ('color',), '구간 조회 화면'),
    ('PIN_CAR_BG2',               '차량 구분 띠 배경색 2 (차량이 바뀔 때 번갈아)', ('color',), '구간 조회 화면'),
    ('PIN_CAR_FG',                '차량 구분 띠 글자색',                ('color',), '구간 조회 화면'),
    ('PIN_CARNO_BG',              '줄마다 차량번호 칸 배경색 1',          ('color',), '구간 조회 화면'),
    ('PIN_CARNO_BG2',             '줄마다 차량번호 칸 배경색 2 (번갈아)', ('color',), '구간 조회 화면'),
    ('PIN_PERIOD_BG',             '구간 줄 배경색',                     ('color',), '구간 조회 화면'),
    ('PIN_PERIOD_FG',             '구간 줄 글자색',                     ('color',), '구간 조회 화면'),
    ('PIN_RO_BG',                 '읽기 전용 칸 배경색',                ('color',), '구간 조회 화면'),
    ('PIN_RO_FG',                 '읽기 전용 칸 글자색',                ('color',), '구간 조회 화면'),

    
    # 현재 운행거리(km) 칸 색: 값이 기준값 이상이면 그 단계의 색 (기준값 0 = 사용 안 함, 글자색은 자동)  -> 위쪽 항목들과 구분선으로 나뉜다 (UI_SEPARATORS)
    ('PIN_KM_T1',                 '현재 운행거리 1단계 기준 (km 이상, 0=사용 안 함)', ('px', _PIN_KM_LIST), '구간 조회 화면'),
    ('PIN_KM_C1',                 '현재 운행거리 1단계 배경색 (엷은 초록)',         ('color',), '구간 조회 화면'),
    ('PIN_KM_T2',                 '현재 운행거리 2단계 기준 (km 이상, 0=사용 안 함)', ('px', _PIN_KM_LIST), '구간 조회 화면'),
    ('PIN_KM_C2',                 '현재 운행거리 2단계 배경색 (엷은 노랑)',         ('color',), '구간 조회 화면'),
    ('PIN_KM_T3',                 '현재 운행거리 3단계 기준 (km 이상, 0=사용 안 함)', ('px', _PIN_KM_LIST), '구간 조회 화면'),
    ('PIN_KM_C3',                 '현재 운행거리 3단계 배경색 (엷은 분홍)',         ('color',), '구간 조회 화면'),
    ('PIN_KM_T4',                 '현재 운행거리 4단계 기준 (km 이상, 0=사용 안 함)', ('px', _PIN_KM_LIST), '구간 조회 화면'),
    ('PIN_KM_C4',                 '현재 운행거리 4단계 배경색 (엷은 빨강)',              ('color',), '구간 조회 화면'),
]
for _b in MAIN_BUTTONS:                                    # '단추 색상' 메뉴: 메인 화면 단추마다 배경색·글자색 (화면은 ui_screen.py 가 한 줄에 둘씩 보여 준다)
    UI_SPECS.append((f'BTN_BG:{_b}', f'{_b} 배경색', ('color',), '단추 색상'))
    UI_SPECS.append((f'BTN_FG:{_b}', f'{_b} 글자색', ('color',), '단추 색상'))


_UI_DEFAULTS = {}      # 코드에 적힌 원래 값 (처음 한 번만 기억)


UI_INLINE = {'FONT_FOLLOW_WINDOW_SIZE': 'MAIN_WINDOW_RESIZABLE', 'MAIN_ALWAYS_ON_TOP': 'CENTER_MAIN_WINDOW'}   # {체크로 표시할 항목: 그 체크를 함께 놓을 줄의 항목}


# 같은 메뉴(탭) 안에서 항목 묶음을 가르는 구분선: {이 항목 바로 위에 선을 긋는다: 선 아래에 보일 작은 제목}
#   '구간 조회 화면' 메뉴: 원래 있던 창 크기·색상 항목과 나중에 추가된 '현재 운행거리' 색 항목을 구분한다.
UI_SEPARATORS = {'PIN_KM_T1': "현재 운행거리(km) 칸 색  (기준값 이상이면 단계별 색, 글자색은 자동)"}


def _valid_date(y, m, d):
    """실제 존재하는 날짜면 'YYYY-MM-DD', 아니면 None."""
    try:
        return datetime(int(y), int(m), int(d)).strftime('%Y-%m-%d')
    except ValueError:
        return None


# =====================================================================
# 14-2. 특정 날짜 운행거리 고정 입력 (y/n 질문 + 입력 창)
# =====================================================================
def parse_pin_date(text, default_year):
    """'2026-10-14' / '20261014' / '10-14' / '10/14' / '10월 14일' -> 'YYYY-MM-DD' (잘못되면 None)."""
    t = str(text).strip()
    m = re.fullmatch(r'(20\d{2})[-_./]?(\d{1,2})[-_./]?(\d{1,2})', t)
    if m:
        return _valid_date(*m.groups())
    m = re.fullmatch(r'(\d{1,2})\s*[-_./월]\s*(\d{1,2})\s*일?', t)
    if m:
        return _valid_date(default_year, m.group(1), m.group(2))
    return None


def _setting_to_text(value, kind):
    if kind == 'cars':
        return ', '.join(sorted(value)) if value else '전체'
    if kind == 'bool':                                   # 미리보기·상한 초과 시 실패·흡입준설 고정 유지: True/False 대신 예/아니오로 표시
        return '예' if value else '아니오'
    if value is None:
        return ''
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value)


def _text_to_setting(text, kind, valid_cars):
    t = str(text).strip()
    if kind == 'date':                   # 강제 실행 날짜: '' 또는 2026-01-05 (10-14 / 10월 14일 도 허용)
        if not t:
            return ''
        d = parse_pin_date(t, str(datetime.now().year))
        if not d:
            raise ValueError("날짜 형식이 올바르지 않습니다. 예) 2026-01-05")
        return d
    if kind == 'bool':                                   # 예/아니오 (이전에 저장된 True/False 도 그대로 읽는다)
        if t in ('예', 'True'):
            return True
        if t in ('아니오', '아니요', 'False'):
            return False
        raise ValueError("예/아니오 중 선택하세요.")
    if kind in ('check', 'footer_check'):
        if t not in ('True', 'False'):
            raise ValueError("True/False 중 선택하세요.")
        return t == 'True'
    if isinstance(kind, tuple):
        if t not in kind[1]:
            raise ValueError(f"{kind[1]} 중 선택하세요.")
        return t
    if kind == 'seed':
        if t and not re.fullmatch(r'[0-9]+', t):
            raise ValueError("정수만 입력할 수 있습니다. (비우면 매번 다른 결과)")
        return int(t) if t else None
    if kind == 'cars':
        if t in ('', '전체', 'None'):
            return None
        cars = {c for c in re.split(r'[,\s]+', t) if c}
        bad = [c for c in cars if valid_cars and c not in valid_cars]   # 차량 목록을 못 읽은 상태면 검사 생략
        if bad:
            raise ValueError(f"운행거리 파일에 없는 차량번호: {bad}")
        return cars
    if kind == 'float_or_none':          # 소수점을 받는 유일한 항목
        if t and not re.fullmatch(r'[0-9]+(\.[0-9]+)?|\.[0-9]+', t):
            raise ValueError("숫자(소수점 가능)만 입력할 수 있습니다. (비우면 무제한)")
        return float(t) if t else None
    if kind == 'int':                    # 그 밖의 숫자 항목은 0 이상의 정수만
        if not re.fullmatch(r'[0-9]+', t):
            raise ValueError("0 이상의 정수만 입력할 수 있습니다. (소수점 불가)")
        return int(t)
    raise ValueError(f"알 수 없는 종류: {kind}")


def _ui_get(key):
    if key.startswith(('BTN_BG:', 'BTN_FG:')):
        return settings.BUTTON_COLORS[key[7:]]['bg' if key.startswith('BTN_BG:') else 'fg']
    if key.startswith('TAG:'):
        return settings.LOG_TAG_COLORS[key[4:]]['foreground']
    if key == 'TAG_CAR_FONT_SIZE':
        return settings.LOG_TAG_COLORS['car'].get('font', ('Consolas', 10, 'bold'))[1]
    m = re.fullmatch(r'(\w+)\[(\d)\]', key)
    if m:
        return vars(settings)[m.group(1)][int(m.group(2))]
    return vars(settings)[key]


def _ui_set(key, val):
    if key.startswith(('BTN_BG:', 'BTN_FG:')):
        settings.BUTTON_COLORS[key[7:]]['bg' if key.startswith('BTN_BG:') else 'fg'] = val
        return
    if key.startswith('TAG:'):
        settings.LOG_TAG_COLORS[key[4:]]['foreground'] = val
        return
    if key == 'TAG_CAR_FONT_SIZE':
        f = settings.LOG_TAG_COLORS['car'].get('font', ('Consolas', 10, 'bold'))
        settings.LOG_TAG_COLORS['car']['font'] = (f[0], val, f[2] if len(f) > 2 else 'bold')
        return
    m = re.fullmatch(r'(\w+)\[(\d)\]', key)
    if m:
        t = list(vars(settings)[m.group(1)])
        t[int(m.group(2))] = val
        vars(settings)[m.group(1)] = tuple(t)
        return
    vars(settings)[key] = val


def _color_to_text(hexv):
    h = str(hexv).upper()
    for name, c in _COLOR_PRESETS:
        if c.upper() == h:
            return f"{name} ({c})"
    return h


def _text_to_color(text):
    t = str(text).strip()
    m = re.search(r'#([0-9A-Fa-f]{6}|[0-9A-Fa-f]{3})\b', t)
    if m:
        h = m.group(1)
        if len(h) == 3:
            h = ''.join(ch * 2 for ch in h)
        return '#' + h.upper()
    for name, c in _COLOR_PRESETS:
        if t == name:
            return c
    raise ValueError("색상은 목록에서 고르거나 #RRGGBB 형식(예: #FFE600)으로 입력하세요.")


def _ui_values(kind):
    k = kind[0]
    if k == 'map':
        return [lab for lab, _v in kind[1]]
    if k == 'color':
        return [f"{n} ({c})" for n, c in _COLOR_PRESETS]
    return [str(v) for v in kind[1]]


def _ui_to_text(kind, val):
    k = kind[0]
    if k == 'map':
        return next((lab for lab, v in kind[1] if v == val), str(val))
    if k == 'color':
        return _color_to_text(val)
    return str(val)


def _ui_from_text(kind, text):
    k, t = kind[0], str(text).strip()
    if k == 'map':
        for lab, v in kind[1]:
            if lab == t:
                return v
        raise ValueError("목록에서 선택하세요.")
    if k == 'color':
        return _text_to_color(t)
    if k in ('px', 'fontsize'):
        if not re.fullmatch(r'[0-9]+', t):
            raise ValueError("0 이상의 정수만 입력할 수 있습니다.")
        v = int(t)
        if k == 'fontsize' and not 6 <= v <= 48:
            raise ValueError("6~48 사이로 입력하세요.")
        if k == 'px' and v > 10000:
            raise ValueError("10000 이하로 입력하세요.")
        return v
    if k == 'float':
        if not re.fullmatch(r'[0-9]+(\.[0-9]+)?|\.[0-9]+', t):
            raise ValueError("숫자(소수점 가능)로 입력하세요.")
        v = float(t)
        if not kind[2] <= v <= kind[3]:
            raise ValueError(f"{kind[2]} ~ {kind[3]} 사이로 입력하세요.")
        return v
    raise ValueError(f"알 수 없는 종류: {kind}")


def _ui_to_store(kind, val):
    return _color_to_text(val).split(' (')[-1].rstrip(')') if kind[0] == 'color' else str(val)


def _ui_from_store(kind, text):
    if kind[0] == 'map':
        for _lab, v in kind[1]:
            if str(v) == str(text):
                return v
        raise ValueError(f"저장된 값 {text!r} 을(를) 알 수 없습니다.")
    return _ui_from_text(kind, text)
