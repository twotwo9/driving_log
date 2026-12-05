# -*- coding: utf-8 -*-
"""settings.py - 공용 설정 (모든 파일이 이 파일 하나를 함께 본다)

[역할]  프로그램의 모든 "설정값·고정 데이터"를 한 곳에 둔다.
        - 화면(창) 크기·색, 실행 옵션, 파일 경로, 엑셀 셀 위치, 거리 배분 규칙, 표준 거리표 ...
[사용법] 다른 파일에서는 반드시 이렇게 가져다 쓴다.
            import settings
            if settings.DRY_RUN: ...        # 읽기
            settings.DRY_RUN = True         # 쓰기 (모든 파일에 즉시 반영됨)
        ※ 'from settings import DRY_RUN' 은 값을 "복사"해 오므로 나중에 바뀐 값이 반영되지 않는다. 쓰지 않는다.
[이 파일을 고치는 경우] 창 크기/색, 경로, 규칙 숫자, 표준 거리표를 바꾸고 싶을 때.
[이 파일이 하지 않는 일] 화면 만들기, 엑셀 처리, 파일 읽기/쓰기는 하지 않는다. (다른 파일이 한다)
"""
import os
import re
import sys


# #####################################################################
# ★ 화면(창) 크기·위치 설정 ★  ---- 창 크기·위치를 바꾸고 싶으면 이 블록의 값만 고치세요 (크기 단위: 픽셀) ----
# #####################################################################
# 메인 화면(실행 설정 창) 크기.  가로·세로가 모두 0보다 크면 그 크기로 열리고, 하나라도 0 이면 내용에 맞춰 자동 크기.
#   예) MAIN_WINDOW_WIDTH = 1000 / MAIN_WINDOW_HEIGHT = 1100   (화면보다 크면 화면 크기로 맞춤)
MAIN_WINDOW_WIDTH = 1000
MAIN_WINDOW_HEIGHT = 1100
MAIN_WINDOW_RESIZABLE = False   # False: 설정한 크기로 고정 (실행 중 마우스로 늘리거나 줄일 수 없고 최대화 단추도 없어짐). True: 자유롭게 조절

# 처리 현황 창 크기.  0 이면 메인 화면과 같은 크기(같은 자리)로 열림.  가로·세로 둘 다 0보다 크면 그 크기로 열림.
LOG_WINDOW_WIDTH = 0
LOG_WINDOW_HEIGHT = 0
LOG_WINDOW_MIN_SIZE = (1100, 900)   # 처리 현황 창을 이보다 작게 줄일 수 없는 최소 크기 (가로, 세로)
LOG_WINDOW_RESIZABLE = True         # 처리 현황 창은 로그를 넓게 보려고 기본은 크기 조절 가능. False 로 하면 고정

# 좌우 중앙 배치 (위 크기 설정에 맞춰 계산)
MAIN_ALWAYS_ON_TOP = True    # True: 프로그램의 모든 창(메인·현황·일지작성·주유기록·구간 조회 등)을 항상 다른 창 위에 둔다. False: 일반 창처럼 다른 창에 가려질 수 있다. ([화면 설정] > 메인 화면 > "모든 창 항상 맨 위에 표시" 체크)
CENTER_MAIN_WINDOW = True    # True: 메인 화면을 모니터 좌우 중앙에 연다 (세로 위치는 위쪽 1/3). False: 운영체제 기본 위치
CENTER_LOG_WINDOW = True     # True: 현황 창 크기를 따로 지정했을 때(LOG_WINDOW_WIDTH/HEIGHT), 메인 화면의 좌우 중앙에 맞춰 연다.
                             #       False: 메인 화면의 왼쪽 위 모서리에 맞춰 연다. (크기를 지정하지 않으면 메인 화면과 같은 자리·크기)

# 메인 화면 내용을 설정한 크기에 "딱 맞게" 채움: 창이 내용보다 크면 글자를 키우고 칸을 늘려 빈 공간 없이 채우고,
# 창이 내용보다 작으면 글자 크기·줄바꿈을 줄여 잘리지 않게 한다.
FIT_CONTENT_TO_WINDOW = True
FIT_FONT_SCALE_RANGE = (0.75, 1.5)   # 글자 크기 조절 범위 (기본 글자 크기의 몇 배까지, 최소~최대)
WINDOW_MIN_LIMIT = (670, 450)        # 메인 화면을 이보다 작게는 설정할 수 없는 한계 (가로, 세로)

# 창 크기에 맞춰 글자 크기도 그 비율로 조절한다.
#  - 창이 만들어질 때(실행 직후, 또는 [화면 설정]에서 크기를 바꾼 뒤 다시 만들 때): 창이 뜨기 전에 한 번 계산해서 적용
#  - 창을 마우스로 늘리거나 줄일 때(MAIN_WINDOW_RESIZABLE = True): 끄는 동안에는 바꾸지 않고, 손을 멈춘 뒤(FONT_FOLLOW_DELAY_MS) 한 번만
#    바꾼다. 이때 창이 사라지지 않고, 중간 과정은 화면에 그리지 않은 채 완성된 모습을 한 번에 그린다.
# [화면 설정] > 메인 화면 > "창 크기 조절" 줄 오른쪽의 "글자 크기도 비율에 맞게" 체크로 켜고 끌 수 있다.
# False 면 글자 크기는 항상 기본 크기(내용만 창에 맞춰 줄바꿈·칸 늘리기).
FONT_FOLLOW_WINDOW_SIZE = True
FONT_FOLLOW_DELAY_MS = 350      # 창 크기 조절을 멈추고 이 시간(ms)이 지나면 글자 크기를 맞춘다

# ★ 화면 설정 창 맨 위 메뉴(메인 화면 / 현황 창 / 색상·글자)의 색과 모양 ★  ---- 여기 값만 고치면 됩니다 ----
#   메인 화면의 [실행]·[경로 입력] 같은 단추와 같은 종류(입체 단추)라서, 위쪽·왼쪽은 밝고 아래쪽·오른쪽은 어두운 음영이 뚜렷하게 보인다.
SETTINGS_TAB_FG = "#0F0F0F"          # 메뉴 글자색 (회색)
SETTINGS_TAB_BG = "#E4E2E2"          # 메뉴 바탕색 (파란색)
SETTINGS_TAB_BG_ACTIVE = '#E4E2E2'   # 지금 열려 있는 메뉴의 바탕색 (더 진한 파란색, 푹 눌린 모양) - 같은 색으로 하려면 SETTINGS_TAB_BG 와 같게
SETTINGS_TAB_BG_HOVER = "#FAFAFA"    # 마우스를 올렸을 때의 바탕색 (조금 밝은 파란색)
SETTINGS_TAB_BORDER = 1.5              # 단추 테두리 두께(px). 클수록 음영이 뚜렷하다. (메인 화면 단추의 기본값은 2)

# 창을 다 만든 뒤에 부드럽게 나타나게 함 (만드는 중에는 투명 상태로 두었다가 서서히 보이게). False 면 바로 표시.
SMOOTH_WINDOW_OPEN = True
# #####################################################################


# =====================================================================
# 0. 실행 옵션
# =====================================================================
DRY_RUN = False        # True: 계산/출력만 하고 엑셀 저장, 로그 기록을 하지 않음 (결과 미리보기용)
BASE_SEED = None       # 정수 지정 시 재현 가능(같은 입력=같은 결과). None 이면 실행마다 달라짐
STRICT_CAP = False     # True: 상한(cap)을 넘겨야만 거리가 맞는 경우 구간을 실패 처리
                       # False: 상한을 넘겨 분산 배분하되, 반드시 [경고]를 출력

SURPLUS_SCOPE = 'ALL_DAYS'   # 'ALL_DAYS': 일반 날짜가 흡수 못 하는 잉여를 모든 날짜에 일 거리 비율로 분산
                             # 'POOL_ONLY': 기존 방식(일반 목적지 날짜에만 얹음) --> 우선배정은 값의 변화 없이 남는 값을 일반 목적지에 얹음,
                             # 문제는 일반 목적지가 하나인 경우 너무 많은 값이 설정 됨. 이런 경우 부득이 하게 우선배정에도 분산해서 설정 함.

ONLY_CARS = None #{'1799'}   # 처리할 차량번호 집합. 예: {'1799'}, 여러 대는 {'1799', '4474'} / None 이면 운행거리 파일의 모든 차량

# True(v 표시): 이미 처리돼 차량운행일지_log.json 에 등록된 구간이라도, 각 차량의 "가장 마지막 구간"(운행거리 파일의 마지막 주유일 직전 구간)은
#               실행할 때마다 다시 계산해 일지를 덮어쓴다. (금일누계가 마음에 들지 않을 때 여러 번 반복 수정용)
# False       : 기존처럼 로그에 등록된 구간은 건너뜀. (실행 설정 창의 v 표시로도 바꿀 수 있음)
REPROCESS_LAST_PERIOD = False

# True(v 표시): [실행]을 누르면 처리 전에 엑셀이 열려 있는지 감지해, 열려 있으면 닫고 다시 실행하라고 안내(안전장치).
#               단, 미리보기(DRY_RUN)로 실행할 때는 엑셀이 열려 있어도 감지·안내 없이 바로 실행한다.
# False       : 감지하지 않고 바로 실행. (실행 설정 창의 v 표시로도 바꿀 수 있음)
EXCEL_SAFETY_CHECK = True

# 'YYYY-MM-DD' 를 지정하고 ONLY_CARS 를 "한 대"로 정하면, 그 차량에서 이 날짜가 속한 구간은
# 차량운행일지_log.json 에 등록돼 있어도 무조건 다시 계산한다. ('' 이면 사용 안 함. 실행 설정 창에서도 입력 가능)
FORCE_PERIOD_DATE = ''



# =====================================================================
# 1. 경로 / 셀 매핑
# =====================================================================
FILES = {
    'mileage_file': r"E:\박동열 폴더\파이썬 작업 폴더\차량운행일지-테스트\00-일지_테스트\01-일지 테스트\운행거리(2026-10-14)-자동.xlsx",
    'distance_table': r"E:\박동열 폴더\파이썬 작업 폴더\차량운행일지-테스트\00-일지_테스트\01-일지 테스트\목적지_거리표.xlsx",
    'log_file': r"E:\박동열 폴더\파이썬 작업 폴더\차량운행일지-테스트\00-일지_테스트\01-일지 테스트\차량운행일지_경로설정.json",
}
# 일지 최상위 폴더. 이 폴더 "자체의 이름"에 차량번호가 있거나, 그 하위 폴더 이름에 차량번호가 있으면 인식한다.
PINNED_HISTORY_NAME = '차량운행일지_고정값.json'


def _pinned_history_file():
    """고정값 내역 파일 경로 (로그 파일과 같은 폴더). 경로를 바꿔도 항상 현재 log_file 기준."""
    return os.path.join(os.path.dirname(FILES['log_file']), PINNED_HISTORY_NAME)

TARGET_BASE_DIR = r"E:\박동열 폴더\파이썬 작업 폴더\차량운행일지-테스트\00-일지_테스트\01-일지 테스트\2026년"

# ---------------------------------------------------------------------
# 경로·설정값 영구 저장: [경로 입력] / [실행 설정] 창에서 "저장"한 내용은 '차량운행일지_경로설정.json' 에 보관되며,
# 이 파일은 차량운행일지_log.json 과 같은 폴더(위 FILES['log_file'] 의 폴더)에 만들어진다.
# 다음 실행부터 위에 적힌 값보다 우선 적용된다. (JSON 을 지우거나 [코드 기본 경로로 복원]하면 위 값으로 돌아감)
# ---------------------------------------------------------------------
def _app_dir():
    """프로그램이 있는 폴더. python main.py 로 실행하면 이 파일(settings.py)이 있는 폴더,
    exe(PyInstaller)로 묶어 실행하면 exe 파일이 있는 폴더. (exe 는 __file__ 이 임시 폴더를 가리키므로 따로 처리)"""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    try:
        return os.path.dirname(os.path.abspath(__file__))
    except NameError:                   # IDE 대화형 실행 등 __file__ 이 없을 때
        return os.getcwd()


_SCRIPT_DIR = _app_dir()
PATH_CONFIG_NAME = '차량운행일지_경로설정.json'
_CODE_PATHS = {**FILES, 'TARGET_BASE_DIR': TARGET_BASE_DIR}     # 코드에 적힌 원래 경로
_LEGACY_CONFIG_FILE = os.path.join(_SCRIPT_DIR, PATH_CONFIG_NAME)     # 예전 저장 위치(프로그램 파일 옆)


def _config_dir():
    """설정 JSON 을 둘 폴더 = 차량운행일지_log.json 이 있는 폴더. (그 폴더가 아직 없으면 프로그램 파일 옆)
    [경로 입력]에서 로그 경로를 바꿔도 설정 파일 위치는 '코드 상단에 적힌' 로그 폴더로 유지된다. (항상 같은 곳에서 찾아야 하므로)"""
    d = os.path.dirname(_CODE_PATHS['log_file'])
    return d if d and os.path.isdir(d) else _SCRIPT_DIR


PATH_CONFIG_FILE = os.path.join(_config_dir(), PATH_CONFIG_NAME)






CELL_MAPPING = {
    '금일누계': 'F8', '전일누계': 'F10', '운행계': 'F13',
    '급유량': 'M11', '전일잔량': 'M9', '소비량': 'M13', '잔량': 'M14',
    '목적지_열': 'C17',
}
TODAY_KM_COPY_CELL = 'K17'     # 금일누계를 한 번 더 적는 셀

# 차량별 탱크 용량(L). 지정한 차량만 "주유 직후 연료 > 탱크용량" 검사를 한다. (모르면 비워 두기)
# 예: {'4474': 80.0}
TANK_CAPACITY = {}


# =====================================================================
# 2. 구간 처리 조건 (일지 존재 규칙)
# =====================================================================
REQUIRE_START_LOG = True         # 구간 시작일(주유일) 일지가 있어야 계산 (급유량이 시작일 일지에 기록되므로 필수)
REQUIRE_END_LOG = True           # 구간 종료일(주유일) 일지가 있어야 계산 (구간 경계 확인용, 종료일 일지 자체는 수정 안 함)
SKIP_PERIOD_WITHOUT_LOGS = True  # 조건 미충족 구간은 알림만 남기고 다음 구간 계속 (로그에는 기록하지 않음)
WARN_KM_PER_LOG = 60             # 일지 1개당 평균 거리가 이 값을 넘으면 경고(참고용, 구간 중간 일지 누락 의심)

# 구간 내 일지 수가 이 숫자 '이하'이면 헤더에 경고(⚠️ [경고: N일 이하])를 표시한다.
# 예: 5 -> 1일~5일인 경우 경고 표시
WARN_LOG_DAYS_THRESHOLD = 5

# =====================================================================
# 3. 거리 배분 설정 (모든 상수는 이 파일에서 "한 번만" 정의)
# =====================================================================
RANDOM_WEIGHT_MIN = 0.85           # 표준거리에 jitter/fixed_range 가 없을 때 곱할 랜덤 배율
RANDOM_WEIGHT_MAX = 1.15

DEFAULT_DISTANCE = 6               # 목적지를 못 찾았을 때 기본 거리(km)

STANDARD_MAX_COUNT_PER_DAY = 3     # 하루에 합산할 일반 목적지 "단위" 최대 개수 (상위 N개)
MAX_INFLATION_RATIO = 1.6          # 3개 이상 날짜가 base_dist 의 몇 배까지 잉여를 흡수할지 (None=무제한)
TILDE_MAX_SEGMENTS = 4             # '~' 한 줄에서 합산할 최대 구간 수 (None=무제한)


# --- 흡입차량(1799) 전용 예외 규칙 --------------------------------------
TILDE_EXCEPTION_CAR_NUMBERS = ('1799',)    # '~' 합산을 하지 않는 차량(흡입차량)
TILDE_EXCEPTION_RANGE_KM = (25, 32)        # 위 차량의 '~' 한 줄 랜덤 거리 범위

# 1799 '~' 날짜의 거리를 균등 분배한 뒤 날짜마다 흔드는 폭(km)
# 5~6으로 설정하면 평균 30km 기준 24~36km 사이로 고르게 흩어집니다.
FLEX_JITTER_KM = 6
FLEX_MIN_KM = 20        # 하루 최소 20km는 보장 (평균이 26km 미만으로 내려가면 진폭 자동 축소)

SUCTION_EXTRA_KM = 12      # 행정동 표준거리에 더할 추가 거리(km) --> (행정동명 + 지번)km + 12km
# True : 흡입준설 고정일(예: 18km)은 남는 ODO 거리를 받지 않고, 나머지 날짜에만 분산한다.  --> 고정값 [(행정동명 + 지번)km + 12km]
# False: 남는 거리를 흡입준설일 포함 모든 날짜에 균등 분산한다.(기존 동작)
SUCTION_KEEP_FIXED = True   # True (고정값 출력), False (균등분할 출력)


# "행정동 + 지번 + ***흡입준설": 목적지에 '흡입준설'이 있고 '행정동 + 숫자(지번)'이 함께 있으면
# 그 행정동의 표준거리(distance) + SUCTION_EXTRA_KM 를 랜덤 없이 고정값으로 확보한다.
# 예) 답십리동 994 아파트주변 흡입준설 -> 6 + 12 = 18km [답십리동(6km) + 휘경동 잔토장(12km) = 18km]
SUCTION_CARS = ('1799',)
SUCTION_KEYWORD = '흡입준설' # 행정동 + 키워드('흡입준설')
SUCTION_EXTRA_KM = 12

DONG_HALF_RULE_CARS = {'4474', '4485', '5555'}     # 같은 행정동 2개 이상이면 "1개 + 나머지 절반" 적용할 차량
DONG_HALF_RULE_EXCLUDE = ('성북천', '정릉천', '중랑천')


# --- 빗지킴이 -----------------------------------------------------------
# 기준 개조 수(BASE_COUNT)일 때 BASE_DISTANCE(km)를 확보하고, N개조면 BASE_DISTANCE x N / BASE_COUNT 를 확보한 뒤
# 앞뒤로 JITTER_KM 만큼 랜덤으로 흔든다. (주석/출력은 아래 상수값을 그대로 따라간다)
BITJIKIMI_BASE_COUNT = 8      # 기본 조 편성수 설정
BITJIKIMI_BASE_DISTANCE = 26  # 기본 거리 설정
BITJIKIMI_JITTER_KM = 3       # 흔들 거리 설정
BITJIKIMI_MIN_KM = 0.5

BITJIKIMI_WORK_PATTERN = re.compile(r'빗\s*(?:물받이)?\s*지킴이.*(준설토|수거|배출|상하차|순찰|현장점검|\d+\s*개조)')
BITJIKIMI_COUNT_PATTERN = re.compile(r'(\d+)\s*개조')
BITJIKIMI_EXTRA_LITERALS = ('준설토수거 배출', '준설토 수거', '준설토상하차', '준설토 상하차')

CLEANING_GARAGE_KEYWORDS = ('휘경동 청소차고', '청소차고')   # 빗지킴이 단어가 같이 있어도 항상 고정 표준거리
CLEANING_GARAGE_INFO = {'distance': 11, 'max_distance': 13, 'jitter_km': 1}

MIN_FILLUPS_AFTER_INITIAL = 2      # '운행시작' 구간 연비 역산에 필요한 이후 주유 횟수


# =====================================================================
# 4. 표준 거리표 (정규식 항목 + 동 이름 항목 + 엑셀 항목)
# =====================================================================
def dong_with_number_pattern(dong_name):
    """'답십리동 123'처럼 동 이름 뒤에 (공백 무시) 숫자가 바로 오는 경우만 매치하는 정규식."""
    return re.compile(re.escape(dong_name) + r'\s*\d')


# 주소형 행정동: 숫자가 뒤따를 때만 매치. 하천은 이름만 있어도 매치.
STANDARD_DISTANCES_REGEX = {
    (dong_with_number_pattern('답십리동'),): {'distance': 6, 'max_distance': 9, 'jitter_km': 1},
    (dong_with_number_pattern('용신동'), dong_with_number_pattern('용두동')): {'distance': 4, 'max_distance': 6, 'jitter_km': 1},
    (dong_with_number_pattern('신설동'),): {'distance': 2, 'max_distance': 4, 'jitter_km': 0},
    (dong_with_number_pattern('이문동'),): {'distance': 16, 'max_distance': 20, 'jitter_km': 1},
    (dong_with_number_pattern('장안동'),): {'distance': 15, 'max_distance': 17, 'jitter_km': 1},
    (dong_with_number_pattern('전농동'),): {'distance': 11, 'max_distance': 13, 'jitter_km': 1},
    (dong_with_number_pattern('제기동'),): {'distance': 9, 'max_distance': 11, 'jitter_km': 1},
    (dong_with_number_pattern('청량리동'),): {'distance': 11, 'max_distance': 13, 'jitter_km': 1},
    (dong_with_number_pattern('회기동'),): {'distance': 13, 'max_distance': 14, 'jitter_km': 1},
    (dong_with_number_pattern('휘경동'),): {'distance': 14, 'max_distance': 17, 'jitter_km': 1},
    ('성북천',): {'distance': 2, 'max_distance': 5, 'jitter_km': 1},
    ('정릉천',): {'distance': 3, 'max_distance': 7, 'jitter_km': 1},
    ('중랑천',): {'distance': 10, 'max_distance': 12, 'jitter_km': 1},
}

# '~' 로 나눈 조각처럼 숫자 없이 동 이름만 있을 때 쓰는 보조 표 (정규식 표가 먼저 매치되지 않을 때만 사용)
DONG_NAME_ONLY_DISTANCES = {
    ('답십리동',): {'distance': 6, 'max_distance': 9, 'jitter_km': 1},
    ('용신동', '용두동'): {'distance': 4, 'max_distance': 6, 'jitter_km': 1},
    ('신설동',): {'distance': 2, 'max_distance': 4, 'jitter_km': 0},
    ('이문동',): {'distance': 16, 'max_distance': 20, 'jitter_km': 1},
    ('장안동',): {'distance': 15, 'max_distance': 17, 'jitter_km': 1},
    ('전농동',): {'distance': 11, 'max_distance': 13, 'jitter_km': 1},
    ('제기동',): {'distance': 9, 'max_distance': 11, 'jitter_km': 1},
    ('청량리동',): {'distance': 11, 'max_distance': 13, 'jitter_km': 1},
    ('회기동',): {'distance': 13, 'max_distance': 14, 'jitter_km': 1},
    ('휘경동',): {'distance': 14, 'max_distance': 17, 'jitter_km': 1},
    ('성북천',): {'distance': 2, 'max_distance': 5, 'jitter_km': 1},
    ('정릉천',): {'distance': 3, 'max_distance': 7, 'jitter_km': 1},
    ('중랑천',): {'distance': 10, 'max_distance': 12, 'jitter_km': 1},
}


# ---- 창 제목줄 색상 (원래 위치: 창 위치 도우미 부분) ----
# ---- 창 제목줄(마우스로 잡고 옮기는 맨 위 막대) 색상: 검은 바탕 + 회색 글씨 ----
USE_DARK_TITLEBAR = True
TITLEBAR_BG = (70, 70, 70)         # 제목줄 바탕 (검정)
TITLEBAR_FG = (200, 200, 200)      # 제목줄 글씨 (회색)
TITLEBAR_BORDER = (180, 180, 180)  # 창 테두리 (짙은 회색) 64, 64, 64

#-----------------------------
# ---- 프로그램 메인 타이틀 ----
#-----------------------------
PROGRAM_EMOJI = "🚗"
PROGRAM_NAME = "Driving Log Application"
PROGRAM_TITLE = f"{PROGRAM_EMOJI} {PROGRAM_NAME}"      # 프로그램 타이틀 (창 제목줄 등에 사용)
USE_COLOR_EMOJI_IMAGE = True       # True: 배너의 🚗를 원래 색의 컬러 그림으로 표시 (Pillow + 컬러 이모지 글꼴 필요)
EMOJI_FONT_PATHS = ("seguiemj.ttf",                                           # Windows: Segoe UI Emoji (컬러, 이름만으로 시스템 글꼴 검색)
                    r"C:\Windows\Fonts\seguiemj.ttf",
                    "/usr/share/fonts/truetype/noto/NotoColorEmoji.ttf",     # Linux
                    "/System/Library/Fonts/Apple Color Emoji.ttc")            # macOS

# ---- 처리 현황 창 색상 ----
# -------------------------------------------------------------------
# 현황 창 색상 (창 전체 검은 바탕 + 회색 글씨, 차량 작업 진입 줄은 노란색)
# -------------------------------------------------------------------
LOG_BG = '#000000' # 배경색
LOG_FG = '#C8C8C8' # 글자색
LOG_TAG_COLORS = {
    'err':    {'foreground': '#FF6B6B'},                              # [오류], Traceback
    'warn':   {'foreground': '#FF9F43'},                              # [경고] (주황)
    'info':   {'foreground': '#E6E6E6'},                              # [안내]
    'ok':     {'foreground': '#7EE787'},                              # 업데이트 완료 / 성공
    'car':    {'foreground': '#FFE600', 'font': ('Consolas', 15, 'bold')},   # ▶ [차량] 차량 작업 진입 (구간 N건) - 노란색
    'nodate': {'foreground': '#8CCBFF'},                              # [날짜미인식] 파일
}


# -------------------------------------------------------------------
# "구간 조회로 고정값 입력" 창의 크기·색상  (창 오른쪽 위 [화면 설정] 단추 -> '구간 조회 창' 메뉴에서도 바꿀 수 있다)
#   - 화면에서 바꾼 값은 다른 화면 설정처럼 저장되며, 여기 적힌 값은 "코드 기본값"이다.
#   - 이 값을 쓰는 곳: ui_pin.py 의 _pin_cfg() / _pin_styles() / _car_colors()
#   - 화면 설정 창의 항목 표: specs.py 의 UI_SPECS ('구간 조회 창' 메뉴)
# -------------------------------------------------------------------
PIN_WINDOW_WIDTH = 1300               # 창 가로 크기 (px, 0=자동)
PIN_WINDOW_HEIGHT = 700              # 창 세로 크기 (px, 0=자동)
PIN_HEAD_BG = '#DCE6F5'            # 맨 위 컬럼명 줄 배경색
PIN_HEAD_FG = '#1F2F5C'            # 맨 위 컬럼명 줄 글자색
PIN_CAR_BG = '#E6E6E6'             # 차량 구분 띠('차량 1799') 배경색 - 차량번호 구분 색상 1
PIN_CAR_BG2 = '#F6DDB0'            # 차량 구분 띠 배경색 2 - 차량이 바뀔 때마다 1 / 2 를 번갈아 쓴다 (같은 색으로 두면 한 가지 색)
PIN_CAR_FG = '#1F2F5C'             # 차량 구분 띠 글자색
PIN_CARNO_BG = '#E6EEF9'           # 각 줄의 '차량번호' 칸 배경색 1 (띠 1 번 색과 같은 차량에 쓰임)
PIN_CARNO_BG2 = '#FCF1DC'          # 각 줄의 '차량번호' 칸 배경색 2 (띠 2 번 색과 같은 차량에 쓰임)
PIN_PERIOD_BG = '#F2F2F2'          # '구간 시작 ~ 끝' 줄 배경색
PIN_PERIOD_FG = '#555555'          # '구간 시작 ~ 끝' 줄 글자색
PIN_RO_BG = '#F2F2F2'              # 읽기 전용 칸(현재 운행거리·목적지 수·목적지) 배경색
PIN_RO_FG = '#555555'              # 읽기 전용 칸 글자색

# "현재 운행거리(km)" 칸의 값에 따라 칸 배경색을 바꿔 숫자를 눈에 띄게 한다. (값 >= 기준값 이면 그 색, 여러 개에 해당하면 가장 큰 기준값의 색)
#   - 모두 6단계. 기준값 0 = 그 단계를 쓰지 않음 (5·6단계는 기본 0).   글자색은 배경색에 맞춰 자동(검정/흰색)으로 가장 잘 보이는 쪽을 쓴다.
#   - 화면 설정의 '구간 조회 창' 메뉴에서도 바꿀 수 있다.   코드: ui_pin.py 의 _km_levels() / _km_style() / _readable_text()
PIN_KM_T1 = 35                     # 1단계 기준값 (km 이상)
PIN_KM_C1 = '#DFF5DF'              # 1단계 배경색 - 엷은 초록
PIN_KM_T2 = 50                     # 2단계 기준값
PIN_KM_C2 = '#FFF7BF'              # 2단계 배경색 - 엷은 노랑
PIN_KM_T3 = 60                     # 3단계 기준값
PIN_KM_C3 = '#FFD6E5'              # 3단계 배경색 - 엷은 분홍
PIN_KM_T4 = 70                     # 4단계 기준값
PIN_KM_C4 = "#F78987"              # 4단계 배경색 - 엷은 빨강
PIN_KM_T5 = 80                       # 5단계 기준값 (0 = 사용 안 함. 더 세분하고 싶을 때 예: 80)
PIN_KM_C5 = "#D8A9E6"              # 5단계 배경색 - 보라
PIN_KM_T6 = 100                      # 6단계 기준값 (0 = 사용 안 함. 예: 90)
PIN_KM_C6 = "#424141"              # 6단계 배경색 - 짙은 회색


# ---- 엑셀 종료 대기 시간 ----
EXCEL_CLOSE_WAIT_SEC = 3.0         # 엑셀이 감지돼도 이 시간(초) 동안은 종료되기를 기다려 본다 (이전 처리의 엑셀이 막 닫히는 중일 수 있어서)

# ---- 주유기록 ([주유기록] 단추: 운행거리 엑셀에 ODO 를 직접 기록) ----
# 운행거리 엑셀의 칸 위치. engine.parse_mileage_data 가 읽는 규칙과 반드시 같아야 한다. (행·열 번호는 엑셀 화면의 1부터)
#   맨 왼쪽 열 = 날짜 / 차량마다 두 열 (ODO, 비고) / 차량번호는 ODO 열의 3행, 날짜·ODO 는 5행부터 / 첫 번째 시트
MILEAGE_CAR_ROW = 3                 # 차량번호가 적힌 행
MILEAGE_FIRST_DATA_ROW = 5          # 날짜·ODO 가 시작되는 행
MILEAGE_DATE_COL = 1                # 날짜 열 (A)
MILEAGE_FIRST_CAR_COL = 2           # 첫 번째 차량의 ODO 열 (B). 그 다음 차량은 MILEAGE_COL_STEP 열씩 오른쪽
MILEAGE_COL_STEP = 2                # 차량 한 대가 차지하는 열 수 (ODO, 비고)
FILLUP_DATE_FORMAT = 'yyyy-mm-dd'   # 새 행에 날짜 서식을 따라 할 이웃 행이 없을 때 쓰는 엑셀 날짜 서식
FILLUP_MAX_DELTA_KM = 400          # 이전 기록보다 ODO 가 이 값(km) 이상 늘면 경고 (입력 실수 방지)
FILLUP_BACKUP_DIRNAME = '운행거리_백업'   # 기록하기 직전의 운행거리 엑셀을 복사해 두는 폴더 (운행거리 파일과 같은 폴더 안)
FILLUP_BACKUP_KEEP = 20             # 백업을 최근 몇 개까지 남길지 (넘으면 오래된 것부터 삭제)

# 운행거리(= 이번 ODO - 이전 기록 ODO) 기록과 오타 점검
FILLUP_WRITE_DISTANCE = True        # True: ODO 와 함께 계산한 '운행거리'(km)도 엑셀에 기록. False: ODO 만 기록
FILLUP_DISTANCE_COL_OFFSET = 1      # 운행거리를 쓸 칸 = ODO 열에서 오른쪽으로 몇 칸 (1 = 같은 차량의 비고 열). 1 이상, MILEAGE_COL_STEP 보다 작아야 함
FILLUP_DISTANCE_TEXT = ''           # '' 이면 숫자(예: 400)로 기록. 글자로 남기려면 예: '운행 {km}km'  ({km} 자리에 거리가 들어감)
FILLUP_AVG_COUNT = 5                # 평균 운행거리를 낼 때 쓰는 최근 구간 수
FILLUP_AVG_WARN_HIGH = 1.8          # 이번 운행거리가 최근 평균의 이 배수 이상이면 ODO 오타 의심 경고
FILLUP_AVG_WARN_LOW = 0.4           # 이번 운행거리가 최근 평균의 이 배수 이하이면 ODO 오타 의심 경고


# =====================================================================
# 통합 출력 ([통합 출력] 단추: 일지 xlsx 전체 시트를 읽어 결과 엑셀 한 파일로 모음)
# =====================================================================
# 설정 창에서 바꾼 값은 앱 설정 파일(차량운행일지_경로설정.json)의 '_report' 구역에 저장되고, 저장된 값이 아래 값보다 우선한다.
REPORT_TARGET_PATH = ''             # 읽을 일지 폴더. '' 이면 위 TARGET_BASE_DIR ([경로 입력]에서 바꾼 일지 폴더)를 쓴다
REPORT_OUTPUT_PATH = ''             # 결과 파일. '' 이면 [경로 입력]의 일지 최상위 폴더보다 한 단계 위 폴더 아래 '출력\차량운행일지.xlsx' (예: d:\차량운행일지\2026년 -> d:\차량운행일지\출력). 출력 폴더가 없으면 만든다
REPORT_OUTPUT_MODE = 'fresh'        # 'fresh'(새로 쓰기: 매번 새 파일) / 'append'(이어쓰기: 누적)
REPORT_START_YEAR = 2026            # 읽기 시작 시점. None 이면 모든 날짜를 읽는다. (월·일은 연도가 있어야 함)
REPORT_START_MONTH = 7
REPORT_START_DAY = None             # None 이면 해당 월 1일부터
REPORT_YEAR_FROM = 2015             # 연도 선택 목록(③ 날짜 구간·④ 읽기 시작)의 첫 연도. 설정 > [구역 제목 스타일 · 화면] 탭에서도 바꿀 수 있다 (목록에 없는 연도는 직접 입력 가능)
REPORT_YEAR_TO = 2040               # 연도 선택 목록의 마지막 연도
REPORT_DATE_CELL = 'A7'             # 일지에서 날짜가 적힌 칸
REPORT_DATE_A7_ONLY = True          # 날짜를 날짜 칸에서만 읽는다
REPORT_FALLBACK_FROM_FILENAME = True       # 날짜 칸이 비면 파일 이름의 날짜/차량번호를 쓴다
REPORT_MERGE_SAME_DAY = True               # 같은 차량+같은 날짜는 한 행으로 합친다
REPORT_KEEP_DUPLICATES = True              # 용무/목적지 중복도 그대로 포함
REPORT_INCLUDE_CONTINUATION_SHEETS = True  # 라벨 없는 이어지는 장도 읽는다
REPORT_INHERIT_FROM_GROUP = True           # 빈 날짜/차량번호를 같은 파일 묶음 값으로 채운다
REPORT_INCLUDE_NO_DATE = True              # 날짜를 끝내 알 수 없는 기록도 포함
REPORT_INCLUDE_HIDDEN_SHEETS = True        # 숨겨진 시트도 읽는다
REPORT_JOIN_SEP = '; '              # 용무/목적지를 한 셀에 이어붙일 때 구분자
REPORT_MARK_INCOMPLETE = True       # 일지가 부족한 주유 구간을 색으로 표시 (False 면 표시 안 함). 설정 > [엑셀 결과 항목] 탭의 [일지 부족 구간 색 표시 사용] V 와 같은 설정
REPORT_INCOMPLETE_RGB = 'FFA500'    # 표시 색 (RRGGBB). 노란색(FFFF00)은 이어쓰기 표시와 겹쳐 쓸 수 없다
REPORT_INCOMPLETE_OVERRIDES_YELLOW = False  # 노란색 줄과 겹칠 때 덮어쓸지
# 결과 엑셀 항목 (창 [설정] > [엑셀 결과 항목] 탭의 V 와 같은 설정). False 로 하면 그 열이 결과 엑셀에서 빠지고, 굵은 선은 그려지지 않는다.
# 이어쓰기는 기존 결과 파일과 열 구성이 같아야 한다 (다르면 이어쓰지 않고 알려 준다).
REPORT_USE_PERIOD_BORDER = True     # 급유 구간마다 굵은 바깥 선
REPORT_USE_PERIOD_DIST = True       # '구간거리(km)' 열
REPORT_USE_PERIOD_DAYS = True       # '운행일수' 열
REPORT_USE_DEST_COUNT = True        # '목적지(개수)' 열
# 통합 출력의 전체 차량 목록은 메인 화면의 [처리 차량]과 같이 운행거리 엑셀에서 자동으로 읽는다. 아래 목록은 그 파일을 읽지 못할 때만 쓰는 예비 목록이다.
REPORT_VEHICLE_NUMBERS = ['5555', '4614', '4474', '4485', '1799']
# 속도: 일지를 열기 전에 파일 이름·폴더 이름만으로 "확실히 범위 밖"인 파일을 건너뛴다.
#   연도 = 폴더 이름('2026년' 등, 일지 폴더 자신의 이름 포함), 월·일 = 파일 이름('11월13일' / '2026-11-26(4474)'), 차량 = '(4474)' 또는 폴더 이름의 차량번호.
#   연도나 차량을 알 수 없는 파일은 건너뛰지 않고 열어서 일지의 A7 값으로 판단한다. 창의 [옵션]에서도 켜고 끌 수 있다.
REPORT_PREFILTER_BY_PATH = True      # 읽기 시작 / 출력 기간 밖의 날짜인 파일을 열지 않음
REPORT_PREFILTER_VEHICLE = True      # 출력 차량으로 고르지 않은 차량의 파일을 열지 않음
REPORT_PREFILTER_MARGIN_DAYS = 7     # 경계에서 이만큼(일) 여유를 둔다 (이름 날짜와 일지 A7 이 조금 다른 일지를 놓치지 않으려는 안전 폭)
