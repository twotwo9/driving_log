# -*- coding: utf-8 -*-
"""specs.py - 설정 항목 표와 값 변환 (화면·엑셀 없이 쓰는 순수 코드)

[역할] - SETTING_SPECS : 첫 화면(실행 설정 창)에 나오는 항목 표 (이름, 화면에 보일 문구, 종류)
       - UI_SPECS      : 화면 설정 창에 나오는 항목 표
REPORT_SPECS  : 통합 출력 창의 저장 항목 표 (_report_clean 으로 저장된 값을 검사)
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
MAIN_BUTTONS = ['계산 실행', '구간 조회로 입력', '운행거리 고정', '화면 설정', '기본값 복원', '경로 입력', '주유 기록', '일지 작성', '통합 출력', '프로그램 종료', '차량 선택 ▼']
BTN_RENAMED = {'주유기록': '주유 기록', '일지작성': '일지 작성'}          # 단추 이름을 바꾼 것: 예전 이름으로 저장해 둔 색은 새 이름으로 옮겨 읽는다 (storage._init_saved_ui)
BTN_DEFAULT_BG, BTN_DEFAULT_FG = '#F0F0F0', '#000000'
# 다른 창의 단추도 이름(글자)으로 색을 정한다. 메인 화면과 같은 이름이 있어 묶음마다 저장을 따로 한다. (화면 설정 > '단추 색상' 메뉴의 묶음)
#   '운행거리 고정' 묶음 : '운행거리 고정값 입력' 창(ui_pin.ask_pinned_values)   settings.PIN_BUTTON_COLORS    키 'PBTN_BG:'/'PBTN_FG:'  ('삭제'는 입력 줄마다 있는 단추라 모든 줄에 같은 색)
#   '구간 조회로 입력' 묶음: '구간 조회로 고정값 입력' 창(ui_pin 의 구간 조회 창)  settings.PERIOD_BUTTON_COLORS 키 'QBTN_BG:'/'QBTN_FG:'
#   '통합 출력' 묶음     : '차량운행일지 통합 출력' 창(ui_report.py)             settings.REPORT_BUTTON_COLORS 키 'RBTN_BG:'/'RBTN_FG:'  (단추 이름은 단추에 적힌 글자와 같아야 한다)
PIN_BUTTONS = ['구간 조회로 입력', '행 추가', '입력값 전체 지우기', '이전 입력 불러오기', '이전 이력 지우기', '삭제', '뒤로가기', '실행', '프로그램 종료']
PERIOD_BUTTONS = ['조회', '조회 이력 관리', '설정', '운행거리 색 설정', '사용 설명', '기간 조회', '기간 조회 이력 관리', '마지막 처리 조회', '입력한 값 적용', '입력값 전체 지우기', '취소']
REPORT_BUTTONS = ['찾아보기', '저장 위치', '기간 초기화', '날짜 초기화', '▶ 실행', '결과 폴더 열기', '결과 파일 열기', '설정', '💾 설정 저장', '닫기', '작업 취소']
if not isinstance(getattr(settings, 'BUTTON_COLORS', None), dict):
    settings.BUTTON_COLORS = {}
for _b in MAIN_BUTTONS:
    settings.BUTTON_COLORS.setdefault(_b, {})
    settings.BUTTON_COLORS[_b].setdefault('bg', BTN_DEFAULT_BG)
    settings.BUTTON_COLORS[_b].setdefault('fg', BTN_DEFAULT_FG)
for _attr, _names in (('PIN_BUTTON_COLORS', PIN_BUTTONS), ('PERIOD_BUTTON_COLORS', PERIOD_BUTTONS), ('REPORT_BUTTON_COLORS', REPORT_BUTTONS)):
    if not isinstance(getattr(settings, _attr, None), dict):
        setattr(settings, _attr, {})
    for _b in _names:
        getattr(settings, _attr).setdefault(_b, {})
        getattr(settings, _attr)[_b].setdefault('bg', BTN_DEFAULT_BG)
        getattr(settings, _attr)[_b].setdefault('fg', BTN_DEFAULT_FG)

# 메인 화면 표의 컬럼명 줄('항목 / 설정값 / 기본값') 배경색. settings.py 에 MAIN_HEAD_BG 를 적어 두면 그 값이 기본값이 되고, 없으면 아래 값을 쓴다.
# 화면 설정 창의 '메인 화면' 메뉴에서 바꾼다.
if not isinstance(getattr(settings, 'MAIN_HEAD_BG', None), str):
    settings.MAIN_HEAD_BG = '#C1E3FF'

# 메인 화면 맨 위 배너의 그림: 비어 있으면 기존 🚗. 화면 설정 창의 '메인 화면' 메뉴에서 파일을 고른다. (창 제목줄·작업 표시줄 아이콘 car.ico 는 별개)
if not isinstance(getattr(settings, 'BANNER_IMAGE', None), str):
    settings.BANNER_IMAGE = ''
if not isinstance(getattr(settings, 'BANNER_IMAGE_SCALE', None), float):
    settings.BANNER_IMAGE_SCALE = 1.0
if not isinstance(getattr(settings, 'BANNER_TITLE', None), str):          # 배너 그림 오른쪽의 큰 글자 (창 제목줄 글자는 PROGRAM_NAME 그대로)
    settings.BANNER_TITLE = getattr(settings, 'PROGRAM_NAME', 'Driving Log Application')
if not isinstance(getattr(settings, 'BANNER_SUBTITLE', None), str):       # 그 아래 부제목 글자
    settings.BANNER_SUBTITLE = '동대문구청 치수과 출장소'
# 배너 제목·부제목 글자 모양 (크기·굵기·색·위치). 위치는 'w'(왼쪽) / 'center'(가운데) / 'e'(오른쪽)
for _k, _v in (('BANNER_TITLE_SIZE', 21), ('BANNER_TITLE_BOLD', True), ('BANNER_TITLE_COLOR', '#151516'), ('BANNER_TITLE_ALIGN', 'center'),
               ('BANNER_SUB_SIZE', 16), ('BANNER_SUB_BOLD', True), ('BANNER_SUB_COLOR', '#272ADF'), ('BANNER_SUB_ALIGN', 'center'),
               ('BANNER_IMAGE_DX', 0), ('BANNER_IMAGE_DY', 0), ('BANNER_TITLE_FONT', '맑은 고딕'), ('BANNER_SUB_FONT', '맑은 고딕'), ('BANNER_TITLE_DX', 0), ('BANNER_TITLE_DY', 0), ('BANNER_SUB_DX', 0), ('BANNER_SUB_DY', 0)):         # DX/DY: 좌우·상하로 더 옮기는 거리(px)
    if not isinstance(getattr(settings, _k, None), type(_v)) or isinstance(getattr(settings, _k, None), bool) != isinstance(_v, bool):
        setattr(settings, _k, _v)

# 화면 색(다크 모드 / 창 배경색): 화면 설정 창의 '다크모드' 메뉴에서 바꾼다. 적용은 winutil._apply_theme.
# 밝은 색이 모두 기본값(시스템 기본색)이고 다크 모드가 꺼져 있으면 아무것도 바꾸지 않는다. settings.py 에 같은 이름으로 적어 두면 그 값이 기본값이 된다.
_THEME_SETTING_DEFAULTS = [
    ('DARK_MODE', False),
    ('DARK_BG', '#2B2B2B'), ('DARK_FG', '#E6E6E6'), ('DARK_INPUT_BG', '#3C3C3C'), ('DARK_INPUT_FG', '#F0F0F0'),
    ('DARK_BUTTON_BG', '#4A4A4A'), ('DARK_BUTTON_FG', '#F0F0F0'), ('DARK_SELECT_BG', '#3E6FB0'),
    ('DARK_SELECT_FG', '#FFFFFF'), ('DARK_EDGE', '#606060'), ('DARK_DISABLED_FG', '#808080'),
    ('DARK_HEADING_BG', '#4A4A4A'), ('DARK_HEADING_FG', '#F0F0F0'),
    ('DARK_TAB_BG', '#4A4A4A'), ('DARK_TAB_FG', '#F0F0F0'), ('DARK_TAB_SELECT_BG', '#3C3C3C'), ('DARK_TAB_SELECT_FG', '#F0F0F0'),
    ('DARK_SCROLL_BG', '#4A4A4A'),
    ('THEME_BG', '#F0F0F0'), ('THEME_FG', '#000000'), ('THEME_INPUT_BG', '#FFFFFF'), ('THEME_INPUT_FG', '#000000'),
    ('THEME_BUTTON_BG', '#F0F0F0'), ('THEME_BUTTON_FG', '#000000'), ('THEME_SELECT_BG', '#0078D7'),
]
for _k, _v in _THEME_SETTING_DEFAULTS:
    if not isinstance(getattr(settings, _k, None), type(_v)):
        setattr(settings, _k, _v)


# (키, 화면에 보일 이름, 종류, 탭)  종류: ('px', 보기목록) / ('float', 보기목록, 최소, 최대) / ('map', [(이름, 값)...]) / ('color',) / ('fontsize', 보기목록)
_BANNER_BOLD = [('굵게', True), ('보통', False)]
_BANNER_ALIGN = [('가운데', 'center'), ('왼쪽', 'w'), ('오른쪽', 'e')]
_BANNER_FONTS = ['맑은 고딕', '굴림', '돋움', '바탕', '궁서', '나눔고딕', '나눔명조', '나눔스퀘어', 'Malgun Gothic', 'Segoe UI', 'Arial', 'Times New Roman', 'Consolas']
_BANNER_MOVE = [-100, -50, -20, -10, 0, 10, 20, 50, 100]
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
    ('BANNER_IMAGE',              '배너 그림 파일 (비우면 기본 🚗 그림)', ('path',), '메인 화면'),
    ('BANNER_IMAGE_SCALE',        '배너 그림 크기 배율 (1.0 = 기본)',    ('float', [0.5, 0.8, 1.0, 1.2, 1.5, 2.0], 0.3, 3.0), '메인 화면'),
    ('BANNER_IMAGE_DX',           '그림 좌우 이동 (px, 음수=왼쪽 / 양수=오른쪽)', ('sint', _BANNER_MOVE), '메인 화면'),
    ('BANNER_IMAGE_DY',           '그림 상하 이동 (px, 음수=위 / 양수=아래)',     ('sint', _BANNER_MOVE), '메인 화면'),
    ('BANNER_TITLE',              '제목 문구 (그림 오른쪽 큰 글자, 비우면 표시 안 함)', ('text',), '메인 화면'),
    ('BANNER_TITLE_FONT',         '제목 글꼴',                         ('font', _BANNER_FONTS), '메인 화면'),
    ('BANNER_TITLE_SIZE',         '제목 글자 크기',                    ('fontsize', [14, 16, 18, 21, 24, 28, 32, 36]), '메인 화면'),
    ('BANNER_TITLE_BOLD',         '제목 글자 굵기',                    ('map', _BANNER_BOLD), '메인 화면'),
    ('BANNER_TITLE_COLOR',        '제목 글자 색',                      ('color',), '메인 화면'),
    ('BANNER_TITLE_ALIGN',        '제목 위치 (그림 포함)',              ('map', _BANNER_ALIGN), '메인 화면'),
    ('BANNER_TITLE_DX',           '제목 좌우 이동 (px, 음수=왼쪽 / 양수=오른쪽)', ('sint', _BANNER_MOVE), '메인 화면'),
    ('BANNER_TITLE_DY',           '제목 상하 이동 (px, 음수=위 / 양수=아래)',     ('sint', _BANNER_MOVE), '메인 화면'),
    ('BANNER_SUBTITLE',           '부제목 문구 (제목 아래 글자, 비우면 표시 안 함)',   ('text',), '메인 화면'),
    ('BANNER_SUB_FONT',           '부제목 글꼴',                        ('font', _BANNER_FONTS), '메인 화면'),
    ('BANNER_SUB_SIZE',           '부제목 글자 크기',                   ('fontsize', [10, 12, 14, 16, 18, 21, 24, 28]), '메인 화면'),
    ('BANNER_SUB_BOLD',           '부제목 글자 굵기',                   ('map', _BANNER_BOLD), '메인 화면'),
    ('BANNER_SUB_COLOR',          '부제목 글자 색',                     ('color',), '메인 화면'),
    ('BANNER_SUB_ALIGN',          '부제목 위치',                       ('map', _BANNER_ALIGN), '메인 화면'),
    ('BANNER_SUB_DX',             '부제목 좌우 이동 (px, 음수=왼쪽 / 양수=오른쪽)', ('sint', _BANNER_MOVE), '메인 화면'),
    ('BANNER_SUB_DY',             '부제목 상하 이동 (px, 음수=위 / 양수=아래)',     ('sint', _BANNER_MOVE), '메인 화면'),
    ('DARK_MODE'           , '다크 모드 (모든 창을 어두운 색으로)', ('map', _YES_NO), '다크모드'),
    ('DARK_BG'             , '창 배경색', ('color',), '다크모드'),
    ('DARK_FG'             , '창 글자색', ('color',), '다크모드'),
    ('DARK_INPUT_BG'       , '입력칸·목록·표 배경색', ('color',), '다크모드'),
    ('DARK_INPUT_FG'       , '입력칸·목록·표 글자색', ('color',), '다크모드'),
    ('DARK_BUTTON_BG'      , '단추 기본 배경색 (단추 색상으로 따로 정한 단추는 제외)', ('color',), '다크모드'),
    ('DARK_BUTTON_FG'      , '단추 기본 글자색', ('color',), '다크모드'),
    ('DARK_SELECT_BG'      , '선택·강조 배경색 (선택한 칸, 눌린 단추)', ('color',), '다크모드'),
    ('DARK_SELECT_FG'      , '선택·강조 글자색', ('color',), '다크모드'),
    ('DARK_EDGE'           , '테두리·구분선 색', ('color',), '다크모드'),
    ('DARK_DISABLED_FG'    , '비활성(쓸 수 없는) 글자색', ('color',), '다크모드'),
    ('DARK_HEADING_BG'     , '표 머리글 배경색', ('color',), '다크모드'),
    ('DARK_HEADING_FG'     , '표 머리글 글자색', ('color',), '다크모드'),
    ('DARK_TAB_BG'         , '선택하지 않은 탭 배경색', ('color',), '다크모드'),
    ('DARK_TAB_FG'         , '선택하지 않은 탭 글자색', ('color',), '다크모드'),
    ('DARK_TAB_SELECT_BG'  , '선택한 탭 배경색', ('color',), '다크모드'),
    ('DARK_TAB_SELECT_FG'  , '선택한 탭 글자색', ('color',), '다크모드'),
    ('DARK_SCROLL_BG'      , '스크롤바 색', ('color',), '다크모드'),
    ('THEME_BG'            , '창 배경색', ('color',), '다크모드'),
    ('THEME_FG'            , '창 글자색', ('color',), '다크모드'),
    ('THEME_INPUT_BG'      , '입력칸·목록·표 배경색', ('color',), '다크모드'),
    ('THEME_INPUT_FG'      , '입력칸·목록·표 글자색', ('color',), '다크모드'),
    ('THEME_BUTTON_BG'     , '단추 기본 배경색 (단추 색상으로 따로 정한 단추는 제외)', ('color',), '다크모드'),
    ('THEME_BUTTON_FG'     , '단추 기본 글자색', ('color',), '다크모드'),
    ('THEME_SELECT_BG'     , '선택·강조 배경색', ('color',), '다크모드'),




    ('LOG_WINDOW_WIDTH',          '가로 크기 (px, 0=메인 화면과 같게)',   ('px', _PX_W), '현황 화면'),
    ('LOG_WINDOW_HEIGHT',         '세로 크기 (px, 0=메인 화면과 같게)',   ('px', _PX_H), '현황 화면'),
    ('LOG_WINDOW_MIN_SIZE[0]',    '최소 가로 (px)',                     ('px', [600, 800, 900, 1000, 1100, 1200]), '현황 화면'),
    ('LOG_WINDOW_MIN_SIZE[1]',    '최소 세로 (px)',                     ('px', [400, 600, 700, 800, 900, 1000]), '현황 화면'),
    ('LOG_WINDOW_RESIZABLE',      '창 크기 조절',                       ('map', [('조절 가능', True), ('고정 (조절 불가)', False)]), '현황 화면'),
    ('CENTER_LOG_WINDOW',         '크기를 따로 정했을 때 메인 화면 좌우 중앙에 맞추기', ('map', _YES_NO), '현황 화면'),
    ('LOG_BG',                    '배경색',                             ('color',), '현황 화면'),
    ('LOG_FG',                    '기본 글자색',                        ('color',), '현황 화면'),
    ('TAG:err',                   '[오류] 줄 글자색',                   ('color',), '현황 화면'),
    ('TAG:warn',                  '[경고] 줄 글자색',                   ('color',), '현황 화면'),
    ('TAG:info',                  '[안내] 줄 글자색',                   ('color',), '현황 화면'),
    ('TAG:ok',                    '성공·업데이트 완료 줄 글자색',       ('color',), '현황 화면'),
    ('TAG:car',                   '현황 창 차량 작업 진입 줄 글자색',         ('color',), '현황 화면'),
    ('TAG_CAR_FONT_SIZE',         '현황 창 작업 진입 줄 글자 크기',      ('fontsize', [10, 11, 12, 13, 14, 15, 16, 18, 20, 22, 24]), '현황 화면'),
    ('TAG:nodate',                '[날짜미인식] 줄 글자색',             ('color',), '현황 화면'),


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
    ('PIN_KM_T5',                 '현재 운행거리 5단계 기준 (km 이상, 0=사용 안 함)', ('px', _PIN_KM_LIST), '구간 조회 화면'),
    ('PIN_KM_C5',                 '현재 운행거리 5단계 배경색 (보라)',                 ('color',), '구간 조회 화면'),
    ('PIN_KM_T6',                 '현재 운행거리 6단계 기준 (km 이상, 0=사용 안 함)', ('px', _PIN_KM_LIST), '구간 조회 화면'),
    ('PIN_KM_C6',                 '현재 운행거리 6단계 배경색 (짙은 회색)',             ('color',), '구간 조회 화면'),
]
for _b in MAIN_BUTTONS:                                    # '단추 색상' 메뉴: 메인 화면 단추마다 배경색·글자색 (화면은 ui_screen.py 가 한 줄에 둘씩 보여 준다)
    UI_SPECS.append((f'BTN_BG:{_b}', f'{_b} 배경색', ('color',), '단추 색상'))
    UI_SPECS.append((f'BTN_FG:{_b}', f'{_b} 글자색', ('color',), '단추 색상'))
for _b in PIN_BUTTONS:                                     # '단추 색상' 메뉴의 '운행거리 고정' 묶음
    UI_SPECS.append((f'PBTN_BG:{_b}', f'[운행거리 고정] {_b} 배경색', ('color',), '단추 색상'))
    UI_SPECS.append((f'PBTN_FG:{_b}', f'[운행거리 고정] {_b} 글자색', ('color',), '단추 색상'))
for _b in PERIOD_BUTTONS:                                  # '단추 색상' 메뉴의 '구간 조회로 입력' 묶음
    UI_SPECS.append((f'QBTN_BG:{_b}', f'[구간 조회로 입력] {_b} 배경색', ('color',), '단추 색상'))
    UI_SPECS.append((f'QBTN_FG:{_b}', f'[구간 조회로 입력] {_b} 글자색', ('color',), '단추 색상'))
for _b in REPORT_BUTTONS:                                  # '단추 색상' 메뉴의 '통합 출력' 묶음
    UI_SPECS.append((f'RBTN_BG:{_b}', f'[통합 출력] {_b} 배경색', ('color',), '단추 색상'))
    UI_SPECS.append((f'RBTN_FG:{_b}', f'[통합 출력] {_b} 글자색', ('color',), '단추 색상'))


_UI_DEFAULTS = {}      # 코드에 적힌 원래 값 (처음 한 번만 기억)


UI_INLINE = {'FONT_FOLLOW_WINDOW_SIZE': 'MAIN_WINDOW_RESIZABLE', 'MAIN_ALWAYS_ON_TOP': 'CENTER_MAIN_WINDOW'}   # {체크로 표시할 항목: 그 체크를 함께 놓을 줄의 항목}


# 같은 메뉴(탭) 안에서 항목 묶음을 가르는 구분선: {이 항목 바로 위에 선을 긋는다: 선 아래에 보일 작은 제목}
#   '구간 조회 화면' 메뉴: 원래 있던 창 크기·색상 항목과 나중에 추가된 '현재 운행거리' 색 항목을 구분한다.
UI_SEPARATORS = {'BANNER_IMAGE': "배너 그림  (메인 화면 맨 위 그림 · 창 제목줄 아이콘은 그대로)", 'BANNER_TITLE': "배너 제목  (그림 오른쪽 큰 글자)", 'BANNER_SUBTITLE': "배너 부제목  (제목 아래 글자)", 'LOG_BG': "색상·글자  (처리 현황 창 로그의 바탕색·글자색)", 'DARK_MODE': "다크 모드  (켜면 모든 창에 적용 · 색을 따로 정한 단추·배너·로그 창은 그대로)", 'DARK_BG': "다크 모드 색  (다크 모드를 켰을 때 쓰는 기본 색)", 'DARK_SELECT_FG': "다크 모드 세부 색  (선택 글자·테두리·표 머리글·탭·스크롤바)", 'THEME_BG': "창 색  (다크 모드를 끄면 쓰는 색 · 기본값은 시스템 기본색이라 아무것도 바꾸지 않음)", 'PIN_KM_T1': "현재 운행거리(km) 칸 색  (기준값 이상이면 단계별 색, 글자색은 자동)"}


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
    if key.startswith(('RBTN_BG:', 'RBTN_FG:')):
        return settings.REPORT_BUTTON_COLORS[key[8:]]['bg' if key.startswith('RBTN_BG:') else 'fg']
    if key.startswith(('PBTN_BG:', 'PBTN_FG:')):
        return settings.PIN_BUTTON_COLORS[key[8:]]['bg' if key.startswith('PBTN_BG:') else 'fg']
    if key.startswith(('QBTN_BG:', 'QBTN_FG:')):
        return settings.PERIOD_BUTTON_COLORS[key[8:]]['bg' if key.startswith('QBTN_BG:') else 'fg']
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
    if key.startswith(('RBTN_BG:', 'RBTN_FG:')):
        settings.REPORT_BUTTON_COLORS[key[8:]]['bg' if key.startswith('RBTN_BG:') else 'fg'] = val
        return
    if key.startswith(('PBTN_BG:', 'PBTN_FG:')):
        settings.PIN_BUTTON_COLORS[key[8:]]['bg' if key.startswith('PBTN_BG:') else 'fg'] = val
        return
    if key.startswith(('QBTN_BG:', 'QBTN_FG:')):
        settings.PERIOD_BUTTON_COLORS[key[8:]]['bg' if key.startswith('QBTN_BG:') else 'fg'] = val
        return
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
    if k in ('path', 'text'):
        return []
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
    if k == 'sint':                                                  # 음수도 되는 정수 (옮기는 거리 px)
        if not re.fullmatch(r'[+-]?[0-9]+', t):
            raise ValueError("정수로 입력하세요. (예: -20, 0, 30)")
        v = int(t)
        if not -500 <= v <= 500:
            raise ValueError("-500 ~ 500 사이로 입력하세요.")
        return v
    if k == 'font':                                                  # 글꼴 이름: 목록에서 고르거나 직접 입력. 비우면 맑은 고딕
        if len(t) > 60 or '\n' in str(text):
            raise ValueError("글꼴 이름은 한 줄, 60자 이내로 입력하세요.")
        return t or '맑은 고딕'
    if k == 'text':                                                  # 자유 글자 칸 (한 줄, 비워도 됨)
        if '\n' in str(text) or '\r' in str(text):
            raise ValueError("한 줄로 입력하세요.")
        if len(t) > 60:
            raise ValueError("60자 이내로 입력하세요.")
        return t
    if k == 'path':                                                  # 그림 파일 경로: 비우면 기본 그림
        t = t.strip('"')
        if t:
            import os
            if os.path.splitext(t)[1].lower() not in ('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.ico', '.webp'):
                raise ValueError("그림 파일(png, jpg, gif, bmp, ico, webp)을 고르세요.")
            if not os.path.isfile(t) and not os.path.isfile(os.path.join(getattr(settings, '_app_dir', lambda: '')(), t)):
                raise ValueError(f"파일을 찾을 수 없습니다: {t}")
        return t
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
    if kind[0] in ('path', 'text', 'font'):
        return str(text)                                             # 저장된 경로는 파일이 지금 없어도 그대로 받는다 (배너를 만들 때 없으면 기본 그림)
    if kind[0] == 'map':
        for _lab, v in kind[1]:
            if str(v) == str(text):
                return v
        raise ValueError(f"저장된 값 {text!r} 을(를) 알 수 없습니다.")
    return _ui_from_text(kind, text)


# ================================================================
# 14-3. 통합 출력 창 (저장된 설정 '_report' 구역의 항목 표)
# ================================================================
# (키, 이름, 종류) - 종류: text(글자) / digits(숫자 글자 또는 빈칸) / strlist(글자 목록) / strlist3(글자 3개) / intlist2(정수 2개) /
#                         boolmap(이름 -> 예/아니오) / intmap(이름 -> 정수) / style(제목 글꼴) / hex(RRGGBB 또는 없음) / hexmap(이름 -> RRGGBB) / size(정수 2개 또는 없음) / bool
# 차량 목록은 저장하지 않는다(운행거리 엑셀에서 자동으로 읽음). 'vehlist' 는 예전 저장값을 경고 없이 받아 주기 위해서만 남겼다(쓰이지 않음).
REPORT_SPECS = [
    ('target', '일지 폴더', 'text'),
    ('output', '결과 파일', 'text'),
    ('mode', '출력 방식', 'text'),
    ('start_year', '읽기 시작 연도', 'digits'),
    ('start_month', '읽기 시작 월', 'digits'),
    ('start_day', '읽기 시작 일', 'digits'),
    ('year_range', '연도 선택 목록의 범위(첫 연도, 마지막 연도)', 'intlist2'),
    ('datecell', '날짜 칸', 'text'),
    ('sep', '목적지 구분자', 'text'),
    ('vehlist', '차량번호 목록(예전 값)', 'text'),
    ('selected', '출력할 차량(체크)', 'strlist'),
    ('from', '출력 시작 날짜(연,월,일)', 'strlist3'),
    ('to', '출력 종료 날짜(연,월,일)', 'strlist3'),
    ('bools', '읽기·합치기·속도 옵션', 'boolmap'),
    ('mark_incomplete', '일지 부족 구간 색 표시 사용', 'bool'),
    ('color', '일지 부족 구간 색', 'text'),
    ('custom_hex', '사용자 지정 색', 'hex'),
    ('excel_opts', '엑셀 결과 항목(굵은 선·열 사용)', 'boolmap'),
    ('options_locked', '옵션 잠금', 'bool'),
    ('col_widths', '열 너비', 'intmap'),
    ('title_style', '구역 제목 스타일', 'style'),
    ('border_colors', '구역 테두리 색(구역별 RRGGBB)', 'hexmap'),
    ('border_widths', '구역 테두리 굵기(구역별 px)', 'intmap'),
    ('log_style', '현황 로그 창 색(배경·글씨)', 'style'),
    ('win_size', '통합 출력 창 크기(가로, 세로)', 'size'),
    ('mark_last_row', '마지막 행 색 표시 사용', 'bool'),
    ('last_row_hex', '마지막 행 색', 'hex'),
    ('settings_win_size', '[설정] 창 크기(가로, 세로)', 'size'),               # 통합 출력 [설정] 창을 늘리거나 줄인 크기 (다음에도 그 크기로 연다)
    ('settings_border', '[설정] 창 구역 상자 선(공통 색·굵기)', 'borderset'),   # {'color': RRGGBB 또는 None, 'width': 1~8}
]


def _report_clean(raw):
    """저장된 통합 출력 설정 raw 를 항목 표(REPORT_SPECS)대로 검사한다. 반환: (올바른 항목만 담은 사전, [(키, 이유), ...])
    표에 없는 키와 모양이 틀린 값은 버린다. (화면을 열 때 코드 기본값이 대신 쓰인다)"""
    kinds = {k: kind for k, _l, kind in REPORT_SPECS}
    ok, bad = {}, []
    if not isinstance(raw, dict):
        return ok, [('_report', '사전이 아님')]
    for k, v in raw.items():
        kind = kinds.get(k)
        good = False
        if kind is None:
            bad.append((k, '알 수 없는 항목'))
            continue
        if kind == 'text':
            good = isinstance(v, str)
        elif kind == 'digits':
            good = isinstance(v, str) and (v == '' or v == '전체' or v.isdigit())
        elif kind == 'bool':
            good = isinstance(v, bool)
        elif kind == 'strlist':
            good = isinstance(v, list) and all(isinstance(x, str) for x in v)
        elif kind == 'strlist3':
            good = isinstance(v, list) and len(v) == 3 and all(isinstance(x, str) for x in v)
        elif kind == 'intlist2':
            good = isinstance(v, list) and len(v) == 2 and all(isinstance(x, int) and not isinstance(x, bool) for x in v) and v[0] <= v[1]
        elif kind == 'boolmap':
            good = isinstance(v, dict) and all(isinstance(a, str) and isinstance(b, bool) for a, b in v.items())
        elif kind == 'intmap':
            good = isinstance(v, dict) and all(isinstance(a, str) and isinstance(b, int) and not isinstance(b, bool) for a, b in v.items())
        elif kind == 'hex':
            good = v is None or (isinstance(v, str) and re.fullmatch(r'[0-9A-Fa-f]{6}', v) is not None)
        elif kind == 'hexmap':
            good = isinstance(v, dict) and all(isinstance(a, str) and isinstance(b, str) and re.fullmatch(r'[0-9A-Fa-f]{6}', b.lstrip('#')) for a, b in v.items())
        elif kind == 'size':
            good = v is None or (isinstance(v, list) and len(v) == 2 and all(isinstance(x, int) and not isinstance(x, bool) and x > 0 for x in v))
        elif kind == 'borderset':
            good = (isinstance(v, dict)
                    and (v.get('color') is None or (isinstance(v.get('color'), str) and re.fullmatch(r'[0-9A-Fa-f]{6}', v['color'].lstrip('#')) is not None))
                    and ('width' not in v or (isinstance(v['width'], int) and not isinstance(v['width'], bool) and 1 <= v['width'] <= 8)))
        elif kind == 'style':
            good = (isinstance(v, dict)
                    and all(isinstance(v[c], str) and re.fullmatch(r'[0-9A-Fa-f]{6}', v[c].lstrip('#')) for c in ('bg', 'fg') if c in v)
                    and (v.get('size') is None or (isinstance(v.get('size'), int) and not isinstance(v.get('size'), bool)))
                    and ('bold' not in v or isinstance(v['bold'], bool)))
        if good:
            ok[k] = v
        else:
            bad.append((k, '값의 모양이 맞지 않음'))
    return ok, bad
