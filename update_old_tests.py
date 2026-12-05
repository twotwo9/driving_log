# -*- coding: utf-8 -*-
"""update_old_tests.py - 단추/메뉴 이름과 창 구성이 바뀐 것에 맞춰 이전에 받은 시험 파일의 이름과 기대값을 고친다. (프로그램 파일은 건드리지 않음)
고치는 내용
  1) 단추 '화면 설정' -> '설정'  /  화면 설정 창의 메뉴 '구간 조회 창' -> '구간 조회 화면'
  2) 구간 조회 창 맨 윗줄: 안내문 라벨이 없어지고 [사용 설명] 단추가 [운행거리 색 설정] 왼쪽에 생긴 것에 맞춘 기대값
  3) 단추 묶음이 별도 제목줄이 아니라 '차량번호가 있는 줄'(line1) 오른쪽 끝으로 옮겨진 것에 맞춘 기대값
  4) 사용 설명 글에 [저장] 단추 이름이 들어간 것(화면 설정 창의 [확인]/[저장])에 맞춘 기대값
대상: 같은 폴더의 test_period_pins.py, test_km_colors.py, test_km_dialog.py, test_screen_menu.py, test_help_button.py (있는 것만)
      고치기 전 파일은 .bak 으로 남김 (이미 .bak 이 있으면 처음 원본을 그대로 둠). 여러 번 실행해도 안전함.
사용:  python update_old_tests.py
"""
import os, shutil

HERE = os.path.dirname(os.path.abspath(__file__))
RULES = [
    # 1) 이름
    ("'화면 설정'", "'설정'"), ('"화면 설정"', '"설정"'),
    ("'구간 조회 창'", "'구간 조회 화면'"), ('"구간 조회 창"', '"구간 조회 화면"'),
    # 2) 맨 윗줄 안내 라벨 없음 / 단추 3개
    ("'right', ['left']), str(st['sc_pos']))", "'right', []), str(st['sc_pos']))"),
    ("안내문은 왼쪽에 있음", "안내문은 [사용 설명] 단추로 옮김(라벨 없음)"),
    ("'운행거리 색 설정'], ['right', 'right'], ['left'], True, 0)", "'운행거리 색 설정', '사용 설명'], ['right', 'right', 'right'], [], True, 0)"),
    ("'운행거리 색 설정'], ['right', 'right'], 0, True)", "'운행거리 색 설정', '사용 설명'], ['right', 'right', 'right'], 0, True)"),
    # 3) 단추 묶음이 line1 안으로 이동: 더는 맨 윗 grid 줄(0)에 있지 않음
    ("('Frame', True, 0, 0, 'ew', 'right', ['left'])", "('Frame', False, None, None, None, 'right', [])"),
    ("('Frame', True, 0, 0, 'ew', 'right', [])", "('Frame', False, None, None, None, 'right', [])"),
    ("['right', 'right', 'right'], [], True, 0)", "['right', 'right', 'right'], [], True, None)"),
    ("['right', 'right', 'right'], 0, True)", "['right', 'right', 'right'], None, True)"),
    ("['right', 'right', 'right'], 0)", "['right', 'right', 'right'], None)"),
    ("st['lay_rows'][:3] == (True, 'top', 'top')", "st['lay_rows'][:3] == (False, 'left', 'top')"),
    # 4) 사용 설명 글에 나오는 단추 이름 시험: 화면 설정 창의 [저장] 도 허용
    ("existing = st['buttons'] | {'확인'}", "existing = st['buttons'] | {'확인', '저장'}"),
]
TARGETS = ['test_period_pins.py', 'test_km_colors.py', 'test_km_dialog.py', 'test_screen_menu.py', 'test_help_button.py']
total = 0
for name in TARGETS:
    path = os.path.join(HERE, name)
    if not os.path.isfile(path):
        print(f"건너뜀 | {name} (파일 없음)")
        continue
    text = open(path, encoding='utf-8').read()
    new, n = text, 0
    for old, rep in RULES:
        c = new.count(old)
        if c:
            new = new.replace(old, rep)
            n += c
    if n == 0:
        print(f"변경 없음 | {name} (이미 고쳐졌거나 해당 이름이 없음)")
        continue
    if not os.path.exists(path + '.bak'):
        shutil.copy2(path, path + '.bak')
    open(path, 'w', encoding='utf-8').write(new)
    total += n
    print(f"수정 | {name}: {n}곳 (원본은 {name}.bak)")
print(f"끝: 총 {total}곳 수정")
