# -*- coding: utf-8 -*-
"""test_sidecar_paths.py - 처리 로그 경로를 바꿀 때 JSON 파일들이 같은 폴더에 모이는지 확인한다.
(경로설정 / 고정값 이력 / 실행날짜 이력 / 구간 조회 이력 / 기간 조회 이력 / 마지막 처리 기록 + 처리 로그)
사용: python test_sidecar_paths.py (settings.py, storage.py 와 같은 폴더에서 실행)
안전: 임시 폴더만 사용하며 실제 설정/로그/이력 파일은 건드리지 않는다.
"""
import json, os, shutil, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import settings, storage
NAMES = [settings.PATH_CONFIG_NAME, settings.PINNED_HISTORY_NAME, storage.RUN_DATE_HISTORY_NAME, storage.PERIOD_QUERY_HISTORY_NAME, storage.RANGE_QUERY_HISTORY_NAME, storage.LAST_RUN_NAME]
RESULTS = []
def check(label, ok, detail=''):
    RESULTS.append(bool(ok)); print(('통과' if ok else '실패') + ' | ' + label, detail)
def dump(path, data): json.dump(data, open(path, 'w', encoding='utf-8'))
def load(path): return json.load(open(path, encoding='utf-8'))

root = tempfile.mkdtemp(); old = os.path.join(root, 'old'); new = os.path.join(root, 'new'); third = os.path.join(root, 'third'); coll = os.path.join(root, 'coll')
for d in (old, new, coll): os.makedirs(d)
save = (dict(settings.FILES), settings.TARGET_BASE_DIR, settings.PATH_CONFIG_FILE, dict(settings._CODE_PATHS))
QUERY = {'1799': {'2026-10-10': {'start': '2026-10-08', 'end': '2026-10-15', 'when': '2026-11-09 09:00'}}}
RANGE = {'1799': {'2026-10-01~2026-10-16': {'start': '2026-10-01', 'end': '2026-10-16', 'when': '2026-11-09 09:00'}}}
LAST = {'when': '2026-11-10 10:20', 'items': [{'car': '1799', 'start': '2026-10-01', 'end': '2026-10-08'}]}
try:
    settings.FILES['log_file'] = os.path.join(old, 'log.json')
    settings.PATH_CONFIG_FILE = os.path.join(old, settings.PATH_CONFIG_NAME)
    settings._CODE_PATHS['log_file'] = os.path.join(old, 'log.json')
    dump(settings.PATH_CONFIG_FILE, {'log_file': os.path.join(new, 'log.json'), '_ui': {'LOG_BG': '#123456'}})
    dump(os.path.join(old, settings.PINNED_HISTORY_NAME), {'1799': {'2026-10-14': 7}})
    dump(os.path.join(old, storage.RUN_DATE_HISTORY_NAME), {'1799': {'2026-10-14': '2026-11-05 12:00'}})
    dump(os.path.join(old, storage.PERIOD_QUERY_HISTORY_NAME), QUERY)
    dump(os.path.join(old, storage.RANGE_QUERY_HISTORY_NAME), RANGE)
    dump(os.path.join(old, storage.LAST_RUN_NAME), LAST)
    dump(os.path.join(new, 'log.json'), {'1799': ['a_to_b']})                 # 새 폴더에 이미 있는 처리 로그(사용자가 고른 파일)
    storage._apply_saved_paths()
    check('저장된 처리 로그 경로가 적용됨', settings.FILES['log_file'] == os.path.join(new, 'log.json'))
    check('설정/고정값/실행날짜/구간조회/기간조회/마지막처리 JSON 과 처리 로그가 같은 폴더에 있음', all(os.path.isfile(os.path.join(new, n)) for n in NAMES + ['log.json']))
    check('이력 내용 보존', storage.load_pinned_history() == {'1799': {'2026-10-14': 7}} and storage.load_run_date_history() == {'1799': {'2026-10-14': '2026-11-05 12:00'}} and storage.load_period_query_history() == QUERY and storage.load_range_query_history() == RANGE and storage.load_last_run() == {'when': '2026-11-10 10:20', 'items': [('1799', '2026-10-01', '2026-10-08')]})
    check('처리 로그 내용 보존', load(os.path.join(new, 'log.json')) == {'1799': ['a_to_b']})
    check('화면 설정(_ui)도 읽힘', storage._read_config().get('_ui') == {'LOG_BG': '#123456'})
    storage._set_paths({'log_file': os.path.join(third, 'log.json')})
    check('경로 입력으로 로그 위치를 바꿔도 보조 JSON 들이 함께 이동', all(os.path.isfile(os.path.join(third, n)) for n in NAMES))
    check('이동 후 이력 읽기 유지', storage.load_pinned_history() == {'1799': {'2026-10-14': 7}} and storage.load_period_query_history() == QUERY and storage.load_range_query_history() == RANGE and storage.load_last_run()['when'] == '2026-11-10 10:20')
    storage._write_config({'_ui': {'LOG_BG': '#ABCDEF'}, '_settings': {'DRY_RUN': '예'}, 'log_file': os.path.join(third, 'log.json')})
    active, stable = load(os.path.join(third, settings.PATH_CONFIG_NAME)), load(settings.PATH_CONFIG_FILE)
    check('화면/실행 설정은 새 로그 폴더, 경로 연결 정보는 안정 위치', active.get('_ui') == {'LOG_BG': '#ABCDEF'} and stable.get('log_file') == os.path.join(third, 'log.json'))
    dump(os.path.join(third, settings.PINNED_HISTORY_NAME), {'old': 1}); dump(os.path.join(coll, settings.PINNED_HISTORY_NAME), {'new': 1})
    storage._migrate_sidecars(os.path.join(third, 'log.json'), os.path.join(coll, 'log.json'))
    check('새 폴더에 같은 이름이 있으면 덮어쓰지 않음', load(os.path.join(third, settings.PINNED_HISTORY_NAME)) == {'old': 1} and load(os.path.join(coll, settings.PINNED_HISTORY_NAME)) == {'new': 1})
finally:
    settings.FILES.clear(); settings.FILES.update(save[0]); settings.TARGET_BASE_DIR = save[1]; settings.PATH_CONFIG_FILE = save[2]
    settings._CODE_PATHS.clear(); settings._CODE_PATHS.update(save[3]); shutil.rmtree(root, ignore_errors=True)
print('결과:', '모두 통과' if all(RESULTS) else '확인 필요', f'({sum(RESULTS)}/{len(RESULTS)})')
sys.exit(0 if all(RESULTS) else 1)
