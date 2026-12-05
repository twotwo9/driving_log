# -*- coding: utf-8 -*-
"""run_all_tests.py - 단계별 시험(test_step1.py ~ test_step6.py)과 새 기능 시험을 한 번에 돌려 결과를 요약한다.
사용:  python run_all_tests.py 원본파일.py
※ test_step 시험은 "분리 전 원본과 같은가"를 비교한다. 창 아이콘(🚗)·이모지 없는 제목·실행구간 날짜 잠금/이력은 원본에 없던 새 기능이라,
   이 시험들은 환경변수 DRIVINGLOG_ORIGINAL_UI=1 로 새 기능을 끄고 원본과 같은 모양으로 비교한다.
   새 기능 자체는 test_app_icon.py / test_force_date_lock.py / test_date_history.py / test_sidecar_paths.py / test_period_pins.py / test_excel_return.py / test_last_run.py 가 따로(새 기능을 켠 채로) 확인한다.
"""
import glob, os, subprocess, sys

here = os.path.dirname(os.path.abspath(__file__))
orig = sys.argv[1] if len(sys.argv) > 1 else input('원본 파일 경로: ').strip().strip('"')
FEATURE_TESTS = ('test_app_icon.py', 'test_force_date_lock.py', 'test_date_history.py', 'test_sidecar_paths.py', 'test_period_pins.py', 'test_excel_return.py', 'test_last_run.py')            # 원본 파일 없이, 새 기능을 켠 채로 도는 시험
tests = sorted(glob.glob(os.path.join(here, 'test_step*.py'))) + [os.path.join(here, n) for n in FEATURE_TESTS if os.path.exists(os.path.join(here, n))]
if not tests:
    print('시험 파일(test_step*.py)이 없습니다.'); sys.exit(1)
fails = []
for t in tests:
    name = os.path.basename(t)
    feature = name in FEATURE_TESTS
    env = {k: v for k, v in os.environ.items() if k not in ('DRIVINGLOG_ORIGINAL_UI', 'DRIVINGLOG_NO_ICON')}
    if not feature:
        env['DRIVINGLOG_ORIGINAL_UI'] = '1'
    args = [sys.executable, t] if feature else [sys.executable, t, orig]
    r = subprocess.run(args, capture_output=True, text=True, encoding='utf-8', errors='replace', cwd=here, env=env)
    last = [l for l in r.stdout.strip().splitlines() if l.strip()][-1:] or ['(출력 없음)']
    ok = r.returncode == 0 and ('통과' in ' '.join(last))
    print(f"{'통과' if ok else '확인 필요'} | {name} | {last[0].strip()}")
    if not ok:
        fails.append(name)
        print((r.stdout + r.stderr)[-800:])
print('\n전체 결과:', '모두 통과' if not fails else '확인 필요: ' + ', '.join(fails))
sys.exit(1 if fails else 0)
