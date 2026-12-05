# -*- coding: utf-8 -*-
"""logsheet_console.py - 통합 출력 콘솔 실행 (--cli)

[역할] python main.py --cli 로 통합 출력을 창 없이 콘솔에서 실행한다. 저장된 설정을 시작값으로 쓰고, 출력할 차량과 시작일/종료일은 콘솔에서 물어본다(그냥 Enter = 설정값 그대로). 전체 차량 목록은 메인 화면의 [처리 차량]과 같이 운행거리 엑셀에서 자동으로 읽는다.
[이 파일을 고치는 경우] 콘솔에서 묻는 문구나 순서, 콘솔 실행의 종료 코드를 바꿀 때.
[불러다 쓰는 파일] main.py
[이 파일이 부르는 파일] logsheet_config, logsheet_util, logsheet_run, storage, engine(parse_mileage_data), settings
[참고] 통합 출력(차량운행일지 전체 시트 -> 결과 엑셀)의 백엔드이다. 화면(tkinter)은 전혀 모른다. 설정값은 logsheet_config 한 곳(C.이름)에 둔다.
"""
import re
import logsheet_config as C
import settings
from engine import parse_mileage_data
from logsheet_run import apply_options, run_report, snapshot_to_options
from logsheet_util import describe_selection, parse_user_date
from storage import _load_report


def _ask(prompt):
    try:
        return input(prompt)
    except (EOFError, RuntimeError, OSError):
        return None


def _ask_date(prompt, current, default_year):
    while True:
        ans = _ask(prompt)
        if ans is None or not ans.strip():
            return current
        a = ans.strip()
        if a in ("0", "전체", "없음"):
            return None
        d = parse_user_date(a, default_year)
        if d:
            return d
        C.log("  날짜를 알 수 없습니다. 예: 2026-11-01, 20261101, 11-01")


def prompt_selection(vehicles, d_from, d_to, default_year):
    """콘솔에서 출력할 차량과 시작일/종료일을 묻는다. 그냥 Enter 를 치면 설정값 그대로. 반환: (차량 목록 또는 None, 시작일, 종료일)"""
    C.log("\n[출력 선택] 그냥 Enter = 설정값 그대로 (현재: " + describe_selection() + ")")
    C.log("  차량 목록: " + "  ".join(f"{i}){v}" for i, v in enumerate(C.VEHICLE_NUMBERS, 1)))
    ans = _ask("  출력할 차량 (번호 또는 차량번호, 여러 개는 쉼표/공백, 전체=0): ")
    if ans is not None and ans.strip():
        a = ans.strip()
        if a.lower() in ("0", "all", "전체"):
            vehicles = None
        else:
            picked = []
            for tok in re.split(r"[,\s]+", a):
                if not tok:
                    continue
                if tok in C.VEHICLE_NUMBERS:
                    v = tok
                elif tok.isdigit() and len(tok) >= 3:
                    v = tok
                elif tok.isdigit() and 1 <= int(tok) <= len(C.VEHICLE_NUMBERS):
                    v = C.VEHICLE_NUMBERS[int(tok) - 1]
                else:
                    C.log(f"  '{tok}'은(는) 알 수 없어 무시합니다.")
                    continue
                if v not in picked:
                    picked.append(v)
            if picked:
                vehicles = picked
            else:
                C.log("  유효한 차량이 없어 설정값을 유지합니다.")
    d_from = _ask_date("  시작일 (예: 2026-11-01 / 제한 없음=0): ", d_from, default_year)
    d_to = _ask_date("  종료일 (예: 2026-11-25 / 제한 없음=0): ", d_to, default_year)
    return vehicles, d_from, d_to


def _car_list():
    """전체 차량 목록: 메인 화면의 [처리 차량]과 같은 방식으로 운행거리 엑셀에서 읽는다. (main.py 의 sorted(parse_mileage_data(...).keys()))
    읽지 못하면 설정의 예비 목록(REPORT_VEHICLE_NUMBERS)을 쓴다."""
    try:
        cars = sorted(parse_mileage_data(settings.FILES['mileage_file']).keys())
        if cars:
            return cars
        C.log("[안내] 운행거리 파일에 차량이 없어 설정의 예비 차량 목록을 씁니다.")
    except Exception as e:
        C.log(f"[안내] 운행거리 파일에서 차량 목록을 읽지 못해 설정의 예비 차량 목록을 씁니다: {e}")
    return sorted(settings.REPORT_VEHICLE_NUMBERS)


def cli_main():
    """python main.py --cli : 저장된 통합 출력 설정(없으면 기본값)을 시작값으로 삼고, 차량/기간은 콘솔에서 물어 실행한다.
    반환: 종료 코드 (0 정상 / 1 설정 오류 / 2 결과 파일이 열려 있어 저장 못 함)"""
    C.reset_paths_to_default()
    err = apply_options(snapshot_to_options(_load_report(), _car_list()))
    if err:
        C.log(f"[오류] 저장된 통합 출력 설정을 적용하지 못했습니다: {err}")
        C.log("       메인 화면의 [통합 출력]에서 경로와 옵션을 확인해 저장한 뒤 다시 실행하세요.")
        return 1
    C.INTERACTIVE_SELECT = True
    C.PROMPT = prompt_selection
    try:
        run_report()
    finally:
        C.PROMPT = None
        C.INTERACTIVE_SELECT = False
    return 2 if C.LOCKED_OUTPUT else 0
