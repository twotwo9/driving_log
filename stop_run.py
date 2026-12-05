# -*- coding: utf-8 -*-
"""stop_run.py - 처리 현황 창의 [중단] 단추가 쓰는 '구간 단위 중단' 장치

[역할] 실행 중 [중단]을 누르면 지금 처리 중인 구간(주유 주기)은 끝까지 마치고, 그다음 구간부터는 하지 않고 멈춘다.
       - request()   : 처리 현황 창의 [중단] 단추가 부른다 (중단 요청 표시)
       - clear()     : 처리를 시작할 때(현황 창을 열 때) 요청 표시를 지운다
       - requested() : 중단을 요청했는가 / triggered() : 실제로 구간을 건너뛰어 중단했는가
       - install()   : engine.update_existing_logs(구간 하나를 처리하는 함수)를 한 번 감싼다.
                        중단 요청이 있으면 다음 구간부터 원래 함수를 부르지 않고 STOP_STATUS 를 돌려준다.
                        engine.run 은 'ok' 가 아닌 상태를 받으면 "[중단] ... 이후 구간은 다음 실행으로 넘깁니다" 를 출력하고 그 차량의 반복을 끝내므로,
                        engine.py / main.py 를 고치지 않고도 구간 경계에서 멈출 수 있다. (이미 끝난 구간은 로그에 저장돼 있어 다음 실행에서 이어서 처리된다)
[이 파일을 고치는 경우] 중단 방식이나 문구를 바꿀 때.
[불러다 쓰는 파일] ui_log.py
[이 파일이 부르는 파일] engine.py (install 할 때만)
"""
STOP_STATUS = '사용자 중단'          # engine.run 의 처리 상태 문구로 그대로 출력된다: "[중단] 구간 상태=사용자 중단: 차량 ..."
_STATE = {'requested': False, 'triggered': False}


def request():
    _STATE['requested'] = True


def clear():
    _STATE['requested'] = False
    _STATE['triggered'] = False


def requested():
    return _STATE['requested']


def triggered():
    return _STATE['triggered']


def install():
    """engine.update_existing_logs 를 한 번만 감싼다. 성공(이미 감싸져 있어도)하면 True, engine 을 불러올 수 없으면 False."""
    try:
        import engine
    except Exception:
        return False
    cur = getattr(engine, 'update_existing_logs', None)
    if cur is None:
        return False
    if getattr(cur, '_stop_wrapped', False):
        return True

    def wrapper(*args, **kwargs):
        if _STATE['requested']:
            if not _STATE['triggered']:
                _STATE['triggered'] = True
                print("\n[안내] 중단 요청에 따라 여기서 멈춥니다. 이미 끝난 구간은 저장되어 있고, 남은 구간은 다음 실행에서 이어서 처리됩니다.")
            return STOP_STATUS
        return cur(*args, **kwargs)

    wrapper._stop_wrapped = True
    wrapper.__wrapped__ = cur
    engine.update_existing_logs = wrapper
    return True
