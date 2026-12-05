# -*- coding: utf-8 -*-
"""통합 출력 실행별 취소/진행 상태. GUI는 요청만 보내며 작업 스레드가 안전 지점에서 중단한다."""
from contextvars import ContextVar
from threading import Event, Lock

class ReportCancelled(BaseException):
    """일반 파일 읽기 오류(Exception)와 구분되는 내부 취소 신호."""

class ReportControl:
    def __init__(self, notify=None):
        self.event = Event()
        self.lock = Lock()
        self.notify = notify
        self.committing = False
        self.saved = False

    def request_cancel(self):
        with self.lock:
            if self.committing or self.saved:
                return False
            self.event.set()
            return True

    def check(self):
        if self.event.is_set():
            raise ReportCancelled()

    def stage(self, text):
        self.check()
        if self.notify:
            self.notify(text)

    def commit(self, fn):
        with self.lock:
            self.check()
            self.committing = True
        try:
            fn()
            self.saved = True
        finally:
            self.committing = False

_current = ContextVar('report_control', default=None)

def checkpoint():
    control = _current.get()
    if control:
        control.check()

def stage(text):
    control = _current.get()
    if control:
        control.stage(text)

def commit(fn):
    control = _current.get()
    if control:
        control.commit(fn)
    else:
        fn()

def execute(fn, control=None):
    token = _current.set(control)
    try:
        checkpoint()
        return fn()
    finally:
        _current.reset(token)
