# -*- coding: utf-8 -*-
"""일지 작성 보조 기능의 독립적인 켜기/끄기 제어. 기존 검사·추천 엔진은 수정하지 않는다."""
class AssistSwitches:
    def __init__(self, checker, suggester, status):
        self.checker, self.suggester, self.status = checker, suggester, status
        self.typo_on = self.suggest_on = True
        self.typo_widgets, self.suggest_widgets = [], []
        for name in ('schedule', 'refresh', '_menu', 'learn_rows'):
            self._guard(checker, name, 'typo_on')
        for name in ('_on_key', 'refresh', '_move', '_accept_key', '_click', 'complete', 'show'):
            self._guard(suggester, name, 'suggest_on')

    def _guard(self, obj, name, flag):
        original = getattr(obj, name, None)
        if original is None:
            return
        def guarded(*args, **kwargs):
            if getattr(self, flag):
                return original(*args, **kwargs)
            if name == 'refresh' and flag == 'typo_on':
                return []
            return None
        setattr(obj, name, guarded)

    def attach_typo(self, widget, field):
        self.typo_widgets.append(widget)
        self.checker.attach(widget, field)

    def attach_suggest(self, widget):
        self.suggest_widgets.append(widget)
        self.suggester.attach(widget)

    def _cancel(self, obj):
        jobs = getattr(obj, '_jobs', {})
        for widget, job in list(jobs.items()):
            try:
                widget.after_cancel(job)
            except Exception:
                pass
        jobs.clear()

    def set_typo(self, enabled):
        self.typo_on = bool(enabled)
        if self.typo_on:
            for widget in self.typo_widgets:
                self.checker.schedule(widget)
        else:
            self._cancel(self.checker)
            for widget in self.typo_widgets:
                try:
                    widget.tag_remove('typo', '1.0', 'end')
                except Exception:
                    pass
            if self.status.get().startswith('오타 의심'):
                self.status.set('')

    def set_suggest(self, enabled):
        self.suggest_on = bool(enabled)
        if not self.suggest_on:
            self._cancel(self.suggester)
            self.suggester.hide()
