# -*- coding: utf-8 -*-
"""test_app_icon.py - 창 아이콘(🚗)과 창 제목(이모지 없음) 기능이 상황별로 올바르게 동작하는지 확인한다.
(가짜 창 사용, 실제 창·파일을 건드리지 않음)
사용:  python test_app_icon.py     (winutil.py, settings.py 와 같은 폴더에서 실행. Pillow 필요: python -m pip install pillow)
"""
import os, sys, tempfile, types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
for k in ('DRIVINGLOG_NO_ICON', 'DRIVINGLOG_ORIGINAL_UI'): os.environ.pop(k, None)
import settings, winutil
from PIL import Image


class Win:
    def __init__(self, fail_ico=False): self.calls, self.fail_ico = [], fail_ico
    def iconbitmap(self, *a, **k):
        self.calls.append(('iconbitmap', k))
        if self.fail_ico: raise RuntimeError('bad ico')
    def iconphoto(self, default, photo): self.calls.append(('iconphoto', default, photo.size))
    def update_idletasks(self): pass
    class tk:
        @staticmethod
        def call(*a): return 1


class FakePhoto:
    def __init__(self, img, master=None): self.size = img.size


results = []
def check(name, cond, extra=''):
    results.append(cond); print(('통과' if cond else '실패'), '|', name, extra)


tmp = tempfile.mkdtemp()
real_app_dir, real_render = settings._app_dir, winutil._render_emoji_pil
fake_tk = types.ModuleType('PIL.ImageTk'); fake_tk.PhotoImage = FakePhoto
import PIL
sys.modules['PIL.ImageTk'] = fake_tk; PIL.ImageTk = fake_tk
render_calls = []
def fake_render(ch, h):
    render_calls.append((ch, h)); return Image.new('RGBA', (30, 20), (255, 0, 0, 255)), ''

try:
    settings._app_dir = lambda: tmp                          # car.ico 가 없는 폴더
    winutil._render_emoji_pil = fake_render
    # ---- 창 아이콘 ----
    for var in ('DRIVINGLOG_NO_ICON', 'DRIVINGLOG_ORIGINAL_UI'):
        os.environ[var] = '1'; w = Win(); check(f'환경변수 {var} 로 끄면 아무것도 안 함', winutil._set_app_icon(w) is False and not w.calls); del os.environ[var]
    winutil.USE_WINDOW_ICON = False; w = Win(); check('USE_WINDOW_ICON=False 면 아무것도 안 함', winutil._set_app_icon(w) is False and not w.calls); winutil.USE_WINDOW_ICON = True
    winutil._APP_ICON_CACHE.clear(); render_calls.clear()
    w1, w2 = Win(), Win()
    r1 = winutil._set_app_icon(w1); r2 = winutil._set_app_icon(w2); r1b = winutil._set_app_icon(w1)
    check('이모지 그림으로 아이콘 지정', r1 and w1.calls == [('iconphoto', True, (30, 30))], str(w1.calls))
    check('그림은 정사각형(30x30)으로 맞춤, 이후 창은 다시 그리지 않음(캐시)', r2 and len(render_calls) == 1 and render_calls[0][0] == settings.PROGRAM_EMOJI)
    check('같은 창에 두 번 불러도 한 번만 지정', r1b and len(w1.calls) == 1)
    winutil._APP_ICON_CACHE.clear(); render_calls.clear(); winutil._render_emoji_pil = lambda c, h: (render_calls.append(1), (None, '글꼴 없음'))[1]
    w = Win(); w_b = Win()
    check('이모지를 못 그리면 False(원래 아이콘 유지), 오류 없음', winutil._set_app_icon(w) is False and not w.calls)
    winutil._set_app_icon(w_b); check('못 그린 사실도 기억해서 다시 시도하지 않음', len(render_calls) == 1)
    open(os.path.join(tmp, 'car.ico'), 'wb').write(b'ICO'); winutil._APP_ICON_CACHE.clear(); winutil._render_emoji_pil = fake_render; render_calls.clear()
    w = Win(); r = winutil._set_app_icon(w)
    check('car.ico 가 있으면 iconbitmap(default=…) 사용, 이모지는 그리지 않음', r and w.calls == [('iconbitmap', {'default': os.path.join(tmp, 'car.ico')})] and not render_calls, str(w.calls))
    w = Win(fail_ico=True); r = winutil._set_app_icon(w)
    check('car.ico 를 못 쓰면 이모지 그림으로 대체', r and [c[0] for c in w.calls] == ['iconbitmap', 'iconphoto'], str(w.calls))
    os.remove(os.path.join(tmp, 'car.ico')); winutil._APP_ICON_CACHE.clear()
    import builtins; real_import = builtins.__import__
    def no_pil(name, *a, **k):
        if name == 'PIL' or name.startswith('PIL.'): raise ImportError('no PIL')
        return real_import(name, *a, **k)
    builtins.__import__ = no_pil
    try:
        w = Win(); check('Pillow 가 없어도 오류 없이 넘어감', winutil._set_app_icon(w) is False and not w.calls)
    finally:
        builtins.__import__ = real_import
    winutil._APP_ICON_CACHE.clear(); w = Win(); w.winfo_id = lambda: 1
    winutil._style_titlebar(w)
    check('_style_titlebar 가 창 아이콘도 지정(Windows 가 아니어도)', ('iconphoto', True, (30, 30)) in w.calls, str(w.calls))
    # ---- 창 제목 ----
    w = Win()
    check('기본 제목에는 이모지가 없음', winutil._title_text(w) == settings.PROGRAM_NAME and settings.PROGRAM_EMOJI not in winutil._title_text(w), repr(winutil._title_text(w)))
    winutil.TITLE_WITH_EMOJI = True; check('TITLE_WITH_EMOJI=True 면 예전처럼 "🚗 이름"', winutil._title_text(w) == settings.PROGRAM_TITLE); winutil.TITLE_WITH_EMOJI = False
    os.environ['DRIVINGLOG_ORIGINAL_UI'] = '1'; check('시험 모드(원본 모양)에서는 예전 제목', winutil._title_text(w) == settings.PROGRAM_TITLE); del os.environ['DRIVINGLOG_ORIGINAL_UI']
    class NoTk:
        class tk:
            @staticmethod
            def call(*a): raise RuntimeError('이모지 못 받음')
    winutil.TITLE_WITH_EMOJI = True; check('이모지를 못 받는 환경에서는 이름만', winutil._title_text(NoTk()) == settings.PROGRAM_NAME); winutil.TITLE_WITH_EMOJI = False
    title = f"{winutil._title_text(w)} ver.1.0  2026-11-04  [2026.10.22개발]"
    check('첫 화면 제목 모양', title == f"{settings.PROGRAM_NAME} ver.1.0  2026-11-04  [2026.10.22개발]", repr(title))
finally:
    settings._app_dir, winutil._render_emoji_pil = real_app_dir, real_render
print('\n결과:', '모두 통과' if all(results) else '확인 필요')
sys.exit(0 if all(results) else 1)
