# -*- coding: utf-8 -*-
"""make_car_icon.py - 이모지 (기본: 🚗) 로 exe 아이콘 파일 car.ico 를 만든다.

사용법 (Windows, Pillow 설치 필요:  python -m pip install pillow)
    python make_car_icon.py                  -> car.ico 생성 (Windows 의 컬러 이모지 글꼴 Segoe UI Emoji 사용)
    python make_car_icon.py 글꼴경로 문자      -> 다른 글꼴/문자로 시험 (예: python make_car_icon.py C:\\Windows\\Fonts\\seguiemj.ttf 🚗)
만들어진 car.ico 를 main.py 와 같은 폴더에 두고 build_exe.bat 을 실행하면 exe 아이콘으로 쓰인다.
"""
import sys

OUT = 'car.ico'
SIZES = [16, 24, 32, 48, 64, 128, 256]
DEFAULT_FONTS = ['seguiemj.ttf', r'C:\Windows\Fonts\seguiemj.ttf']          # Windows 의 컬러 이모지 글꼴


def make_icon(font_paths, char='\U0001F697', out=OUT):
    from PIL import Image, ImageDraw, ImageFont
    font = None
    for p in font_paths:
        for size in (128, 109, 160):                      # 비트맵 이모지 글꼴은 정해진 크기만 허용
            try:
                font = ImageFont.truetype(p, size); used = size; break
            except Exception:
                continue
        if font is not None:
            break
    if font is None:
        raise RuntimeError('이모지 글꼴을 찾지 못했습니다: ' + ', '.join(font_paths))
    canvas = Image.new('RGBA', (used * 2, used * 2), (0, 0, 0, 0))
    ImageDraw.Draw(canvas).text((used // 2, used // 2), char, font=font, embedded_color=True)
    box = canvas.getbbox()
    if not box:
        raise RuntimeError('이모지를 그리지 못했습니다 (글꼴이 컬러 이모지를 지원하지 않을 수 있습니다)')
    img = canvas.crop(box)
    side = max(img.size)
    square = Image.new('RGBA', (side, side), (0, 0, 0, 0))                # 정사각형으로 맞춤 (가운데 정렬)
    square.paste(img, ((side - img.width) // 2, (side - img.height) // 2))
    square = square.resize((256, 256), Image.LANCZOS)
    square.save(out, format='ICO', sizes=[(s, s) for s in SIZES])
    return out


if __name__ == '__main__':
    fonts = [sys.argv[1]] if len(sys.argv) > 1 else DEFAULT_FONTS
    ch = sys.argv[2] if len(sys.argv) > 2 else '\U0001F697'
    try:
        print('만들었습니다:', make_icon(fonts, ch))
    except Exception as e:
        print('실패:', e)
        print('Pillow 설치 확인:  python -m pip install pillow')
        sys.exit(1)
