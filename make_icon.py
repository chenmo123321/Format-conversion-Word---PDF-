# -*- coding: utf-8 -*-
"""生成应用图标（assets/icon.ico、logo_128.png、logo_256.png）。

设计：圆角蓝色渐变方块 + 白色粗体「转」字，寓意“一键转换”。
运行：python make_icon.py
"""
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "assets"
ASSETS.mkdir(parents=True, exist_ok=True)

TOP = (34, 139, 230)      # 亮蓝
BOTTOM = (11, 92, 171)    # 深蓝
FONT_CANDIDATES = [
    r"C:\Windows\Fonts\msyhbd.ttc",
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    r"C:\Windows\Fonts\segoeuib.ttf",
    r"C:\Windows\Fonts\arialbd.ttf",
]


def _font(size: int):
    for p in FONT_CANDIDATES:
        try:
            if Path(p).exists():
                return ImageFont.truetype(p, size)
        except Exception:
            continue
    return ImageFont.load_default()


def render(size: int = 256) -> Image.Image:
    S = size * 2  # 超采样后缩小，边缘更平滑
    canvas = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    # 垂直渐变
    grad = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    gd = ImageDraw.Draw(grad)
    for y in range(S):
        t = y / max(1, S - 1)
        r = int(TOP[0] + (BOTTOM[0] - TOP[0]) * t)
        g = int(TOP[1] + (BOTTOM[1] - TOP[1]) * t)
        b = int(TOP[2] + (BOTTOM[2] - TOP[2]) * t)
        gd.line([(0, y), (S, y)], fill=(r, g, b, 255))
    # 圆角遮罩
    mask = Image.new("L", (S, S), 0)
    md = ImageDraw.Draw(mask)
    md.rounded_rectangle([0, 0, S - 1, S - 1], radius=int(S * 0.23), fill=255)
    canvas.paste(grad, (0, 0), mask)
    # 顶部高光（轻微）
    hl = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    hd = ImageDraw.Draw(hl)
    hd.rounded_rectangle([int(S * 0.06), int(S * 0.04), S - int(S * 0.06), int(S * 0.48)], radius=int(S * 0.2), fill=(255, 255, 255, 26))
    canvas.alpha_composite(Image.composite(hl, Image.new("RGBA", (S, S), (0, 0, 0, 0)), mask))
    # 白色「转」字
    d = ImageDraw.Draw(canvas)
    f = _font(int(S * 0.56))
    text = "转"
    bbox = d.textbbox((0, 0), text, font=f)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    x = (S - tw) / 2 - bbox[0]
    y = (S - th) / 2 - bbox[1] - int(S * 0.015)
    d.text((x, y), text, font=f, fill=(255, 255, 255, 255))
    return canvas.resize((size, size), Image.LANCZOS)


def main() -> None:
    big = render(256)
    big.save(ASSETS / "logo_256.png")
    render(128).save(ASSETS / "logo_128.png")
    render(64).save(ASSETS / "logo_64.png")
    # ico：多尺寸
    ico_sizes = [16, 24, 32, 48, 64, 128, 256]
    imgs = [render(s) for s in ico_sizes]
    big.save(ASSETS / "icon.ico", format="ICO", sizes=[(s, s) for s in ico_sizes])
    print("OK ->", ASSETS / "icon.ico")


if __name__ == "__main__":
    main()
