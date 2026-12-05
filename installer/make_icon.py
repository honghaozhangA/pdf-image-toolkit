"""生成应用图标 app.ico（供主程序、安装程序、快捷方式共用）。

不依赖任何素材文件，纯代码绘制：白纸 + 红色圆章 + 折角，缩到 16px 仍能认出。
"""

from __future__ import annotations

import os

from PIL import Image, ImageDraw

BASE = os.path.dirname(os.path.abspath(__file__))
SCALE = 1024  # 先大图再缩小，边缘才干净


def _rounded(draw: ImageDraw.ImageDraw, box, radius, fill, outline=None, width=1):
    draw.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=width)


def build(size: int = SCALE) -> Image.Image:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    u = size / 1024.0

    # 底板：深蓝圆角方块
    _rounded(d, (0, 0, size - 1, size - 1), int(200 * u), (37, 99, 235, 255))

    # 纸张
    left, top, right, bottom = int(196 * u), int(150 * u), int(760 * u), int(874 * u)
    fold = int(150 * u)
    page = [(left, top), (right - fold, top), (right, top + fold), (right, bottom), (left, bottom)]
    d.polygon(page, fill=(255, 255, 255, 255))
    # 折角阴影
    d.polygon(
        [(right - fold, top), (right, top + fold), (right - fold, top + fold)],
        fill=(214, 224, 240, 255),
    )

    # 正文三行（最后一短行）
    line_x0, line_x1 = left + int(72 * u), right - int(72 * u)
    for i, (y, ratio) in enumerate([(330, 1.0), (420, 1.0), (510, 0.72)]):
        d.rounded_rectangle(
            (line_x0, int(y * u) - int(11 * u), line_x0 + int((line_x1 - line_x0) * ratio), int(y * u) + int(11 * u)),
            radius=int(11 * u),
            fill=(148, 163, 184, 255),
        )

    # 红色印章：压在纸张右下角
    cx, cy, r = int(690 * u), int(742 * u), int(210 * u)
    d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=(220, 38, 38, 255))
    d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=(153, 20, 20, 255), width=int(10 * u))
    # 章内五角星
    star = []
    import math

    for i in range(10):
        ang = -math.pi / 2 + i * math.pi / 5
        rad = (128 if i % 2 == 0 else 54) * u
        star.append((cx + rad * math.cos(ang), cy + rad * math.sin(ang)))
    d.polygon(star, fill=(255, 255, 255, 255))
    return img


def main() -> str:
    big = build()
    out = os.path.join(BASE, "app.ico")
    sizes = [16, 24, 32, 48, 64, 128, 256]
    big.save(out, format="ICO", sizes=[(s, s) for s in sizes])
    # 同时留一张 PNG 给安装向导界面显示（Tk 的 PhotoImage 读 ico 不可靠）
    big.resize((256, 256), Image.LANCZOS).save(os.path.join(BASE, "app_icon.png"))
    make_splash(os.path.join(BASE, "splash.png"))
    return out


def make_splash(path: str) -> None:
    """安装程序启动闪屏：onefile 解包要几十秒，先给个画面别让用户以为没反应。"""
    w, h = 620, 300
    img = Image.new("RGBA", (w, h), (255, 255, 255, 255))
    d = ImageDraw.Draw(img)
    d.rectangle((0, 0, w, 8), fill=(37, 99, 235, 255))
    d.rectangle((0, h - 8, w, h), fill=(37, 99, 235, 255))
    icon = build(256).resize((104, 104), Image.LANCZOS)
    img.alpha_composite(icon, (46, 88))
    font_path = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "msyh.ttc")
    try:
        from PIL import ImageFont

        title = ImageFont.truetype(font_path, 30)
        sub = ImageFont.truetype(font_path, 15)
        d.text((176, 100), "PDF 工具箱", font=title, fill=(17, 24, 39, 255))
        d.text((178, 148), "正在准备安装程序，请稍候…", font=sub, fill=(107, 114, 128, 255))
    except Exception:
        d.text((176, 110), "PDF Toolbox", fill=(17, 24, 39, 255))
    d.text((46, 232), "v2.0.0", fill=(156, 163, 175, 255))
    img.save(path, format="PNG")


if __name__ == "__main__":
    path = main()
    print("icon:", path, os.path.getsize(path), "bytes")
