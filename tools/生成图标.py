#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成「视力数据回填工具」的眼睛图标（app.ico，多尺寸）。

设计：深蓝渐变圆角底 + 白色杏仁形眼廓 + 蓝绿虹膜 + 深色瞳孔 + 高光点，
整体简洁现代，小尺寸下仍能辨认。
"""

import math
from PIL import Image, ImageDraw

from pathlib import Path

ASSETS = Path(__file__).resolve().parent.parent / "assets"

BASE = 1024          # 超采样基准，再缩放输出
OUT_ICO = ASSETS / "app.ico"
OUT_PNG = ASSETS / "app_icon_preview.png"
OUT_ICON_256 = ASSETS / "app_icon_256.png"


def lerp(c1, c2, t):
    return tuple(round(a + (b - a) * t) for a, b in zip(c1, c2))


def gradient(size, top, bottom):
    img = Image.new("RGB", (size, size))
    draw = ImageDraw.Draw(img)
    for y in range(size):
        draw.line([(0, y), (size, y)], fill=lerp(top, bottom, y / max(1, size - 1)))
    return img


def rounded_mask(size, radius):
    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, size - 1, size - 1], radius=radius, fill=255)
    return mask


def eye_outline_points(cx, cy, half_w, half_h, steps=260):
    """杏仁形眼廓：上下两条曲线在左右眼角收成尖角。"""
    pts = []
    for sign in (-1, 1):
        for i in range(steps + 1):
            t = math.pi * i / steps
            x = cx - sign * half_w * math.cos(t)
            # 上眼睑弧度略小于下眼睑，更像真实眼睛
            y = cy - sign * half_h * math.sin(t) ** 0.78 * (1.0 if sign < 0 else 0.92)
            pts.append((x, y))
    return pts


def build():
    size = BASE
    img = gradient(size, (32, 76, 138), (18, 44, 86)).convert("RGBA")
    img.putalpha(rounded_mask(size, int(size * 0.22)))

    draw = ImageDraw.Draw(img, "RGBA")

    # 顶部柔光，增加立体感
    glow = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    gdraw = ImageDraw.Draw(glow)
    gdraw.ellipse([-size * 0.25, -size * 0.62, size * 1.25, size * 0.38],
                  fill=(120, 180, 255, 60))
    img.alpha_composite(glow)
    draw = ImageDraw.Draw(img, "RGBA")

    cx, cy = size / 2, size / 2
    half_w, half_h = size * 0.335, size * 0.225

    # 眼廓阴影（略微下移的暗色轮廓）
    outline = eye_outline_points(cx, cy + size * 0.012, half_w, half_h)
    draw.polygon(outline, fill=(8, 22, 44, 130))

    # 白色眼白
    outline = eye_outline_points(cx, cy, half_w, half_h)
    draw.polygon(outline, fill=(255, 255, 255, 255))

    # 虹膜：外圈深蓝、内圈青绿，模拟渐变
    iris_r = size * 0.152
    draw.ellipse([cx - iris_r, cy - iris_r, cx + iris_r, cy + iris_r],
                 fill=(24, 108, 176, 255))
    inner_r = iris_r * 0.78
    draw.ellipse([cx - inner_r, cy - inner_r, cx + inner_r, cy + inner_r],
                 fill=(28, 168, 178, 255))
    core_r = iris_r * 0.52
    draw.ellipse([cx - core_r, cy - core_r, cx + core_r, cy + core_r],
                 fill=(20, 62, 108, 255))

    # 瞳孔
    pupil_r = iris_r * 0.40
    draw.ellipse([cx - pupil_r, cy - pupil_r, cx + pupil_r, cy + pupil_r],
                 fill=(9, 20, 36, 255))

    # 高光
    hl_r = iris_r * 0.20
    hx, hy = cx - iris_r * 0.42, cy - iris_r * 0.44
    draw.ellipse([hx - hl_r, hy - hl_r, hx + hl_r, hy + hl_r], fill=(255, 255, 255, 235))
    small = iris_r * 0.10
    sx, sy = cx + iris_r * 0.34, cy + iris_r * 0.40
    draw.ellipse([sx - small, sy - small, sx + small, sy + small], fill=(255, 255, 255, 150))

    # 眼廓描边，提升清晰度
    draw.line(outline + [outline[0]], fill=(255, 255, 255, 255), width=int(size * 0.022), joint="curve")

    # 眼角一点柔光，暗示视线，避免画面过空
    for sign in (-1, 1):
        ex = cx + sign * half_w * 0.94
        r = size * 0.016
        draw.ellipse([ex - r, cy - r, ex + r, cy + r], fill=(200, 228, 255, 170))

    merged = Image.alpha_composite(Image.new("RGBA", img.size, (0, 0, 0, 0)), img)
    merged.save(OUT_PNG)
    sizes = [16, 24, 32, 48, 64, 128, 256]
    merged.save(OUT_ICO, format="ICO", sizes=[(s, s) for s in sizes])
    # 导出 256 预览，便于检查
    merged.resize((256, 256), Image.LANCZOS).save(OUT_ICON_256)
    print("生成完成：", OUT_ICO, sizes)


if __name__ == "__main__":
    build()
