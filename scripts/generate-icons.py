#!/usr/bin/env python3
"""生成 JoozoAiWord 图标组（16/32/64/80/128）。

标识：墨黑圆角方块 + 白色几何 J + 琥珀圆点。
刻意避开 Kimi 的蓝色渐变与四角星，避免与 Moonshot 品牌资产近似。
"""
import math
import os
import sys

from PIL import Image, ImageDraw

SIZES = [16, 32, 64, 80, 128]
ASSETS_DIR = os.path.join(os.path.dirname(__file__), '..', 'public', 'assets')

INK_TOP = (30, 30, 33)
INK_BOTTOM = (13, 13, 15)
PAPER = (255, 255, 255)
AMBER = (245, 166, 35)


def create_default_joozo_icon(size=512):
    scale = 4
    canvas = size * scale
    img = Image.new('RGBA', (canvas, canvas), (0, 0, 0, 0))

    pad = int(canvas * 0.05)
    radius = int(canvas * 0.23)

    bg = Image.new('RGBA', (canvas, canvas), (0, 0, 0, 0))
    bg_draw = ImageDraw.Draw(bg)
    mask = Image.new('L', (canvas, canvas), 0)
    ImageDraw.Draw(mask).rounded_rectangle(
        [pad, pad, canvas - pad, canvas - pad], radius=radius, fill=255
    )

    for y in range(canvas):
        ratio = y / canvas
        bg_draw.line(
            [(0, y), (canvas, y)],
            fill=(
                int(INK_TOP[0] * (1 - ratio) + INK_BOTTOM[0] * ratio),
                int(INK_TOP[1] * (1 - ratio) + INK_BOTTOM[1] * ratio),
                int(INK_TOP[2] * (1 - ratio) + INK_BOTTOM[2] * ratio),
                255,
            ),
        )

    img.paste(bg, (0, 0), mask)
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle(
        [pad, pad, canvas - pad, canvas - pad],
        radius=radius,
        outline=(255, 255, 255, 40),
        width=int(scale * 3),
    )

    s = float(canvas)
    stroke = s * 0.125
    half = stroke / 2

    # 琥珀圆点：位于 J 左上方，兼作批注/光标意象
    dot_cx, dot_cy, dot_r = s * 0.305, s * 0.315, s * 0.078
    draw.ellipse(
        [dot_cx - dot_r, dot_cy - dot_r, dot_cx + dot_r, dot_cy + dot_r],
        fill=AMBER + (255,),
    )

    # J：一条连续笔画（竖笔 + 底部半圆钩），端点加圆头。
    # 弧线用密集圆点叠加绘制，避免 PIL arc 的锯齿。
    stem_cx = s * 0.615
    stem_top = s * 0.275
    hook_cy = s * 0.605
    hook_r = s * 0.155
    hook_cx = stem_cx - hook_r

    draw.line(
        [(stem_cx, stem_top), (stem_cx, hook_cy)],
        fill=PAPER + (255,),
        width=int(round(stroke)),
    )
    for (px, py) in ((stem_cx, stem_top), (stem_cx, hook_cy)):
        draw.ellipse([px - half, py - half, px + half, py + half], fill=PAPER + (255,))

    steps = 720
    for i in range(steps + 1):
        theta = math.pi * i / steps  # 0 -> 180 度，自右向左经过底部
        px = hook_cx + hook_r * math.cos(theta)
        py = hook_cy + hook_r * math.sin(theta)
        draw.ellipse([px - half, py - half, px + half, py + half], fill=PAPER + (255,))

    return img.resize((size, size), Image.Resampling.LANCZOS)


def process_custom_image(src_path):
    src = Image.open(src_path).convert('RGBA')
    w, h = src.size
    side = max(w, h)
    square_img = Image.new('RGBA', (side, side), (0, 0, 0, 0))
    offset = ((side - w) // 2, (side - h) // 2)
    square_img.paste(src, offset)
    return square_img


def main():
    os.makedirs(ASSETS_DIR, exist_ok=True)
    custom_src = sys.argv[1] if len(sys.argv) > 1 else None

    if custom_src and os.path.exists(custom_src):
        print(f"Generating from: {custom_src}")
        base_img = process_custom_image(custom_src)
        for sz in SIZES:
            resized = base_img.resize((sz, sz), Image.Resampling.LANCZOS)
            out_path = os.path.join(ASSETS_DIR, f'icon-{sz}.png')
            resized.save(out_path, format='PNG')
            print(f"  OK: {out_path} ({sz}x{sz})")
    else:
        print("Generating default JoozoAiWord icon set...")
        for sz in SIZES:
            icon = create_default_joozo_icon(sz)
            out_path = os.path.join(ASSETS_DIR, f'icon-{sz}.png')
            icon.save(out_path, format='PNG')
            print(f"  OK: {out_path} ({sz}x{sz})")

    print("Finished.")


if __name__ == '__main__':
    main()
