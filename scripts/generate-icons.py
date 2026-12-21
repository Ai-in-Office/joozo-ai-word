#!/usr/bin/env python3
import os
import sys
import math
from PIL import Image, ImageDraw, ImageFilter

SIZES = [16, 32, 64, 80, 128]
ASSETS_DIR = os.path.join(os.path.dirname(__file__), '..', 'public', 'assets')

def create_default_kimi_icon(size=512):
    scale = 4
    canvas_size = size * scale
    img = Image.new('RGBA', (canvas_size, canvas_size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    pad = int(canvas_size * 0.05)
    r = int(canvas_size * 0.22)

    bg = Image.new('RGBA', (canvas_size, canvas_size), (0, 0, 0, 0))
    bg_draw = ImageDraw.Draw(bg)
    mask = Image.new('L', (canvas_size, canvas_size), 0)
    mask_draw = ImageDraw.Draw(mask)
    mask_draw.rounded_rectangle([pad, pad, canvas_size - pad, canvas_size - pad], radius=r, fill=255)

    for y in range(canvas_size):
        ratio = y / canvas_size
        r_c = int(14 * (1 - ratio) + 24 * ratio)
        g_c = int(24 * (1 - ratio) + 90 * ratio)
        b_c = int(48 * (1 - ratio) + 189 * ratio)
        bg_draw.line([(0, y), (canvas_size, y)], fill=(r_c, g_c, b_c, 255))

    img.paste(bg, (0, 0), mask)
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle([pad, pad, canvas_size - pad, canvas_size - pad], radius=r, outline=(255, 255, 255, 45), width=int(scale * 3))

    cx, cy = canvas_size // 2, canvas_size // 2

    star_cx = int(cx + canvas_size * 0.04)
    star_cy = int(cy - canvas_size * 0.03)
    star_r = int(canvas_size * 0.27)
    star_inner = int(canvas_size * 0.068)
    points = []
    for i in range(8):
        angle = i * math.pi / 4
        rad = star_r if i % 2 == 0 else star_inner
        points.append((star_cx + rad * math.cos(angle - math.pi/2), star_cy + rad * math.sin(angle - math.pi/2)))

    s2_cx = int(cx - canvas_size * 0.20)
    s2_cy = int(cy + canvas_size * 0.19)
    s2_r = int(canvas_size * 0.14)
    s2_inner = int(canvas_size * 0.036)
    s2_points = []
    for i in range(8):
        angle = i * math.pi / 4
        rad = s2_r if i % 2 == 0 else s2_inner
        s2_points.append((s2_cx + rad * math.cos(angle - math.pi/2), s2_cy + rad * math.sin(angle - math.pi/2)))

    s3_cx = int(cx + canvas_size * 0.24)
    s3_cy = int(cy - canvas_size * 0.22)
    s3_r = int(canvas_size * 0.08)
    s3_inner = int(canvas_size * 0.02)
    s3_points = []
    for i in range(8):
        angle = i * math.pi / 4
        rad = s3_r if i % 2 == 0 else s3_inner
        s3_points.append((s3_cx + rad * math.cos(angle - math.pi/2), s3_cy + rad * math.sin(angle - math.pi/2)))

    draw.polygon(s2_points, fill=(56, 189, 248, 230))
    draw.polygon(s3_points, fill=(147, 197, 253, 200))
    draw.polygon(points, fill=(255, 255, 255, 255))

    final_img = img.resize((size, size), Image.Resampling.LANCZOS)
    return final_img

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
        print("Generating default Kimi in Word icon set...")
        for sz in SIZES:
            icon = create_default_kimi_icon(sz)
            out_path = os.path.join(ASSETS_DIR, f'icon-{sz}.png')
            icon.save(out_path, format='PNG')
            print(f"  OK: {out_path} ({sz}x{sz})")

    print("Finished.")

if __name__ == '__main__':
    main()
