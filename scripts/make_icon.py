#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""make_icon.py — 从仓库根的 观澜.png 生成 exe 图标 app/观澜.ico。

用法（在仓库根目录；仅重新生成图标时需要 Pillow）:
    uv run --with pillow python scripts/make_icon.py
    uv run --with pillow python scripts/make_icon.py --src 观澜.png --out app/观澜.ico

产物：多尺寸 ICO（16/20/24/32/40/48/64/96/128/256），透明背景；
内容按 --margin 预留画布四周的透明安全边距（默认 4%，避免圆形外环贴边被系统裁切/挤压）。
构建 exe 本身不需要 Pillow：scripts/build_exe.py 只把本脚本产出的 .ico 交给 csc /win32icon。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import argparse
import os

from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
SIZES = [16, 20, 24, 32, 40, 48, 64, 96, 128, 256]
RESAMPLE = getattr(Image, "Resampling", Image)  # Pillow >= 9.1 为 Image.Resampling


def padded_source(src: Image.Image, margin: float) -> Image.Image:
    """把内容缩到画布 (1-2*margin) 并居中，四周补透明——高分辨率基准画布。"""
    size = src.width
    inner = max(1, int(round(size * (1.0 - 2.0 * margin))))
    art = src.resize((inner, inner), RESAMPLE.LANCZOS)
    canvas = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    off = (size - inner) // 2
    canvas.paste(art, (off, off), art)
    return canvas


def make_preview(ico_path: str, preview_path: str) -> None:
    """读回 ICO 各档，拼成浅底/深底两行预览（2x 最近邻放大，便于目视）。"""
    ico = Image.open(ico_path)
    frames = []
    for s in SIZES:
        ico.size = (s, s)
        ico.load()
        frames.append(ico.copy().convert("RGBA"))
    pad = 10
    width = sum(f.width for f in frames) + pad * (len(frames) + 1)
    row_h = max(f.height for f in frames) + 2 * pad
    sheet = Image.new("RGBA", (width, row_h * 2), (250, 250, 250, 255))
    sheet.paste(Image.new("RGBA", (width, row_h), (32, 32, 32, 255)), (0, row_h))
    for row in range(2):
        x = pad
        for f in frames:
            sheet.paste(f, (x, row * row_h + (row_h - f.height) // 2), f)
            x += f.width + pad
    sheet.resize((sheet.width * 2, sheet.height * 2), RESAMPLE.NEAREST).save(preview_path)


def main() -> int:
    ap = argparse.ArgumentParser(description="生成《观澜》多尺寸 ICO")
    ap.add_argument("--src", default=os.path.join(PROJ, "观澜.png"))
    ap.add_argument("--out", default=os.path.join(PROJ, "app", "观澜.ico"))
    ap.add_argument("--margin", type=float, default=0.04)
    ap.add_argument("--preview", default="", help="可选：把各尺寸拼成一张预览图（便于目视检查）")
    args = ap.parse_args()

    if not os.path.exists(args.src):
        raise SystemExit("[make_icon] 找不到源图 %s" % args.src)
    src = Image.open(args.src).convert("RGBA")
    if src.width != src.height:
        raise SystemExit("[make_icon] 源图须为正方形（当前 %dx%d）" % src.size)
    bbox = src.getchannel("A").getbbox()
    print("src %dx%d alpha-bbox=%s" % (src.width, src.height, bbox))

    base = padded_source(src, args.margin)
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    # Pillow 的 ICO 保存：小尺寸写 BMP 条目、256 写 PNG 条目（Vista+ 标准做法）
    base.save(args.out, format="ICO", sizes=[(s, s) for s in SIZES])
    print("wrote %s (%d bytes, %d sizes)" % (args.out, os.path.getsize(args.out), len(SIZES)))

    if args.preview:
        make_preview(args.out, args.preview)
        print("preview %s" % args.preview)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
