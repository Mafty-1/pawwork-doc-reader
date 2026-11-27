# -*- coding: utf-8 -*-
"""从整页扫描图重新生成壁纸与圆形标志。

用法：
    python make_assets.py --bg page.jpg --head other.jpg
    python make_assets.py --head page.jpg          # 只换标志/图标

--bg   整页图，脚本取画框内的插图区，转灰度压淡，存 assets/wallpaper.jpg
--head 用来裁头像的图，按比例取中心偏上的方形，存 assets/logo.png / logo_square.png

注意：不提供图片时脚本只做检查，不会覆盖现有素材。
"""
import argparse
import os

from PIL import Image, ImageDraw, ImageEnhance, ImageFilter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(BASE, "assets")


def make_wallpaper(path):
    im = Image.open(path).convert("L")
    w, h = im.size
    # 取画面中部：去掉页眉标题与页边说明文字
    art = im.crop((int(w * 0.10), int(h * 0.25), int(w * 0.92), int(h * 0.95)))
    art = art.resize((1200, int(1200 * art.height / art.width)), Image.LANCZOS)
    art = art.filter(ImageFilter.GaussianBlur(0.4))
    out = os.path.join(ASSETS, "wallpaper.jpg")
    art.save(out, quality=88, optimize=True)
    print("wallpaper", art.size, os.path.getsize(out) // 1024, "KB")


def make_head(path, box=None):
    im = Image.open(path).convert("L")
    w, h = im.size
    if box:
        l, t, r, b = box
        crop = im.crop((int(w * l), int(h * t), int(w * r), int(h * b)))
    else:
        side = int(min(w, h) * 0.52)
        cx, cy = int(w * 0.50), int(h * 0.28)
        crop = im.crop((cx - side // 2, cy - side // 2, cx + side // 2, cy + side // 2))
    head = ImageEnhance.Contrast(crop).enhance(1.06).resize((512, 512), Image.LANCZOS)
    head.save(os.path.join(ASSETS, "logo_square.png"))
    mask = Image.new("L", (512, 512), 0)
    ImageDraw.Draw(mask).ellipse([2, 2, 509, 509], fill=255)
    circ = Image.new("RGBA", (512, 512), (0, 0, 0, 0))
    circ.paste(head.convert("RGB"), (0, 0), mask)
    circ.save(os.path.join(ASSETS, "logo.png"))
    print("logo ok")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--bg")
    ap.add_argument("--head")
    ap.add_argument("--head-box", nargs=4, type=float,
                    metavar=("L", "T", "R", "B"),
                    help="头像裁切框，按图片宽高的比例，例如 0.22 0.13 0.72 0.63")
    a = ap.parse_args()
    os.makedirs(ASSETS, exist_ok=True)
    if a.bg:
        make_wallpaper(a.bg)
    if a.head:
        make_head(a.head, a.head_box)
    if not a.bg and not a.head:
        print("没有指定图片，未改动现有素材。用 --help 看用法。")


if __name__ == "__main__":
    main()
