# -*- coding: utf-8 -*-
"""由一张图生成整套图标：256/128/64 用线稿，32/16 用降噪版。

用法：
    python make_icon.py                    # 用 assets/logo_square.png
    python make_icon.py path/to/head.png

输出：reader/icon.ico（六帧）、screenshots/icon-sizes.png（预览）
"""
import io
import os
import struct
import sys

from PIL import Image, ImageDraw, ImageEnhance, ImageFilter

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)


def plate(img, size, inset=0.06, radius=0.19):
    n = size
    w = int(n * (1 - inset * 2))
    canvas = Image.new("RGB", (n, n), (255, 255, 255))
    canvas.paste(img.resize((w, w), Image.LANCZOS), ((n - w) // 2, (n - w) // 2))
    mask = Image.new("L", (n, n), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, n - 1, n - 1], radius=int(n * radius), fill=255)
    out = Image.new("RGBA", (n, n), (255, 255, 255, 0))
    out.paste(canvas, (0, 0), mask)
    return out


def soft(img, size, contrast=1.3):
    """小尺寸：先放大模糊再缩，线条并成灰度块，避免糊成噪点。"""
    big = img.resize((size * 4, size * 4), Image.LANCZOS).filter(ImageFilter.GaussianBlur(size * 0.08))
    small = ImageEnhance.Contrast(big.resize((size, size), Image.LANCZOS)).enhance(contrast)
    return plate(small, size, inset=0.02, radius=0.2)


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "assets", "logo_square.png")
    head = Image.open(src).convert("L")

    frames = {
        256: plate(head, 256),
        128: plate(head, 128),
        64: plate(head, 64),
        48: plate(head, 48, inset=0.03),
        32: soft(head, 32),
        16: soft(head, 16, contrast=1.45),
    }

    blobs = []
    for s in sorted(frames):
        buf = io.BytesIO()
        frames[s].save(buf, format="PNG")
        blobs.append((s, buf.getvalue()))

    out = io.BytesIO()
    n = len(blobs)
    out.write(struct.pack("<HHH", 0, 1, n))
    offset = 6 + 16 * n
    entries, data = b"", b""
    for s, b in blobs:
        dim = 0 if s >= 256 else s
        entries += struct.pack("<BBBBHHII", dim, dim, 0, 0, 1, 32, len(b), offset)
        data += b
        offset += len(b)
    out.write(entries + data)

    ico = os.path.join(ROOT, "icon.ico")
    open(ico, "wb").write(out.getvalue())

    sheet = Image.new("RGBA", (256 + 64 + 48 + 32 + 16 + 70, 256), (240, 240, 240, 255))
    x = 0
    for s in (256, 64, 48, 32, 16):
        f = frames[s]
        sheet.paste(f, (x, 0), f)
        x += s + 10
    prev = os.path.join(ROOT, "screenshots")
    os.makedirs(prev, exist_ok=True)
    sheet.save(os.path.join(prev, "icon-sizes.png"))
    print("icon.ico %d bytes, %d frames" % (os.path.getsize(ico), n))


if __name__ == "__main__":
    main()
