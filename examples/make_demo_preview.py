"""Compose docs/demo-preview.png from before/after page renders.

Usage:
    python examples/make_demo_preview.py before.png after.png
"""

from __future__ import annotations

import os
import sys

from PIL import Image, ImageDraw, ImageFont

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "docs", "demo-preview.png")

MARGIN = 40
GAP = 40
PAGE_W = 720
TITLE_H = 70
FONT = r"C:\Windows\Fonts\msyh.ttc"


def _font(size: int):
    try:
        return ImageFont.truetype(FONT, size)
    except OSError:
        return ImageFont.load_default()


def main() -> None:
    if len(sys.argv) != 3:
        raise SystemExit("usage: make_demo_preview.py before.png after.png")
    before = Image.open(sys.argv[1]).convert("RGB")
    after = Image.open(sys.argv[2]).convert("RGB")

    def fit(img: Image.Image) -> Image.Image:
        h = round(img.height * PAGE_W / img.width)
        return img.resize((PAGE_W, h), Image.LANCZOS)

    before = fit(before)
    after = fit(after)
    page_h = max(before.height, after.height)
    width = MARGIN * 2 + PAGE_W * 2 + GAP
    height = MARGIN + TITLE_H + 20 + page_h + MARGIN

    canvas = Image.new("RGB", (width, height), "#f4f4f4")
    draw = ImageDraw.Draw(canvas)
    title_font = _font(24)
    sub_font = _font(18)

    x1 = MARGIN
    x2 = MARGIN + PAGE_W + GAP
    top = MARGIN

    draw.rounded_rectangle([x1, top, x1 + PAGE_W, top + TITLE_H],
                           radius=8, fill="#fbe9e7")
    draw.rounded_rectangle([x2, top, x2 + PAGE_W, top + TITLE_H],
                           radius=8, fill="#e8f5e9")
    draw.text((x1 + 18, top + 10), "Before · 原始 docx（LaTeX 文本）",
              font=title_font, fill="#b03a2e")
    draw.text((x1 + 18, top + 42), "公式是 $...$ 文本，表格为三线表",
              font=sub_font, fill="#8a5a52")
    draw.text((x2 + 18, top + 10), "After · docx2mt convert --chapters",
              font=title_font, fill="#1e8449")
    draw.text((x2 + 18, top + 42), "MathType 对象 + 章节编号 (2-1)，表格样式不变",
              font=sub_font, fill="#3f6b4f")

    y = top + TITLE_H + 20
    for img, x in ((before, x1), (after, x2)):
        canvas.paste(img, (x, y))
        draw.rectangle([x, y, x + PAGE_W, y + img.height],
                       outline="#cfcfcf", width=2)

    canvas.save(OUT)
    print("wrote", OUT, canvas.size)


if __name__ == "__main__":
    main()
