#!/usr/bin/env python3
"""Patch the two figures whose in-image text is stale (the matplotlib scripts
that drew them are lost, so the PNG text is replaced in place).

    python tools/patch_figures.py        # needs Pillow + matplotlib (for its DejaVu fonts)

  Figure 2.6(b): "Holm P=.012"        -> "Holm P=.01"   (Holm-adjusted P = .01, JMIR article)
  Figure 3.5   : "Full CAVE (L1+L3)"  -> "Full CAVE (L1+L2)"  (the chapter calls the agent layer Layer 2)

Input : media/original/figure_*_original.png  (exactly as extracted from the docx)
Output: media/figure_2-6.png, media/figure_3-5.png
The old string is re-rendered first to calibrate font size and position, so the
replacement sits on the same baseline in the same typeface (DejaVu, matplotlib's default).
"""
import os
import pathlib
import matplotlib
from PIL import Image, ImageDraw, ImageFont

ROOT = pathlib.Path(__file__).resolve().parent.parent
FONTS = pathlib.Path(matplotlib.get_data_path()) / "fonts" / "ttf"

JOBS = [
    # file, search box (x0, y0, x1, y1), font, old text, new text, anchor
    ("figure_2-6", (1900, 150, 2520, 212), "DejaVuSans.ttf",
     "+0.43 [.25,.63], Holm P=.012", "+0.43 [.25,.63], Holm P=.01", "center"),
    ("figure_3-5", (100, 195, 540, 255), "DejaVuSerif.ttf",
     "Full CAVE (L1+L3)", "Full CAVE (L1+L2)", "right"),
]


def ink_bbox(img, box):
    g = img.crop(box).convert("L").point(lambda v: 255 if v < 160 else 0)
    b = g.getbbox()
    return (box[0] + b[0], box[1] + b[1], box[0] + b[2], box[1] + b[3])


def main():
    for name, box, font_file, old, new, anchor in JOBS:
        img = Image.open(ROOT / "media" / "original" / f"{name}_original.png").convert("RGB")
        x0, y0, x1, y1 = ink_bbox(img, box)
        # calibrate the font size on the old string
        best = None
        for tenth in range(200, 900):
            f = ImageFont.truetype(str(FONTS / font_file), tenth / 10)
            l, t, r, b = f.getbbox(old)
            err = abs((r - l) - (x1 - x0))
            if best is None or err < best[0]:
                best = (err, tenth / 10, l, t, r, b)
        _, size, l, t, r, b = best
        font = ImageFont.truetype(str(FONTS / font_file), size)
        draw = ImageDraw.Draw(img)
        draw.rectangle((x0 - 6, y0 - 6, x1 + 6, y1 + 6), fill="white")
        nl, nt, nr, nb = font.getbbox(new)
        if anchor == "center":
            x = (x0 + x1) / 2 - (nr - nl) / 2 - nl
        else:
            x = x1 - nr
        y = y0 - t                      # same baseline as the old string
        draw.text((x, y), new, font=font, fill="black")
        out = ROOT / "media" / f"{name}.png"
        img.save(out, dpi=Image.open(ROOT / "media" / "original" / f"{name}_original.png").info.get("dpi", (300, 300)))
        print(f"{name}: old ink box {(x0, y0, x1, y1)}, font {font_file} {size}px, "
              f"calibration error {best[0]:.1f}px -> {os.path.relpath(out, ROOT)}")


if __name__ == "__main__":
    main()
