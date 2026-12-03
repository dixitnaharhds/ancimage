"""
Turn the CI screenshots into few-shot examples that look like real input images.

The CI screenshots are Excel captures: a microfilm frame plus a white sheet with field labels,
arrows and coloured keying boxes. Shown to Gemini as-is, they teach it "this doctype looks like an
annotated spreadsheet", which matches none of the images to classify. This script
  1. crops each screenshot to the microfilm frame (drops the legend panel, file name, grid),
  2. converts it to grayscale (microfilm is grayscale; the coloured keying boxes fade to light grey),
  3. caps the long side at MAX_SIDE px,
and writes the result to CI-Example-Images-clean/<class>/<same name>.png.

Usage:  python clean_examples.py            (then check the crops by eye)
"""

from pathlib import Path

import numpy as np
from PIL import Image

HERE = Path(__file__).resolve().parent
SRC = HERE / "CI-Example-Images"
DST = HERE / "CI-Example-Images-clean"
MAX_SIDE = 1600
DARK = 50            # grey level of the black film border
BLOCK = 12           # block size (px) for finding solid black areas
SOLID = 0.85         # a block is film border when this share of its pixels is dark
NO_CROP = {"Target"}                        # plain photos of charts, no legend to remove
MANUAL_BOX = {                              # (x0, y0, x1, y1) where auto-detection fails
    "Birth/Screenshot 2026-12-02 171714.png": (8, 62, 842, 822),
}


def frame_box(gray):
    """Bounding box of the solid black film border. Thin black legend text and arrows never fill
    a whole block, so they are ignored."""
    h, w = gray.shape
    hb, wb = h // BLOCK, w // BLOCK
    dark = (gray[:hb * BLOCK, :wb * BLOCK] < DARK).reshape(hb, BLOCK, wb, BLOCK).mean(axis=(1, 3))
    solid = dark > SOLID
    # a column/row of blocks is part of the frame when it holds at least 2 solid blocks
    # (a stray filled glyph or arrowhead in the legend gives at most one)
    xs = np.nonzero(solid.sum(axis=0) >= 2)[0]
    ys = np.nonzero(solid.sum(axis=1) >= 2)[0]
    if len(xs) == 0 or len(ys) == 0:
        return 0, 0, w, h
    return xs[0] * BLOCK, ys[0] * BLOCK, min(w, (xs[-1] + 1) * BLOCK), min(h, (ys[-1] + 1) * BLOCK)


def clean(src, dst):
    img = Image.open(src).convert("L")
    rel = src.relative_to(SRC).as_posix()
    if rel in MANUAL_BOX:
        x0, y0, x1, y1 = MANUAL_BOX[rel]
    elif src.parent.name in NO_CROP:
        x0, y0, x1, y1 = 0, 0, img.width, img.height
    else:
        x0, y0, x1, y1 = map(int, frame_box(np.asarray(img)))
    if (x1 - x0) * (y1 - y0) < 0.25 * img.width * img.height:   # detection failed: keep whole image
        x0, y0, x1, y1 = 0, 0, img.width, img.height
    out = img.crop((x0, y0, x1, y1))
    out.thumbnail((MAX_SIDE, MAX_SIDE))
    dst.parent.mkdir(parents=True, exist_ok=True)
    out.save(dst, optimize=True)
    return (x0, y0, x1, y1), img.size, out.size


def main():
    for p in sorted(SRC.rglob("*.png")):
        box, size, new = clean(p, DST / p.relative_to(SRC))
        print(f"{p.relative_to(SRC)}: {size} -> crop {box} -> {new}")


if __name__ == "__main__":
    main()
