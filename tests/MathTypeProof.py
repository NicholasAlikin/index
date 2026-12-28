"""Compare aligned Word output with the archived MathType 7.9.1.454 windows.

This is an offline test. The windows are captured at 200% in a logical
96 dpi coordinate system. Never rescale the MathType reference to fit index.
"""
import csv
import sys

import numpy as np
from PIL import Image

from Proof import OUT, ROOT, anchors, pdf

REFERENCE = ROOT / "documentation/gui-reference/mt7"
SCALE = 192 / 72
# Row edges in the archived windows at 10, 12 and 14 pt. Use the Cyrillic
# second line of "brace" for page 11. The archived page 13 has an extra
# digit by dz, absent in the current contour example. Exclude it from scoring.
WINDOWS = (
    ("lines", (1, 2, 7, 8, 9, 10, None, 12),
     ((210, 251, 295, 332, 372, 414, 455, 499, 579),
      (210, 260, 311, 354, 402, 455, 501, 555, 648),
      (210, 268, 327, 378, 435, 494, 550, 611, 719))),
    ("proof", (3, 4, 5, 6),
     ((209, 278, 365, 498, 579), (224, 308, 408, 567, 664), (241, 339, 457, 642, 754))),
    ("brace", (16, 11), ((210, 481, 525), (210, 529, 580), (210, 577, 637))),
    ("tall", (None, 14, 15, 17),
     ((210, 286, 369, 452, 507), (210, 297, 395, 496, 560), (210, 313, 427, 545, 619))),
)


def reference(size):
    for name, numbers, rows in WINDOWS:
        with Image.open(REFERENCE / f"{name}-{size}.png") as im:
            assert im.size == (1224, 856)
            a = np.asarray(im.convert("L")) < 128  # ignore light grey space markers
        edges = rows[(size-10)//2]
        for n, y0, y1 in zip(numbers, edges[:-1], edges[1:], strict=True):
            if n:
                yield n, a[y0:y1, 4:1150]


def word(page, size):
    left, right, _ = anchors(page, size)
    # Omit the first a to match MathType. Retain the plain a after the formula.
    clip = pdf.Rect(left + size, 0, right + size, page.rect.height)
    raster = page.get_pixmap(matrix=pdf.Matrix(SCALE, SCALE), colorspace=pdf.csGRAY, clip=clip)
    return np.frombuffer(raster.samples, np.uint8).reshape(raster.height, raster.width) < 128


def split(mask, size):
    # Register x by the leftmost ink and y by the bottom of the adjacent a.
    # This avoids using the equation height to hide a baseline discrepancy.
    columns = np.flatnonzero(mask.any(axis=0))
    cut = np.flatnonzero(np.diff(columns) > 1)[-1]
    end, first = columns[cut], columns[cut+1]
    assert first - end > size * .5
    text = np.flatnonzero(mask[:, first:].any(axis=1))
    assert abs(len(text) / SCALE / size - .46) < .09
    body = mask[:, columns[0]:end+1]
    rows = np.flatnonzero(body.any(axis=1))
    assert rows[0] > 0 and rows[-1] < mask.shape[0] - 1
    return body[rows[0]:rows[-1]+1], text[-1] - rows[0]


def difference(left, right, size):
    (a, ya), (b, yb) = split(left, size), split(right, size)
    height = max(ya, yb) + max(len(a)-ya, len(b)-yb)
    width = max(a.shape[1], b.shape[1])

    def placed(mask, y):
        frame = np.zeros((height, width), dtype=bool)
        start = max(ya, yb) - y
        frame[start:start+len(mask), :mask.shape[1]] = mask
        return frame

    x, y = placed(a, ya), placed(b, yb)
    return (a.shape[1], b.shape[1], len(a), len(b), ya, yb, (x ^ y).sum(), (x | y).sum())


def compare(folder):
    with (folder / "mathtype.csv").open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.writer(file)
        writer.writerow("pt,page,index_width,mt_width,index_height,mt_height,index_above,mt_above,"
                        "xor_pixels,union_pixels".split(","))
        for size in (10, 12, 14):
            samples = dict(reference(size))
            assert sorted(samples) == [n for n in range(1, 18) if n != 13]
            scores = []
            with pdf.open(folder / f"{size}.pdf") as doc:
                for n, window in sorted(samples.items()):
                    values = difference(word(doc[n-1], size), window, size)
                    writer.writerow([size, n, *values])
                    scores.append(values[-2] / values[-1])
            print(f"{size} pt, {len(scores)} MathType samples at 192 dpi, "
                  f"identical masks {scores.count(0)}, median XOR/union {np.median(scores):.2%}")


if __name__ == "__main__":
    compare(OUT / (sys.argv[1] if len(sys.argv) > 1 else "proof"))
