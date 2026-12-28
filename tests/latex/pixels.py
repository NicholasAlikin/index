"""Compare DrawScreen x…y with the corresponding XeLaTeX pages at 384 dpi."""
import csv
import sys
from pathlib import Path

import numpy as np

OUT = Path(__file__).resolve().parents[2] / "build/stage7/latex"
sys.path.append(str(OUT.parent / "pdf"))
import pymupdf

HEIGHT, WIDTH = 160, 256
SCALE = 384 / 72


def pdf_image(page, size):
    chars = [c for span in page.get_texttrace() for c in span["chars"]]
    assert chars[1][0] == ord("x") and chars[-2][0] == ord("y"), page.number
    x, y = chars[1][2]
    # Match the origin of the first letter. Never fit the visible ink.
    matrix = pymupdf.Matrix(SCALE, 0, 0, SCALE, 16 - x*SCALE, 96 - y*SCALE)
    clip = pymupdf.Rect(x - 16/SCALE, y - 96/SCALE, chars[-1][2][0] - size/2, y + 64/SCALE)
    pix = page.get_pixmap(matrix=matrix, clip=clip, colorspace=pymupdf.csGRAY)
    pixels = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width)
    image = np.full((HEIGHT, WIDTH), 255, dtype=np.uint8)
    # The PDF renderer rounds the clip outwards to whole pixel coordinates.
    dx, dy = max(pix.x, 0), max(pix.y, 0)
    sx, sy = dx - pix.x, dy - pix.y
    tile = pixels[sy:sy+HEIGHT-dy, sx:sx+WIDTH-dx]
    image[dy:dy+tile.shape[0], dx:dx+tile.shape[1]] = tile
    assert np.count_nonzero(image < 128) == np.count_nonzero(pixels < 128)
    return image


def compare():
    with (OUT / "indices.csv").open() as source:
        rows = list(csv.DictReader(source))
    with (OUT / "cells.csv").open(encoding="utf-8") as source:
        cells = list(csv.DictReader(source))
    frames = np.memmap(OUT / "indices.gray", dtype=np.uint8, mode="r").reshape(-1, HEIGHT, WIDTH)
    assert len(frames) == len(rows) == 3 * len(cells)
    with (OUT / "pixels.csv").open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.writer(file)
        writer.writerow("size,page,group,cell,unicode,symbol,index_pixels,tex_pixels,"
                        "xor_pixels,union_pixels,xor_fraction,gray_different".split(","))
        for size in (10, 12, 14):
            scores = []
            with pymupdf.open(OUT / f"palette-{size}.pdf") as pdf:
                indices = [i for i, row in enumerate(rows) if int(row["size"]) == size]
                for i, page, cell in zip(indices, pdf, cells, strict=True):
                    row = rows[i]
                    assert all(cell[k] == row[k] for k in ("page", "group", "cell", "code"))
                    assert page.number + 1 == int(row["page"])
                    if cell["class"] == "missing":
                        continue
                    a, b = frames[i], pdf_image(page, size)
                    left, right = a < 128, b < 128
                    for mask in (left, right):
                        if not mask.any() or mask[[0, -1], :].any() or mask[:, [0, -1]].any():
                            raise ValueError(f"Empty or clipped sample {size} bp, page {row['page']}")
                    xor, union = int((left ^ right).sum()), int((left | right).sum())
                    code = int(row["code"])
                    writer.writerow([size, row["page"], row["group"], row["cell"], f"U+{code:04X}",
                                     chr(code), left.sum(), right.sum(), xor, union,
                                     round(xor/union, 6), int((a != b).sum())])
                    scores.append(xor/union)
            print(f"{size} bp, {len(scores)} cells, identical masks {scores.count(0)}, "
                  f"XOR/union median {np.median(scores):.2%}, max {max(scores):.2%}")


if __name__ == "__main__":
    compare()
