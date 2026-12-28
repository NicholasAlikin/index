"""Make a visual index of the palette masks after running pixels.py."""
import csv

import numpy as np

from pixels import HEIGHT, WIDTH, OUT, pdf_image, pymupdf as pdf

NAVY, MUTED = (25, 45, 70), (72, 94, 111)
BLUE, RED = (0, 115, 205), (210, 66, 20)
RULE = (.81, .85, .89)


def label(page, x, y, text, size=9, color=NAVY):
    page.insert_text((x, y), text, fontsize=size, fontname="book",
                     fontfile="C:/Windows/Fonts/segoeui.ttf",
                     color=tuple(c/255 for c in color))


def header(doc, first, last):
    page = doc.new_page(width=960, height=754)
    label(page, 18, 30, "index   /   Проверка символов между x и y", 17)
    label(page, 850, 30, f"{first:03} – {last:03}", 11, MUTED)
    label(page, 18, 52, "Наложение при 384 dpi", 10)
    label(page, 154, 52, "обе маски", 10, (0, 0, 0))
    label(page, 223, 52, "только index", 10, BLUE)
    label(page, 306, 52, "только XeLaTeX", 10, RED)
    label(page, 432, 52, "Фиксированы начало x и базовая линия. Порог яркости 128 из 256.", 10, MUTED)
    label(page, 18, 84, "Палитра / ячейка", 9, MUTED)
    for k, pt in enumerate((10, 12, 14)):
        x = 120 + k*280
        label(page, x, 72, f"{pt} пт", 10)
        for j, name in enumerate(("index", "XeLaTeX", "Наложение")):
            label(page, x + 91*j, 85, name, 9, MUTED)
    label(page, 18, 739, "Номера с нуля. Позиции идут по строкам слева направо, включая пропуски. Код относится к символу в модели index.", 9, MUTED)
    return page


def comparison(a, b):
    # The first two panels retain antialiasing. Colour only the thresholded comparison.
    left, right = a < 128, b < 128
    overlay = np.full((HEIGHT, WIDTH, 3), 255, np.uint8)
    overlay[left] = BLUE
    overlay[right] = RED
    overlay[left & right] = 0
    return np.concatenate([np.repeat(m[..., None], 3, axis=2) for m in (a, b)] + [overlay], axis=1)


def atlas():
    with (OUT / "indices.csv").open() as source:
        rows = list(csv.DictReader(source))
    frames = np.memmap(OUT / "indices.gray", dtype=np.uint8, mode="r").reshape(-1, HEIGHT, WIDTH)
    doc = pdf.open()
    toc = []
    sizes = (10, 12, 14)
    pages = {s: pdf.open(OUT / f"palette-{s}.pdf") for s in sizes}
    for i, row in enumerate(rows):
        n = int(row["page"]) - 1
        size = int(row["size"])
        assert (n, sizes.index(size)) == divmod(i, 3)
        y = 93 + n % 11 * 57
        if size == 10:
            if n % 11 == 0:
                page = header(doc, n+1, min(n+11, len(rows)//3))
            if not toc or int(row["group"]) != toc[-1][0]:
                toc.append((int(row["group"]), len(doc)))
            page.draw_line((18, y), (942, y), color=RULE, width=.5)
            label(page, 18, y+23, f'{int(row["group"]):02}  /  {int(row["cell"]):02}', 11)
            label(page, 18, y+40, f'U+{int(row["code"]):04X}', 9, MUTED)
        im = comparison(frames[i], pdf_image(pages[size][n], size))
        pix = pdf.Pixmap(pdf.csRGB, 3*WIDTH, HEIGHT, im.tobytes(), False)
        x = 115 + sizes.index(size)*280
        page.insert_image(pdf.Rect(x, y+1, x+264, y+56), pixmap=pix)
    doc.set_toc([[1, f"Палитра {g:02}", p] for g, p in toc])
    doc.set_metadata({"title": "Символы index и XeLaTeX", "author": "index"})
    doc.subset_fonts()
    path = OUT / "symbols.pdf"
    doc.save(path, garbage=4, deflate=True)
    print(path, len(doc), "pages")


if __name__ == "__main__":
    atlas()
