"""Assemble the original screenshots after StandaloneSmoke.ps1 -Capture -AllCells."""
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BUILD = ROOT / "build"
sys.path.append(str(BUILD / "stage7/pdf"))
import pymupdf as pdf

BLUE = (.11, .33, .57)
INK = (.13, .18, .24)
GRAY = (.34, .40, .46)


def label(p, x, y, text, size, color, bold=False):
    face = "segoeuib" if bold else "segoeui"
    p.insert_text((x, y), text, fontname=face, fontfile=f"C:/Windows/Fonts/{face}.ttf",
                  fontsize=size, color=color)


def column(p, mid, title, path, scale):
    label(p, mid-115, 96, title, 12, INK, True)
    image = pdf.Pixmap(path)
    factor = min(230/image.width, 430/image.height, scale)
    radius = image.width * factor / 2
    p.insert_image((mid-radius, 113, mid+radius, 113+image.height*factor), filename=path)


def report():
    ref = ROOT / "documentation/gui-reference"
    table = (ROOT / "documentation/palettes.md").read_text(encoding="utf-8")
    rows = re.findall(r"^\| \[(\d\d)\]\(gui-reference/([^)]+)\) \| \[([^\]]+)\]\([^)]*\) \| (\d+) \| (\d+) \|", table, re.M)
    assert len(rows) == 20
    toc = []
    doc = pdf.open()
    for i, (n, image, name, mt, count) in enumerate(rows):
        assert i == int(n)
        toc.append([1, f"{n}   {name}", i+1])
        p = doc.new_page(width=560, height=630)
        label(p, 34, 30, "INDEX     /     ПАЛИТРЫ", 9, BLUE, True)
        label(p, 455, 30, f"КНОПКА   {n}", 9, GRAY, True)
        label(p, 34, 60, name, 21, INK, True)
        p.draw_line((34, 74), (526, 74), color=BLUE, width=.9)
        column(p, 149, f"MathType 7     /     {mt}", ref / image, 2.1)
        column(p, 411, f"index     /     {count}", BUILD / f"palette-{n}.png", .72)
        p.draw_line((34, 562), (526, 562), color=(.78, .82, .86), width=.5)
        label(p, 34, 582, "Числа над снимками показывают количество занятых ячеек. Масштаб снимков различается.", 10, GRAY)
        label(p, 34, 599, "Нумерация с нуля. Различия и дополнительные ячейки перечислены в palettes.md.", 10, GRAY)
    doc.set_toc(toc)
    doc.set_metadata({"title": "Палитры index и MathType 7", "author": "index"})
    doc.subset_fonts()
    path = BUILD / "palettes.pdf"
    doc.save(path, garbage=4, deflate=True)
    with pdf.open(path) as output:
        assert len(output) == len(rows)
        for p in output:
            assert len(p.get_image_info()) == 2
            assert rows[p.number][2] in p.get_text()
            assert all(p.rect.contains(block[:4]) for block in p.get_text("blocks"))
    print(path, len(rows), "palettes,", 2 * len(rows), "screenshots")


if __name__ == "__main__":
    report()
