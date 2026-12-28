"""Verify XeLaTeX output and compare the symbol cells with FormulaTests --palette."""
import csv
import re
import sys
from pathlib import Path
from statistics import median

OUT = Path(__file__).resolve().parents[2] / "build/stage7/latex"
sys.path.append(str(OUT.parent / "pdf"))
import pymupdf

SIZES = (10, 12, 14)
ROMAN, ITALIC = "TimesNewRomanPSMT", "TimesNewRomanPS-ItalicMT"


def read(name):
    with (OUT / f"{name}.csv").open(encoding="utf-8") as file:
        return list(csv.DictReader(file))


def inspect(stem, size, count):
    """Positions in bp, measured from the left edge of the page and its top."""
    data = read(stem)
    with pymupdf.open(OUT / f"{stem}.pdf") as pdf:
        assert len(data) == len(pdf) == count, stem
        fonts = set()
        for page, row in zip(pdf, data):
            context = (stem, page.number + 1)
            assert int(row["page"]) == context[1] and not page.get_images(), context
            for ref, *_ in page.get_fonts():
                if ref not in fonts:
                    assert pdf.extract_font(ref)[3], (context, "unembedded font")
                    fonts.add(ref)
            glyphs = [(span["font"], round(span["size"], 3), gid, x, y)
                      for span in page.get_texttrace()
                      for _, gid, (x, y), _ in span["chars"]]
            width = float(row["width"])
            # Times New Roman regular 'a': 909 design units at 2048 UPM.
            for g, expected_x in [(glyphs[0], 30), (glyphs[-1], 30 + size * (2 + 909/2048) + width)]:
                assert g[:3] == (ROMAN, size, 68), (context, g)
                assert abs(g[3] - expected_x) < .01 and abs(g[4] - 120) < .01, (context, g)
            slant = bool(re.search(rb"1 0 0?\.3333\d* 1 ", page.read_contents()))
            yield width, glyphs[1:-1], slant


def formulas(size):
    used = set()
    slanted = set()
    for page, (_, glyphs, slant) in enumerate(inspect(str(size), size, 17), 1):
        used.update(g[:2] for g in glyphs)
        if slant:
            slanted.add(page)
    expected = {(font, round(size * factor, 3))
                for font in (ROMAN, ITALIC, "SymbolMT") for factor in (1, .58)}
    expected.update({(ROMAN, round(size * .42, 3)), ("CambriaMath", size)})
    assert used == expected, (size, used ^ expected)
    assert slanted == {3, 4, 5, 6, 10}, (size, slanted)


def compare(name, output):
    data = read("cells")
    indices = read(name)
    assert len(indices) == len(data) * len(SIZES)
    measurements = {(int(r["size"]), int(r["page"])): r for r in indices}
    with (OUT / f"{output}.csv").open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.writer(file)
        writer.writerow("size,page,group,cell,unicode,symbol,class,tex_font,index_font,tex_gid,"
                        "index_gid,font_match,dx_symbol,dy_symbol,dx_y,tex_width,advance,dwidth,"
                        "object_width,origin_shift,max_error".split(","))
        for size in SIZES:
            errors, same_font, same_width = [], 0, 0
            pages = inspect(f"palette-{size}", size, len(data))
            for cell, (width, glyphs, slant) in zip(data, pages, strict=True):
                page = int(cell["page"])
                context = size, page
                index = measurements[context]
                assert all(cell[k] == index[k] for k in ("group", "cell", "code")), context
                char = chr(int(cell["code"]))
                assert all(g[:2] == (ITALIC, size) for g in (glyphs[0], glyphs[-1])), context
                assert (glyphs[0][2], glyphs[-1][2]) == (91, 92), context  # x and y
                # index may reserve space at the left of the italic x.
                # Compare positions relative to the x origin and keep the shift separately.
                shift = float(index["first"])
                last = float(index["last"]) - shift - (glyphs[-1][3] - glyphs[0][3])
                advance = float(index["advance"])
                dx = dy = ""
                distances = [abs(advance - width), abs(last)]
                if cell["class"] in ("space", "missing"):
                    assert len(glyphs) == 2, context
                    match = "n/a"
                else:
                    assert len(glyphs) == 3, context
                    mid = glyphs[1]
                    assert mid[:3] == (cell["pdf_font"], size, int(cell["gid"])), (context, mid)
                    assert slant == (cell["font"] == "Symbol" and cell["italic"] == "1"), context
                    match = all(cell[k] == index[k] for k in ("font", "gid", "italic"))
                    match = match and float(index["em"]) == size
                    same_font += int(match)
                    dx = float(index["second"]) - shift - (mid[3] - glyphs[0][3])
                    dy = float(index["dy"]) - (mid[4] - glyphs[0][4])
                    distances.extend((abs(dx), abs(dy)))
                error = max(distances)
                if cell["class"] != "missing":
                    errors.append(error)
                    same_width += abs(advance - width) < .01
                row = [size, page, cell["group"], cell["cell"], f"U+{ord(char):04X}", char,
                       cell["class"], cell["font"], index["font"], cell["gid"], index["gid"],
                       match, dx, dy, last, width, advance, advance - width, index["width"], shift, error]
                writer.writerow(round(value, 5) if isinstance(value, float) else value for value in row)
            available = sum(c["class"] not in ("space", "missing") for c in data)
            print(f"{name} {size} bp: font+glyph {same_font}/{available}, "
                  f"advance within 0.01 bp {same_width}/{len(errors)}, "
                  f"all positions and advance within 0.01 bp {sum(e < .01 for e in errors)}, "
                  f"within 1 px (400%, 96 DPI) {sum(e < .1875 for e in errors)}, "
                  f"median {median(errors):.4f}, max {max(errors):.4f} bp")


if __name__ == "__main__":
    for point_size in SIZES:
        formulas(point_size)
    print("Verified 51 reference pages, embedded fonts, sizes and adjacent text.")
    if (OUT / "before.csv").is_file():
        compare("before", "before-diff")
    compare("indices", "palette-diff")
