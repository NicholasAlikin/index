"""Use the actual symbol cells as input, but TeX's own spacing classes."""
import csv
import json
import re
from functools import cache
from pathlib import Path

from fontTools.agl import toUnicode
from fontTools.ttLib import TTFont

ROOT = Path(__file__).resolve().parents[2]
TEX = Path("C:/tools/cygwin/usr/share/texmf-dist")
SPACES = {"\u200b": 0, "\u200a": 1, "\u2009": 3, "\u2005": 4.5, "\u2004": 6, "\u2003": 18}


def cells():
    source = (ROOT / "src/ui/PaletteData.cpp").read_text(encoding="utf-8")
    groups = source.split("const Group groups[] = {", 1)[1].split("};", 1)[0]
    rows = re.findall(r'\{L"[^"]+",\s*L"[^"]+",\s*\d+,\s*(L"[^"]+"|\{[^}]*\}|[^,]+)', groups)
    if len(rows) != 20:
        raise ValueError("Check PaletteData.cpp group format before running the proof")
    for group in (0, 1, 3, 4, 5, 6, 7, 8, 9):
        row = rows[group]
        if row.startswith("{"):
            cells = [s[2] if s.startswith("L'") else chr(int(s, 0))
                     for s in map(str.strip, row[1:-1].split(","))]
        else:
            cells = json.loads(row[1:])  # wide string including \u escapes
        for cell, char in enumerate(cells):
            if char != "\0":
                yield group, cell, char


def classes():
    table = (TEX / "tex/latex/unicode-math/unicode-math-table.tex").read_text(encoding="utf-8")
    return {chr(int(code, 16)): kind for code, kind in
            re.findall(r'UnicodeMathSymbol\{"([0-9A-F]+)\}\{[^}]+\}\{\\math(\w+)\}', table)}


def symbol_codes():
    afm = (TEX / "fonts/afm/adobe/symbol/psyr.afm").read_text(encoding="latin-1")
    result = {toUnicode(name): int(code) for code, name in
              re.findall(r'C (\d+) ; WX \S+ ; N (\S+) ;', afm)}
    # Windows phi glyph shapes and Unicode aliases differ from the Adobe names.
    result.update(dict(zip("ΔΩμϕφ⟨⟩·", (0x44, 0x57, 0x6D, 0x66, 0x6A, 0xE1, 0xF1, 0xD7))))
    return result


SYMBOL = symbol_codes()
# Independent of the application's PUA table. In this font the name of a
# triangle refers to its vertical edge, not the direction of its apex.
EXTRA = dict(zip("≪≫≜∐℧⋯⋮⋰⋱∥∵∡∢△□▭▱↗↙↘↖↦○⊙ℏℓ∓∘ℝℤℂℚℕ≺≻⊲⊳≃≙≐ƛ⋂⋃⤢⤡↕⇕⇄⥂⥄⇌\uf084\uf085⟦⟧",
                 """lessmuch greatermuch deltaequal coproduct mho
                 midhorizellipsis vertellipsis upslopeellipsis downslopeellipsis
                 parallelto because measuredangle sphericalangle triangle box rectangle
                 parallelogram arrownortheast arrowsouthwest arrowsoutheast arrownorthwest
                 arrowbarright circle circledot planckover2pi lscript minusplus ringoperator
                 Rbb Zbb Cbb Qbb Nbb precedes follows triangleright triangleleft
                 asymptequal estimates approachlimit lambdabar intersection union
                 arrownesw arrownwse arrowlongbothv arrowdbllongbothv arrowpairrightleft
                 arrowrtoversmallarrowlt smallarrowltoverarrowrt harpoonrightleft
                 harpoonrtoversmallharpoonlt smallharpoonrtoverharpoonlt
                 leftwhitesqbracket rightwhitesqbracket""".split(), strict=True))


@cache
def face(filename):
    base, _, idx = filename.partition(":")
    font = TTFont(Path("C:/Windows/Fonts") / base, fontNumber=int(idx or 0))
    cmap = font["cmap"].getcmap(3, 0)
    return font, cmap.cmap if cmap else font.getBestCmap()


def pick(char):
    if char in EXTRA:
        _, cmap = face("mtextra.ttf")
        code = next((k for k, name in cmap.items() if name == EXTRA[char]), None)
        return "mtextra.ttf", code, 0
    if char in SYMBOL:
        return "symbol.ttf", 0xF000 + SYMBOL[char], int(char.islower())
    if char == "†":
        return "times.ttf", ord(char), 0
    if char in "§¶":
        return "cambria.ttc:0", ord(char), 0
    if char.islower() and ord(char) < 0x400:
        return "cambriai.ttf", ord(char), 0
    return "cambria.ttc:1", ord(char), 0


def prepare():
    kinds = classes()
    with open("symbols.txt", "w", encoding="ascii") as numbers, \
            open("cells.tex", "w", encoding="ascii") as tex, \
            open("cells.csv", "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow("page,group,cell,code,class,font,pdf_font,italic,gid".split(","))
        for page, (group, cell, char) in enumerate(cells(), start=1):
            print(group, cell, ord(char), file=numbers)
            kind = "rel" if char in "\uf084\uf085" else kinds.get(char, "ord")
            family = pdf_name = ""
            italic = gid = 0
            if char in SPACES:
                kind = "space"
                item = rf"\mkern{SPACES[char]}mu"
            else:
                filename, code, slant = pick(char)
                font, cmap = face(filename)
                if code not in cmap:
                    # Preserve the page index and mark the unavailable reference.
                    kind, item = "missing", r"\kern0pt"
                else:
                    family, pdf_name = (font["name"].getDebugName(i) for i in (1, 6))
                    gid = font.getGlyphID(cmap[code])
                    italic = int(bool(slant or font["head"].macStyle & 2))
                    cls = kind if kind in {"rel", "bin", "op", "open", "close", "punct"} else "ord"
                    glyph = rf"\cellglyph{{{filename}}}{{{slant/3:.6f}}}{{{gid}}}"
                    item = rf"\math{cls}{{{glyph}}}"
            print(r"\sample{x" + item + " y}", file=tex)
            writer.writerow([page, group, cell, ord(char), kind, family, pdf_name, italic, gid])
    print(f"Prepared {page} symbol cells")


if __name__ == "__main__":
    prepare()
