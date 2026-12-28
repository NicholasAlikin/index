"""Write glyph numbers for XeTeX's non-Unicode Windows Symbol font."""
from fontTools.ttLib import TTFont

with TTFont(r"C:\Windows\Fonts\symbol.ttf") as font:
    cmap = font["cmap"].getcmap(3, 0).cmap
    with open("symbol.tex", "w", encoding="ascii") as output:
        for code, name in cmap.items():
            output.write(r"\expandafter\def\csname gid%02X\endcsname{%d}" %
                         (code - 0xF000, font.getGlyphID(name)) + "\n")
