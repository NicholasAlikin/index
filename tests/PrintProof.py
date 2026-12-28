"""A4 print sheets at the original physical scale, no screenshots or fitting."""
import sys

from Proof import OUT, anchors, pdf

MM = 72 / 25.4
WIDTH, HEIGHT = 210 * MM, 297 * MM
GRAY = (.30, .36, .41)


def text(p, x, y, label, size=9):
    p.insert_text((x, y), label, fontsize=size, fontname="book",
                  fontfile="C:/Windows/Fonts/segoeui.ttf", color=GRAY)


def header(doc, size, caption):
    p = doc.new_page(width=WIDTH, height=HEIGHT)
    text(p, 32, 36, f"index   /   {size} пт     •     {caption}", 14)
    text(p, 32, 54, "A4, масштаб 100 %. Отключите подгонку под лист. По краям каждой формулы стоит прямая буква a.")
    x, y = 32, HEIGHT - 38
    p.draw_line((x, y), (x + 100*MM, y), color=GRAY, width=.6)
    for k in range(11):
        u = x + k*10*MM
        p.draw_line((u, y-3), (u, y+3), color=GRAY, width=.6)
    text(p, x+100*MM+9, y+3, "100 мм")
    text(p, WIDTH-116, y+3, f"{size} пт     /     {len(doc)} из 6")
    return p


def region(page, size):
    left, _, baseline = anchors(page, size)
    r = pdf.Rect()
    for kind, box in page.get_bboxlog():
        if kind.startswith("fill-"):
            r.include_rect(pdf.Rect(box))
    r = pdf.Rect(left-2, r.y0-2, r.x1+2, r.y1+2)
    assert page.rect.contains(r)
    return r, baseline - r.y0


def place(p, source, n, x, top, rect):
    target = rect + (x-rect.x0, top-rect.y0, x-rect.x0, top-rect.y0)
    assert target.x1 < WIDTH-25 and target.y1 < HEIGHT-55
    p.show_pdf_page(target, source, n-1, clip=rect)


def sheets(folder):
    doc, toc = pdf.open(), []
    for size in (10, 12, 14):
        with pdf.open(folder / f"{size}.pdf") as word, pdf.open(OUT / "latex" / f"{size}.pdf") as tex:
            toc.append([1, f"{size} пт", len(doc)+1])
            p = header(doc, size, "Корень, индекс и четыре формулы из приложения")
            y = 70
            for n in range(1, 7):
                p.draw_line((32, y), (WIDTH-32, y), color=(.81, .84, .87), width=.45)
                y += 6
                for src, name in ((word, "index"), (tex, "XeLaTeX")):
                    rect, ascent = region(src[n-1], size)
                    text(p, 32, y+ascent, f"{n:02}    {name}")
                    place(p, src, n, 106, y, rect)
                    y += rect.height + 5
                y += 8
            text(p, 32, min(y+20, HEIGHT-69), "Word автоматически выровнял формулы index при вставке. В обеих версиях сохранён исходный масштаб.")
            p = header(doc, size, "Стиль, индексы и составные знаки")
            text(p, 83, 80, "index   /   вставка в Word", 10)
            text(p, 330, 80, "XeLaTeX", 10)
            y = 92
            for n in range(7, 18):
                p.draw_line((32, y), (WIDTH-32, y), color=(.81, .84, .87), width=.45)
                boxes = [region(s[n-1], size) for s in (word, tex)]
                baseline = y + 6 + max(a for _, a in boxes)
                text(p, 32, baseline, f"{n:02}")
                for (rect, ascent), src, x in zip(boxes, (word, tex), (83, 330)):
                    place(p, src, n, x, baseline-ascent, rect)
                y = baseline + max(r.height-a for r, a in boxes) + 10
    doc.set_toc(toc)
    doc.set_metadata({"title": "Сравнение index и XeLaTeX для печати в масштабе 100 %", "author": "index"})
    doc.subset_fonts()
    path = folder / "print.pdf"
    doc.save(path, garbage=4, deflate=True)
    with pdf.open(path) as output:
        for p in output:
            assert not p.get_images(full=True)
            sizes = [s["size"] for s in p.get_texttrace() if s["font"] == "TimesNewRomanPSMT"
                     for c in s["chars"] if c[0] == 97]
            assert len(sizes) >= (44 if p.number % 2 else 24)
            assert all(abs(n - (10 + 2*(p.number//2))) < .031 for n in sizes)
    print(path, "6 pages, A4, 102 vector samples")


if __name__ == "__main__":
    sheets(OUT / (sys.argv[1] if len(sys.argv) > 1 else "proof"))
