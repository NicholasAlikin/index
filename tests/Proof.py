"""Verify ProofWord output against the hand-composed XeLaTeX pages."""
import csv
import io
import struct
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import numpy as np
from scipy import ndimage

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "build/stage7"
sys.path.append(str(OUT / "pdf"))
import olefile
import pymupdf as pdf

NS = dict(w="http://schemas.openxmlformats.org/wordprocessingml/2006/main",
          r="http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          v="urn:schemas-microsoft-com:vml", o="urn:schemas-microsoft-com:office:office")
DPI = 384  # 400% on a 96 dpi monitor
SCALE = DPI / 72


def check_wmf(data):
    pos = 40 if data[:4] == b"\xd7\xcd\xc6\x9a" else 18
    fraction = None
    contours = points = 0
    while pos < len(data):
        words, fn = struct.unpack_from("<IH", data, pos)
        end = pos + 2 * words
        assert words >= 3 and end <= len(data)
        if fn == 0x626 and data[pos+10:pos+18] == b"indexBL1":
            fraction = struct.unpack_from("<I", data, pos+18)[0] / 1e6
        assert fn not in (0x521, 0xA32), "Text disables Word's WMF smoothing"
        if fn == 0x538:
            count = struct.unpack_from("<H", data, pos + 6)[0]
            sizes = struct.unpack_from(f"<{count}H", data, pos + 8)
            assert all(n >= 3 for n in sizes)
            assert end == pos + 8 + count * 2 + sum(sizes) * 4
            contours += count
            points += sum(sizes)
        assert fn not in (0x940, 0xB41, 0xD33, 0xF43)
        pos = end
    assert points and fraction is not None and 0 <= fraction <= 1
    return fraction, contours, points


def document(folder, size):
    # Inspect the original Word save, never a postprocessed copy.
    with zipfile.ZipFile(folder / f"{size}.docx") as dst:
        rels = {r.attrib["Id"]: r.attrib["Target"] for r in ET.fromstring(dst.read("word/_rels/document.xml.rels"))}
        doc = ET.fromstring(dst.read("word/document.xml"))
        used = set()
        for i, run in enumerate(doc.findall(".//w:r[w:object]", NS), 1):
            ole = run.find("w:object/o:OLEObject", NS)
            shape = run.find("w:object/v:shape", NS)
            assert ole.attrib["ProgID"] == "Equation.index.1" and ole.attrib["ShapeID"] == shape.attrib["id"]
            contents = []
            for node in (ole, shape.find("v:imagedata", NS)):
                path = rels[node.attrib["{%s}id" % NS["r"]]]
                assert path not in used
                used.add(path)
                contents.append(dst.read("word/" + path))
            with olefile.OleFileIO(io.BytesIO(contents[0])) as storage:
                source = storage.openstream("Contents").read()
            assert source.startswith(b"INDX\x01\x00")
            (folder / f"{size}-{i}.indx").write_bytes(source)
            fields = source.decode("utf-16le")
            end = 4 + ord(fields[3])
            value = fields[4:end]
            if i == 2:
                assert value == "a\x011\x03f"
            if i in (3, 4, 5, 6):
                # Large operators can look alike in linear text. In particular
                # the lower-only templates must not acquire an empty upper slot.
                operators = [ord(c) for c in value if 0xe170 <= ord(c) < 0xe1ca]
                assert operators == {3: [0xe172], 4: [0xe17f], 5: [0xe180]*2, 6: [0xe18a]*2}[i]
            if i in (7, 8):
                assert value == "a=b" and list(map(ord, fields[-3:])) == [3, i-7, 0]
            if i == 13:
                assert value.endswith("\x04Γ\x03") and "\ue18c" in value
            if i in (14, 15):
                assert ord(fields[4]) == (0xe179 if i == 14 else 0xe177)
            profile = fields[end+2:end+2+ord(fields[end+1])]
            for line in (f"Full={size} pt", "Text=Times New Roman", "Function=Times New Roman",
                         "Number=Times New Roman", "Variable=Times New Roman,I", "Symbol=Symbol",
                         "LCGreek=Symbol,I", "UCGreek=Symbol", "MTExtra=MT Extra",
                         "Script=58 %", "ScriptScript=42 %", "Symbol=150 %", "SubSymbol=100 %"):
                assert line in profile.splitlines(), (size, i, line)
            if i == 18:
                assert value == "x" + "\x02x"*6 + "\x03"*6 + "\n\ue118\x04\x03\n"
            if i == 19:
                assert value == "x+"*511 + "xy"
            pos = run.find("w:rPr/w:position", NS)
            position = int(pos.attrib["{%s}val" % NS["w"]]) / 2 if pos is not None else 0
            wmf = contents[1]
            start = 40 if wmf[:4] == b"\xd7\xcd\xc6\x9a" else 18
            assert wmf[start+10:start+20] == b"MathType\0\0"
            delta = struct.unpack_from("<H", wmf, start+20)[0] / 16
            if i != 19:  # last shape is manually resized in Word
                assert position == -delta, (size, i, position, delta)
            yield position, *check_wmf(contents[1])


def anchors(page, size=None):
    traces = page.get_texttrace()
    letters = [(c[2], s["size"]) for s in traces if s["font"] == "TimesNewRomanPSMT"
               for c in s["chars"] if c[0] == 97]
    text = [letter[0] for letter in letters]
    assert len(text) >= 2 and abs(text[0][1] - text[-1][1]) < .02
    if size is not None:
        # Word 16.0.17932 writes 9.974 and 14.026 for 10 and 14 pt.
        assert all(abs(letters[i][1] - size) < .03 for i in (0, -1))
    return text[0][0], text[-1][0], text[0][1]


def frame(page, depth, size):
    # Word places a form XObject by a six-operand PDF transformation.
    assert not page.get_images(full=True)
    (ref, name, _, box), = page.get_xobjects()
    stream = page.read_contents().split(b"cm\r\n/" + name.encode() + b" Do")
    assert len(stream) == 2, page.number
    matrix = pdf.Matrix(*map(float, stream[0].split()[-6:]))
    rect = pdf.Rect(box) * matrix * page.transformation_matrix
    paths = page.get_drawings()
    assert paths and all(d["type"] == "f" and d["fill"] == (0., 0., 0.) for d in paths)
    bounds = pdf.Rect(rect.x0 - .1, rect.y0 - .1, rect.x1 + .1, rect.y1 + .1)
    assert all(bounds.contains(d["rect"]) for d in paths), page.number
    assert page.rect.contains(rect)
    baseline = anchors(page, size)[2]
    return rect, baseline - (rect.y1 - depth * rect.height), sum(len(d["items"]) for d in paths)


def raster(page, left, right, y):
    # Align to the neighbouring text, never to the equation's bounding box.
    matrix = pdf.Matrix(SCALE, 0, 0, SCALE, -left*SCALE, -y*SCALE)
    bm = page.get_pixmap(matrix=matrix, colorspace=pdf.csGRAY, alpha=True,
                         clip=pdf.Rect(left, y-105, right, y+105))
    a = np.frombuffer(bm.samples, np.uint8).reshape((bm.height, bm.width, 2))
    ink = a[..., 1] > 127
    return ink, bm.x, bm.y


def root_offset(page, size):
    # Independent of the WMF metadata. Compare the last ink row of the
    # italic a under the radical with both upright a's at 8 pixels per pt.
    left, right, baseline = anchors(page, size)
    clip = pdf.Rect(left-2, baseline-2*size, right+size, baseline+size)
    bm = page.get_pixmap(matrix=pdf.Matrix(8, 8), colorspace=pdf.csGRAY, clip=clip)
    ink = np.frombuffer(bm.samples, np.uint8).reshape((bm.height, bm.width)) < 128
    labels, count = ndimage.label(ink, np.ones((3, 3)))
    assert count == 4, (size, "expected a, radical, radicand and a", count)
    a, hook, inner, last = sorted(ndimage.find_objects(labels), key=lambda bounds: bounds[1].start)
    assert a[0].stop == last[0].stop and hook[0].start < inner[0].start
    return (last[0].stop - inner[0].stop) / 8


def masks(page, tex, size):
    values = []
    for p in (page, tex):
        x, last, y = anchors(p, size)
        values.append(raster(p, x + size*(1+909/2048), last-size/2, y))
    width = max(v.shape[1]+x for v, x, _ in values) + 2
    images = []
    for ink, x, y in values:
        result = np.zeros((1200, width), dtype=bool)
        result[600+y:600+y+ink.shape[0], 1+x:1+x+ink.shape[1]] = ink
        assert ink.any() and ink.mean() < .5
        images.append(result)
    a, b = images
    if page.number == 1:
        # Count diagonal contact as touching. The reference itself can
        # have a collision with this mix of Times Italic and Symbol.
        labels, count = ndimage.label(a, np.ones((3, 3)))
        assert count == 3, (size, "a_1f", count)
        spans = sorted((x.start, x.stop) for _, x in ndimage.find_objects(labels))
        assert spans[1][1] < spans[2][0], (size, "1 and f", spans)
    if page.number == 16:
        # Transparent counters in the contour integral, 0 and italic a.
        holes = ndimage.binary_fill_holes(a) & ~a
        areas = np.bincount(ndimage.label(holes)[0].ravel())
        assert (areas[1:] > 12).sum() >= 4, areas
    def width_pt(mask):
        columns = np.flatnonzero(mask.any(axis=0))
        return (columns[-1] - columns[0] + 1) / SCALE
    # Also report the shape difference without the horizontal OLE margin.
    # Preserve the measured baseline and the physical scale in both tests.
    c, d = (np.roll(m, -np.flatnonzero(m.any(axis=0))[0], axis=1) for m in images)
    return (width_pt(a), width_pt(b), int((a ^ b).sum()), int((a | b).sum()),
            int((c ^ d).sum()), int((c | d).sum()))


def verify(folder):
    with (folder / "compare.csv").open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.writer(file)
        writer.writerow("pt,page,position,aligned_above,contours,wmf_points,pdf_edges,"
                        "width,height,ink_width,tex_width,xor_pixels,union_pixels,left_xor,left_union".split(","))
        for size in (10, 12, 14):
            rows = list(document(folder, size))
            with pdf.open(folder / f"{size}.pdf") as adjusted, \
                    pdf.open(OUT / "latex" / f"{size}.pdf") as tex:
                assert len(adjusted) == len(rows) == 19 and len(tex) == 17
                offsets = [root_offset(doc[0], size) for doc in (adjusted, tex)]
                assert abs(offsets[0] - offsets[1]) <= .5, (size, offsets)
                print(size, "pt, root ink above text (Word, TeX)", offsets)
                errors = []
                for i, (pos, depth, contours, points) in enumerate(rows):
                    rect, residual, edges = frame(adjusted[i], depth, size)
                    assert edges >= points - contours*2, (size, i, points, contours, edges)
                    assert abs(residual) <= .5, (size, i, residual)
                    if i == 18:
                        assert rect.width / rect.height > 400 and contours >= 1024
                    pixels = masks(adjusted[i], tex[i], size) if i < 17 else []
                    errors.append(abs(residual))
                    writer.writerow([size, i+1, pos, round(residual, 4), contours, points, edges,
                                     round(rect.width, 3), round(rect.height, 3), *pixels])
                print(size, "pt, 19 objects, max baseline error (pt)", round(max(errors), 4))


if __name__ == "__main__":
    verify(OUT / (sys.argv[1] if len(sys.argv) > 1 else "proof"))
