#include "render/Output.h"
#include <array>
#include <fstream>
#include <iomanip>
#include <iostream>
#include <stdexcept>

namespace {
// A row in indices.csv corresponds to one 256 x 160 gray image, top down.
// The first x starts at (16,96) in both this raster and the PDF raster.
void WritePixels(std::ofstream& stream, const FormulaLayout& layout, double first)
{
    constexpr RECT box{0, 0, 256, 160};
    constexpr double scale = 384. / 72;
    BITMAPINFO info{};
    info.bmiHeader = {sizeof(BITMAPINFOHEADER), box.right, -box.bottom, 1, 32, BI_RGB};
    struct Bitmap {
        HDC dc = CreateCompatibleDC(nullptr);
        HBITMAP image = nullptr;
        ~Bitmap() { if (dc) DeleteDC(dc); if (image) DeleteObject(image); }
    } bitmap;
    void* bits = nullptr;
    bitmap.image = CreateDIBSection(bitmap.dc, &info, DIB_RGB_COLORS, &bits, nullptr, 0);
    if (!bitmap.dc || !bitmap.image || !bits || !SelectObject(bitmap.dc, bitmap.image))
        throw std::runtime_error("Cannot create the palette test bitmap");
    FillRect(bitmap.dc, &box, static_cast<HBRUSH>(GetStockObject(WHITE_BRUSH)));
    Render::DrawScreen(bitmap.dc, box, layout, {scale, {16 - scale * first, 96 - scale * layout.Baseline()}});
    GdiFlush();
    std::array<char, box.right * box.bottom> gray;
    auto* p = static_cast<const BYTE*>(bits);
    for (auto& pixel : gray) {
        pixel = static_cast<char>((29 * p[0] + 150 * p[1] + 77 * p[2] + 128) >> 8);
        p += 4;
    }
    stream.write(gray.data(), gray.size());
}
}

// Run from the repository root after tests/latex/build.ps1. The input is a
// snapshot of the symbol cells in PaletteData.cpp, shared with the XeLaTeX test.
void RenderPaletteProof()
{
    std::ifstream input("build/stage7/latex/symbols.txt");
    if (!input) throw std::runtime_error("Run tests/latex/build.ps1 first");
    std::wofstream out("build/stage7/latex/indices.csv");
    std::ofstream pixels("build/stage7/latex/indices.gray", std::ios::binary);
    pixels.exceptions(std::ios::failbit | std::ios::badbit);
    out.exceptions(std::ios::failbit | std::ios::badbit);
    out << "page,size,group,cell,code,width,advance,first,second,dy,last,font,italic,gid,em\n"
        << std::setprecision(10);
    FormulaData data;
    data.text = L"x y";
    data.marks.resize(data.text.size());
    int page = 0, group, cell, code;
    while (input >> group >> cell >> code) {
        ++page;
        if (code < 32 || code > 65535 || Tpl::Reserved(wchar_t(code)))
            throw std::runtime_error("Invalid symbol in symbols.txt");
        data.text[1] = wchar_t(code);
        for (int size : {10, 12, 14}) {
            data.profile.sizes[0] = {double(size), Unit::Pt};
            const auto layout = Render::Layout(data);
            const auto& stops = layout.Stops();
            double x[] = {stops[0].x, stops[1].x, stops[2].x};
            double y = 0, em = 0;
            GlyphId gid = 0;
            FontStyle font;
            for (const auto& run : layout.Runs()) {
                const auto& g = run.glyphs;
                for (int pos = run.first; pos < run.end; ++pos) {
                    const auto idx = g.clusters.at(pos - run.first);
                    x[pos] = run.origin.x + g.offsets.at(idx).x;
                    for (int i = 0; i < idx; ++i) x[pos] += g.advances[i];
                    if (pos == 1) {
                        gid = g.ids.at(idx);
                        y = run.origin.y + g.offsets[idx].y - layout.Baseline();
                        em = run.em;
                        font = run.face->style;
                    }
                }
            }
            WritePixels(pixels, layout, x[0]);
            out << page << ',' << size << ',' << group << ',' << cell << ',' << code << ','
                << layout.Size().Width() << ',' << layout.Advance() << ',' << x[0] << ','
                << x[1] << ',' << y << ',' << x[2] << ',' << font.name << ','
                << font.italic << ',' << gid << ',' << em << '\n';
        }
    }
    if (!input.eof() || !page) throw std::runtime_error("Invalid symbols.txt");
    out.close();
    pixels.close();
    std::cout << "Wrote index metrics for " << page << " symbol cells at 10, 12, 14 pt\n";
}
