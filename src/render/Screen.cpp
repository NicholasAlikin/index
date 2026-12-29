#include "Output.h"
#include "Fonts.h"
#include <d2d1.h>
#include <algorithm>
#include <cmath>

namespace Render {
using Microsoft::WRL::ComPtr;
#ifdef INDEX_RENDER_TEST
static HRESULT nextPaint = S_OK;
void FailNextPaint(HRESULT failure) { nextPaint = failure; }
#endif

FormulaLayout Layout(const FormulaData& data)
{
    return FormulaLayout(data, SystemFonts());
}

RECT PixelRect(Box box, ViewTransform view)
{
    const auto a = view.Screen({box.left, box.top}), b = view.Screen({box.right, box.bottom});
    const auto x = std::lround(a.x), y = std::lround(a.y);
    return {x, y, (std::max)(x+1, std::lround(b.x)), (std::max)(y+1, std::lround(b.y))};
}

static CaretRects Strokes(const FormulaLayout& layout, int pos, Box caret, ViewTransform view, UINT dpi,
                          bool drop, bool selected)
{
    // Both strokes are one logical screen pixel, independent of formula zoom
    // and of the fractional position of the insertion stop.
    const LONG pen = (std::max)(1, MulDiv(1, dpi, 96));
    auto stem = PixelRect(caret, view);
    stem.right = stem.left + pen;
    const auto line = layout.InputLine(pos, drop);
    if (!line || selected) return {stem, {}};
    if (!layout.Stops()[pos].blank && line->Height() > 0) {
        // Clear the last pixel of the whole row, including nested objects.
        stem.top = (std::min)(stem.top, LONG(std::floor(view.Screen({0, line->top}).y)) - 1);
        stem.bottom = LONG(std::ceil(view.Screen({0, line->bottom}).y)) + 1 + pen;
    }
    const auto span = PixelRect(*line, view);
    return {stem, {span.left, stem.bottom - pen, span.right, stem.bottom}};
}

CaretRects PixelCaret(const FormulaLayout& layout, const Formula& f, ViewTransform view, UINT dpi)
{
    return Strokes(layout, f.Caret(), layout.InputCaret(f), view, dpi, false, f.Selected());
}

CaretRects DropCaret(const FormulaLayout& layout, int position, ViewTransform view, UINT dpi)
{
    return Strokes(layout, position, layout.Caret(position), view, dpi, true, false);
}

namespace {
void Fill(HDC dc, RECT rect, COLORREF color)
{
    ::SetDCBrushColor(dc, color);
    ::FillRect(dc, &rect, static_cast<HBRUSH>(GetStockObject(DC_BRUSH)));
}

void Fields(HDC dc, const FormulaLayout& layout, ViewTransform view, const Formula& f)
{
    for (auto box : layout.SelectionBoxes(f))
        Fill(dc, PixelRect(box, view), RGB(186, 218, 255));
    for (int i = 0; i <= f.Size(); ++i) {
        const auto& stop = layout.Stops()[i];
        if (!stop.blank) continue;
        auto box = layout.Cell(i);
        const auto r = PixelRect(box, view);
        const auto pen = (std::clamp)(std::lround(stop.em * view.scale / 20), 1L, 2L);
        const auto green = RGB(0, 135, 0);
        for (auto x = r.left; x < r.right; x += 4 * pen) {
            const auto end = (std::min)(x + 2 * pen, r.right);
            Fill(dc, {x, r.top, end, r.top + pen}, green);
            Fill(dc, {x, r.bottom - pen, end, r.bottom}, green);
        }
        for (auto y = r.top; y < r.bottom; y += 4 * pen) {
            const auto end = (std::min)(y + 2 * pen, r.bottom);
            Fill(dc, {r.left, y, r.left + pen, end}, green);
            Fill(dc, {r.right - pen, y, r.right, end}, green);
        }
    }
}

class Screen {
public:
    bool Draw(HDC dc, RECT clip, const FormulaLayout& layout, ViewTransform view) {
        if (!factory_ && FAILED(D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, factory_.GetAddressOf())))
            return false;
        view.origin.x -= clip.left;
        view.origin.y -= clip.top;
        for (int pass = 0; pass < 2; ++pass) {
            if (!target_) {
                const auto props = D2D1::RenderTargetProperties(D2D1_RENDER_TARGET_TYPE_DEFAULT,
                    D2D1::PixelFormat(DXGI_FORMAT_B8G8R8A8_UNORM, D2D1_ALPHA_MODE_IGNORE), 96, 96);
                if (FAILED(factory_->CreateDCRenderTarget(&props, &target_))) return false;
            }
            const auto status = Paint(dc, clip, layout, view);
            if (SUCCEEDED(status)) return true;
            target_.Reset();
            if (status != D2DERR_RECREATE_TARGET) break;
        }
        return false;
    }
private:
    HRESULT Paint(HDC dc, RECT clip, const FormulaLayout& layout, ViewTransform view) {
#ifdef INDEX_RENDER_TEST
        if (FAILED(nextPaint)) return std::exchange(nextPaint, S_OK);
#endif
        auto hr = target_->BindDC(dc, &clip);
        if (FAILED(hr)) return hr;
        const auto color = GetSysColor(COLOR_WINDOWTEXT);
        ComPtr<ID2D1SolidColorBrush> brush;
        hr = target_->CreateSolidColorBrush(D2D1::ColorF(GetRValue(color)/255.f, GetGValue(color)/255.f,
                                                       GetBValue(color)/255.f), &brush);
        if (FAILED(hr)) return hr;
        std::vector<DWRITE_GLYPH_OFFSET> offsets;
        for (const auto& r : layout.Runs())
            if (r.glyphs.ids.size() > offsets.capacity()) offsets.reserve(r.glyphs.ids.size());
        target_->BeginDraw();
        target_->SetAntialiasMode(D2D1_ANTIALIAS_MODE_PER_PRIMITIVE);
        target_->SetTextAntialiasMode(D2D1_TEXT_ANTIALIAS_MODE_GRAYSCALE);
        const auto scale = float(view.scale);
        const auto transform = D2D1::Matrix3x2F::Scale(scale, scale) *
                               D2D1::Matrix3x2F::Translation(float(view.origin.x), float(view.origin.y));
        target_->SetTransform(transform);
        for (const auto& shape : layout.Shapes()) {
            ComPtr<ID2D1PathGeometry> path;
            ComPtr<ID2D1GeometrySink> sink;
            if (FAILED(hr = factory_->CreatePathGeometry(&path)) || FAILED(hr = path->Open(&sink))) break;
            auto point = [](Point p) { return D2D1::Point2F(float(p.x), float(p.y)); };
            sink->BeginFigure(point(shape.path.front()), D2D1_FIGURE_BEGIN_FILLED);
            for (size_t i = 1; i < shape.path.size(); ++i) sink->AddLine(point(shape.path[i]));
            sink->EndFigure(D2D1_FIGURE_END_CLOSED);
            if (FAILED(hr = sink->Close())) break;
            target_->FillGeometry(path.Get(), brush.Get());
        }
        for (const auto& r : layout.Runs()) {
            const auto& g = r.glyphs;
            offsets.clear();
            for (auto p : g.offsets) offsets.push_back({float(p.x), float(-p.y)});
            DWRITE_GLYPH_RUN run{Native(r.face), float(r.em), UINT32(g.ids.size()), g.ids.data(),
                                 g.advances.data(), offsets.data(), FALSE, 0};
            target_->DrawGlyphRun({float(r.origin.x), float(r.origin.y)}, &run, brush.Get(),
                                  DWRITE_MEASURING_MODE_NATURAL);
        }
        const HRESULT result = target_->EndDraw();
        return FAILED(result) ? result : hr;
    }
    ComPtr<ID2D1Factory> factory_;
    ComPtr<ID2D1DCRenderTarget> target_;
};
}

void DrawScreen(HDC dc, RECT clip, const FormulaLayout& layout, ViewTransform view,
                const Formula* editing, const CaretRects* caret)
{
    if (clip.right <= clip.left || clip.bottom <= clip.top || view.scale <= 0) return;
    static Screen screen;
    const int saved = SaveDC(dc);
    if (!saved) return;
    IntersectClipRect(dc, clip.left, clip.top, clip.right, clip.bottom);
    if (editing) Fields(dc, layout, view, *editing);
    try {
        if (!screen.Draw(dc, clip, layout, view)) DrawCurves(dc, layout, view);
    } catch (const std::bad_alloc&) {
        DrawCurves(dc, layout, view);
    }
    if (caret) {
        const auto ink = ::GetSysColor(COLOR_WINDOWTEXT);
        Fill(dc, caret->stem, ink);
        if (!IsRectEmpty(&caret->underline)) Fill(dc, caret->underline, ink);
    }
    RestoreDC(dc, saved);
}
}
