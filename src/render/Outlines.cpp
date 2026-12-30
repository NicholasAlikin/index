#include "Output.h"
#include "Fonts.h"
#include <d2d1.h>
#include <algorithm>
#include <cmath>

namespace Render {
namespace {
constexpr double himetric = 2540. / 72;
constexpr double pad = .5;
constexpr double tolerance = .02;

Point Mid(Point a, Point b) { return {(a.x + b.x) / 2, (a.y + b.y) / 2}; }

double DistanceSquared(Point p, Point a, Point b)
{
    const double x = b.x - a.x, y = b.y - a.y;
    const auto len = x*x + y*y;
    const auto u = len ? (std::clamp)(((p.x - a.x)*x + (p.y - a.y)*y) / len, 0., 1.) : 0.;
    const double dx = p.x - a.x - u*x, dy = p.y - a.y - u*y;
    return dx*dx + dy*dy;
}

// DirectWrite calls the sink synchronously. All coordinates remain in points
// until the destination-specific rounding in Pixel().
class Outline final : public IDWriteGeometrySink {
public:
    Outline(HDC dc, Point origin, Point scale, bool wmf)
        : dc_(dc), offset_(origin), scale_(scale), wmf_(wmf) {}
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID id, void** obj) override {
        if (!obj) return E_POINTER;
        *obj = nullptr;
        if (id != __uuidof(IUnknown) && id != __uuidof(IDWriteGeometrySink)) return E_NOINTERFACE;
        *obj = this;
        AddRef();
        return S_OK;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return 2; }
    ULONG STDMETHODCALLTYPE Release() override { return 1; }
    void STDMETHODCALLTYPE SetFillMode(D2D1_FILL_MODE) override {}
    void STDMETHODCALLTYPE SetSegmentFlags(D2D1_PATH_SEGMENT) override {}
    void STDMETHODCALLTYPE BeginFigure(D2D1_POINT_2F p, D2D1_FIGURE_BEGIN) override {
        Start(Map(p));
    }
    void STDMETHODCALLTYPE AddLines(const D2D1_POINT_2F* points, UINT count) override {
        for (UINT i = 0; i < count && ok_; ++i) Line(Map(points[i]));
    }
    void STDMETHODCALLTYPE AddBeziers(const D2D1_BEZIER_SEGMENT* curves, UINT count) override {
        for (UINT i = 0; i < count && ok_; ++i) {
            const auto& c = curves[i];
            const Point b = Map(c.point1), d = Map(c.point2), end = Map(c.point3);
            if (wmf_) Flatten(last_, b, d, end, 0);
            else {
                const POINT path[]{Pixel(b), Pixel(d), Pixel(end)};
                if (!PolyBezierTo(dc_, path, 3)) ok_ = false;
            }
        }
    }
    void STDMETHODCALLTYPE EndFigure(D2D1_FIGURE_END) override {
        if (!wmf_ && !CloseFigure(dc_)) ok_ = false;
    }
    HRESULT STDMETHODCALLTYPE Close() override { return ok_ ? S_OK : E_FAIL; }

    bool Draw(const FormulaLayout& layout) {
        SelectObject(dc_, GetStockObject(NULL_PEN));
        SelectObject(dc_, GetStockObject(BLACK_BRUSH));
        SetPolyFillMode(dc_, WINDING);
        if (!wmf_ && !BeginPath(dc_)) return false;
        for (const auto& shape : layout.Shapes()) {
            if (wmf_ && points_.size() > 24000 && !Flush()) return false;
            Start(shape.path.front());
            for (size_t i = 1; i < shape.path.size(); ++i) Line(shape.path[i]);
            EndFigure(D2D1_FIGURE_END_CLOSED);
        }
        // Even one TextOut record disables Word's smoothing for the entire WMF.
        // Use the editor's glyph outlines for letters, scripts and MATH assemblies alike.
        for (const auto& run : layout.Runs()) {
            origin_ = run.origin;
            const auto& g = run.glyphs;
            auto* font = Native(run.face);
            // Bound record sizes without separating the contours of one glyph.
            for (size_t i = 0; i < g.ids.size() && ok_; ++i) {
                if (wmf_ && points_.size() > 24000 && !Flush()) return false;
                const DWRITE_GLYPH_OFFSET offset{float(g.offsets[i].x), float(-g.offsets[i].y)};
                if (FAILED(font->GetGlyphRunOutline(float(run.em), &g.ids[i], &g.advances[i],
                    &offset, 1, FALSE, FALSE, this))) ok_ = false;
                origin_.x += g.advances[i];
            }
        }
        if (wmf_) return ok_ && Flush();
        if (ok_ && EndPath(dc_) && FillPath(dc_)) return true;
        AbortPath(dc_);
        return false;
    }
private:
    Point Map(D2D1_POINT_2F p) const { return {origin_.x + p.x, origin_.y + p.y}; }
    POINT Pixel(Point p) {
        POINT r{std::lround(offset_.x + p.x * scale_.x), std::lround(offset_.y + p.y * scale_.y)};
        if (wmf_ && (r.x < -32768 || r.y < -32768 || r.x > 32767 || r.y > 32767)) ok_ = false;
        return r;
    }
    void Start(Point p) {
        if (wmf_) {
            if (counts_.size() >= 32767) { ok_ = false; return; }
            counts_.push_back(0);
            Line(p);
        } else {
            const auto q = Pixel(p);
            if (!MoveToEx(dc_, q.x, q.y, nullptr)) ok_ = false;
        }
    }
    void Line(Point p) {
        const auto q = Pixel(p);
        if (wmf_) {
            last_ = p;
            if (points_.size() >= 65535 || ++total_ > 2000000) { ok_ = false; return; }
            points_.push_back(q);
            ++counts_.back();
        } else if (!LineTo(dc_, q.x, q.y)) ok_ = false;
    }
    void Flatten(Point a, Point b, Point c, Point d, int depth) {
        if (!ok_) return;
        // The entire cubic lies inside the convex hull of its controls.
        if (DistanceSquared(b,a,d) <= tolerance*tolerance && DistanceSquared(c,a,d) <= tolerance*tolerance)
            return Line(d);
        if (depth == 20) { ok_ = false; return; }
        const auto ab = Mid(a,b), bc = Mid(b,c), cd = Mid(c,d);
        const auto left = Mid(ab,bc), right = Mid(bc,cd), mid = Mid(left,right);
        Flatten(a,ab,left,mid,depth+1);
        Flatten(mid,right,cd,d,depth+1);
    }
    bool Flush() {
        if (points_.empty()) return true;
        if (!PolyPolygon(dc_, points_.data(), counts_.data(), static_cast<int>(counts_.size()))) return false;
        counts_.clear();
        points_.clear();
        return true;
    }
    HDC dc_;
    Point offset_, scale_;
    bool wmf_, ok_ = true;
    Point origin_, last_;
    std::vector<POINT> points_;
    std::vector<int> counts_;
    size_t total_ = 0;
};
}

static SIZE NaturalExtent(const FormulaLayout& layout)
{
    const auto b = layout.Size();
    return {long(std::ceil((b.Width() + 2*pad) * himetric)),
            long(std::ceil((b.Height() + 2*pad) * himetric))};
}

SIZE Extent(const FormulaLayout& layout)
{
    const auto full = NaturalExtent(layout);
    // Word replaces oversized OLE frames with a 3-inch square. Reduce only
    // the presentation, uniformly. Retain the full precision WMF grid.
    const auto longest = (std::max)(full.cx, full.cy);
    if (longest <= 32000) return full;
    return {(std::max)(1, MulDiv(full.cx, 32000, longest)),
            (std::max)(1, MulDiv(full.cy, 32000, longest))};
}

bool DrawWmf(HDC target, const FormulaLayout& layout)
{
    const auto size = NaturalExtent(layout);
    // Keep fine vertical detail even when a very long line exhausts the X range.
    // The window-to-viewport mapping cancels the independent grid spacing.
    const LONG width = (std::min)(32000L, size.cx), height = (std::min)(32000L, size.cy);
    const Point scale{himetric * width / size.cx, himetric * height / size.cy};
    // Measure from the bottom of the rounded OLE frame to the first baseline.
    const double ratio = 1 - (pad + layout.Baseline()) * himetric / size.cy;
    // Word stores half-points. Round here before converting to the type 0
    // WMF baseline unit (1/16 pt) so Word cannot truncate the fraction.
    const auto halfPoints = std::lround(2 * ratio * Extent(layout).cy / himetric);
    struct { char tag[8]; WORD type, depth; } baseline{
        {'M','a','t','h','T','y','p','e'}, 0, WORD(8 * halfPoints)};
    static_assert(sizeof(baseline) == 12);
    Escape(target, MFCOMMENT, sizeof(baseline), reinterpret_cast<const char*>(&baseline), nullptr);
    // Keep the unquantized fraction for diagnostics and manually scaled objects.
    struct { char tag[8]; DWORD depth; } record{
        {'i','n','d','e','x','B','L','1'}, DWORD(std::lround(1000000 * ratio))};
    static_assert(sizeof(record) == 12);
    Escape(target, MFCOMMENT, sizeof(record), reinterpret_cast<const char*>(&record), nullptr);
    SetMapMode(target, MM_ANISOTROPIC);
    SetWindowExtEx(target, width, height, nullptr);
    return Outline(target, {pad * scale.x, pad * scale.y}, scale, true).Draw(layout);
}

bool DrawCurves(HDC dc, const FormulaLayout& layout, ViewTransform view)
{
    return Outline(dc, view.origin, {view.scale, view.scale}, false).Draw(layout);
}

HENHMETAFILE EnhancedPreview(const FormulaLayout& layout)
{
    const auto size = Extent(layout);
    const RECT frame{0, 0, size.cx, size.cy};
    HDC dc = CreateEnhMetaFileW(nullptr, nullptr, &frame, nullptr);
    if (!dc) return nullptr;
    SetMapMode(dc, MM_ANISOTROPIC);
    SetWindowExtEx(dc, 2540, 2540, nullptr);
    SetViewportExtEx(dc, GetDeviceCaps(dc, LOGPIXELSX), GetDeviceCaps(dc, LOGPIXELSY), nullptr);
    const auto full = NaturalExtent(layout);
    const double scale = himetric * (std::min)(double(size.cx)/full.cx, double(size.cy)/full.cy);
    const bool ok = DrawCurves(dc, layout, {scale, {pad*scale, pad*scale}});
    auto emf = CloseEnhMetaFile(dc);
    if (ok) return emf;
    if (emf) DeleteEnhMetaFile(emf);
    return nullptr;
}
}
