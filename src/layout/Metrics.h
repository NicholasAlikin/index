#pragma once

#include "core/Styles.h"
#include <cstdint>
#include <map>
#include <memory>
#include <span>

// Points, baseline-relative, positive y down. Font tables use design units.
struct Point {
    double x = 0, y = 0;
    bool operator==(const Point&) const = default;
};
struct Box {
    double left = 0, top = 0, right = 0, bottom = 0;
    double Width() const { return right - left; }
    double Height() const { return bottom - top; }
    Point Center() const { return {(left + right) / 2, (top + bottom) / 2}; }
    Box Moved(Point p) const { return {left + p.x, top + p.y, right + p.x, bottom + p.y}; }
    bool operator==(const Box&) const = default;
};
struct ViewTransform {
    double scale;
    Point origin;
    Point Screen(Point p) const { return {origin.x + scale * p.x, origin.y + scale * p.y}; }
    Point Logical(Point p) const { return {(p.x - origin.x) / scale, (p.y - origin.y) / scale}; }
    static double PixelsPerPoint(int dpiZoom) { return dpiZoom / 7200.; }
};

using GlyphId = uint16_t;
struct MathConstruction {
    struct Variant { GlyphId id; int advance; };
    struct Part { GlyphId id; int start, end, advance; bool extender; };
    std::vector<Variant> variants;
    std::vector<Part> parts;
    int italic = 0;
};
struct MathTable {
    int script, scriptScript, displayMin, axis, accentHeight, scriptGap;
    int subTop, supBottom;
    int upperGap, upperRise, lowerGap, lowerDrop;
    int stackUp, stackDown, stackGap;
    int numerator, denominator, numeratorGap, denominatorGap, rule;
    int displayNumerator, displayDenominator, displayNumeratorGap, displayDenominatorGap;
    int skewHorizontal, skewVertical, overGap, overRule, underGap, underRule;
    int radicalGap, displayRadicalGap, radicalRule, radicalExtra, degreeBefore, degreeAfter, degreeRaise;
    int overlap;
    std::map<GlyphId, int> italic, accent;
    std::map<GlyphId, MathConstruction> vertical, horizontal;
};

struct GlyphMetrics {
    double advance;
    Box ink;
};
struct Glyphs {
    std::vector<GlyphId> ids;
    std::vector<float> advances;
    std::vector<Point> offsets;
    std::vector<uint16_t> clusters; // UTF-16 position -> first glyph
};

struct Typeface {
    virtual ~Typeface() = default;
    virtual GlyphId Index(char32_t scalar) const = 0;
    virtual GlyphMetrics Metrics(GlyphId glyph, double em) const = 0;
    virtual Glyphs Shape(std::wstring_view text, double em) const = 0;
    FontStyle style;
    int units = 0;
    std::optional<MathTable> math;
};
using Face = std::shared_ptr<const Typeface>;
struct FontSource {
    virtual ~FontSource() = default;
    // On substitution, retry the original scalar, never another font's symbol encoding.
    virtual Face Resolve(const FontStyle& style, char32_t& scalar) = 0;
};

struct Stretch {
    struct Element { GlyphId id; double position; };
    std::vector<Element> elements;
    double advance = 0, em = 0, italic = 0;
    Box ink;
    bool assembled = false;
    void Resize(double factor);
};
Stretch SelectGlyph(const Typeface& face, GlyphId base, double em, double target, bool horizontal = false);
