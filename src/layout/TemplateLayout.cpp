#include "FormulaLayout.h"
#include <algorithm>

namespace {
using namespace Tpl;

// The attachment is relative to the origin of the selected glyph, including
// negative bearings on combining marks. Ordinary text faces often lack MATH.
double Attachment(const Typeface& face, GlyphId id, double em, Box ink)
{
    if (face.math) {
        const auto it = face.math->accent.find(id);
        if (it != face.math->accent.end()) return it->second * em / face.units;
    }
    return ink.Center().x;
}

struct Sign {
    Face face;
    Stretch glyph;
    bool horizontal;
    double Width() const { return glyph.ink.Width(); }
    double Height() const { return glyph.ink.Height(); }
    double AttachmentX() const {
        if (glyph.assembled) return Width() / 2;
        return Attachment(*face, glyph.elements.front().id, glyph.em, glyph.ink) - glyph.ink.left;
    }
};

// Wide accents and their spacing equivalents have different MATH entries.
wchar_t Combining(wchar_t c)
{
    constexpr std::wstring_view plain = L"^˜ˇ˘˙¨…˚´ˋ→←↔↼⇀⌢";
    constexpr std::wstring_view marks = L"\u0302\u0303\u030c\u0306\u0307\u0308\u20db\u030a\u0301\u0300"
                                        L"\u20d7\u20d6\u20e1\u20d0\u20d1⏜";
    static_assert(plain.size() == marks.size());
    const auto at = plain.find(c);
    return at == plain.npos ? c : marks[at];
}
}

// All coordinates here are local to the opening token. Each child is measured
// once, then its entire range of stops follows its final baseline and origin.
struct FormulaLayout::Template {
    struct Slot {
        int start, end;
        double width, baseline, firstLineOffset;
        Bounds box;
    };
    FormulaLayout& layout;
    FontSource& fonts;
    const Profile& profile;
    int level, anchor;
    wchar_t kind;
    int count;
    double origin, em, gap, stroke, pad;
    const MathTable* math;
    double unit, axis;
    Slot slots[3]{};
    double width = 0;
    Bounds bounds{};

    Template(FormulaLayout& l, FontSource& source, const FormulaData& data, int sizeLevel, int& at, double x)
        : layout(l), fonts(source), profile(data.profile), level(sizeLevel), anchor(at), kind(data.text[at++]),
          count(Fields(kind)), origin(x), em(l.levels_[level]), gap(em / 9), stroke(em / 21),
          pad(em / 14), math(l.math_->math ? &*l.math_->math : nullptr), unit(em / l.math_->units),
          axis(math ? -unit * math->axis : -em / 4)
    {
        for (int i = 0; i < count; ++i) {
            auto& s = slots[i];
            s.start = at;
            s.box = l.Measure(fonts, data, level + Small(kind, i), at, s.width);
            s.end = at++; // separator or closing delimiter
        }
    }

    // Measure leaves the first baseline at zero. Only the closing stop
    // follows the last row of this slot, ignoring breaks in nested fields.
    void CenterRows(int i = 0) {
        auto& s = slots[i];
        if (layout.stops_[s.end].baseline == 0) return;
        s.firstLineOffset = axis - (s.box.top + s.box.bottom) / 2;
        s.box.top += s.firstLineOffset;
        s.box.bottom += s.firstLineOffset;
    }

    void Include(double rightEdge, double top, double bottom) {
        width = std::max(width, rightEdge);
        bounds.top = std::min(bounds.top, top);
        bounds.bottom = std::max(bounds.bottom, bottom);
    }

    void Place(int i, double x, double y) {
        auto& s = slots[i];
        s.baseline = y;
        for (int j = s.start; j <= s.end; ++j) layout.stops_[j].x += origin + x;
        layout.Shift(s.start, s.end + 1, y + s.firstLineOffset);
        Include(x + s.width, y + s.box.top, y + s.box.bottom);
    }

    void ConnectFields() {
        // Tab follows the stored order. Up/Down follow the nearest field on
        // either side of this baseline, even when the lower limit is stored first.
        for (int i = 0; i < count; ++i) {
            const auto& s = slots[i];
            const Slot* up = nullptr;
            const Slot* down = nullptr;
            for (int j = 0; j < count; ++j) {
                const auto& candidate = slots[j];
                if (candidate.baseline < s.baseline && (!up || candidate.baseline > up->baseline)) up = &candidate;
                if (candidate.baseline > s.baseline && (!down || candidate.baseline < down->baseline)) down = &candidate;
            }
            layout.Connect(s.start, s.end, up ? up->start : -1, down ? down->start : -1);
        }
    }

    void Line(double leftEdge, double top, double rightEdge, double bottom) {
        layout.shapes_.push_back({anchor, {{leftEdge, top}, {rightEdge, top}, {rightEdge, bottom}, {leftEdge, bottom}}});
        Include(rightEdge, top, bottom);
    }

    Sign Select(wchar_t ch, double size, double target, bool horizontal = false) const {
        char32_t code = ch;
        const auto face = fonts.Resolve({L"Cambria Math"}, code);
        return {face, SelectGlyph(*face, face->Index(code), size, target, horizontal), horizontal};
    }

    void Draw(const Sign& sign, double leftEdge, double top) {
        const auto& g = sign.glyph;
        for (auto part : g.elements) {
            Point p{leftEdge - g.ink.left, top - g.ink.top};
            if (sign.horizontal) p.x += part.position;
            else p.y -= part.position;
            layout.AddGlyph(anchor, sign.face, part.id, g.em, p);
        }
        Include(leftEdge + sign.Width(), top, top + sign.Height());
    }

    void Fences(int pair, FenceAlign mode);
    void OperatorSign();
    void Radical();
    void Fraction();
    void Slash();
    void Division();
    void Scripts(int lower, int upper, double x, bool before);
    void LimitsAndBraces();
    void Accent();
    void ArrowsWithLabels();
    void Lines();
    Sign Horizontal(wchar_t ch, double span) const { return Select(ch, em, span, true); }
};

void FormulaLayout::Template::Fences(int pair, FenceAlign mode)
{
    for (int i = 0; i < count; ++i) CenterRows(i);
    const bool bra = kind == braKet;
    const wchar_t chars[] = {bra ? L'⟨' : left[pair], bra ? L'|' : L' ', bra ? L'⟩' : right[pair]};
    const auto a = slots[0].box, b = bra ? slots[1].box : a;
    const double top = std::min(a.top, b.top), bottom = std::max(a.bottom, b.bottom);
    const double middle = (top + bottom) / 2;
    // Symmetric keeps both axes fixed. Fit moves only the delimiters.
    // Center shifts the entire body, keeping bra-ket slots on one baseline.
    const double height = mode == FenceAlign::Symmetric
        ? 2 * std::max(axis - top, bottom - axis) : bottom - top;
    const double center = mode == FenceAlign::Fit ? middle : axis;
    const double offset = mode == FenceAlign::Center ? axis - middle : 0;
    Sign signs[3]{};
    // A shorter font variant must still clear both edges of the content.
    double common = height + 2 * stroke;
    for (int i = 0; i < 3; ++i) {
        if (chars[i] == L' ') continue;
        // TeX delimiterfactor=901, delimitershortfall=5 TeX points.
        signs[i] = Select(chars[i], em, std::max(.901 * height, height - 5 * 72 / 72.27));
        common = std::max(common, signs[i].Height());
    }
    for (int i = 0; i < 3; ++i) {
        auto& sign = signs[i];
        if (sign.face) {
            // Different families of brackets have different variant thresholds.
            // Match the taller choice without changing the aspect ratio.
            if (sign.Height() > 0) sign.glyph.Resize(common / sign.Height());
            if (kind == fence + 4) {
                // Absolute value bars keep a constant weight even for tall fields.
                Line(width + stroke, center - common / 2, width + 2 * stroke, center + common / 2);
            } else Draw(sign, width + stroke, center - common / 2);
            width += stroke;
        }
        if (i < count) Place(i, width + pad, offset);
    }
}

void FormulaLayout::Template::OperatorSign()
{
    CenterRows();
    const int index = (kind - op) / 5, variant = (kind - op) % 5;
    const bool side = variant >= 3;
    const double size = profile.sizes[level ? 4 : 3].Points(profile.Full());
    double target = std::max(size, !level && math ? math->displayMin * unit : 0.);
    // The second single-integral row is fixed size, with at most a lower
    // limit in the palette. The other integrals follow a tall integrand.
    const bool followsBody = index >= 1 && index <= 9 && index != 2;
    const auto box = slots[0].box;
    // An integral need not enclose its body like a fence. Keep the display
    // variant beside a normal fraction, and grow for stacked fractions.
    if (followsBody) target = std::max(target, .75 * (box.bottom - box.top));
    // The profile gives the target height. Size variants already include
    // their enlargement, so don't enlarge their em a second time.
    const auto sign = Select(operators[index], std::min(em, size), target);
    const double half = sign.Width() / 2;
    const double t = axis - sign.Height() / 2;
    const double b = t + sign.Height();
    const double italic = std::clamp(sign.glyph.italic, 0., sign.Width());
    double center = half;
    if (!side) {
        // Lower and upper limits follow the slant in opposite directions.
        if (count > 1) center = std::max(center, (slots[1].width + italic) / 2);
        if (count > 2) center = std::max(center, (slots[2].width - italic) / 2);
    }
    Draw(sign, center - half, t);
    for (int i = 1; i < count; ++i) {
        const auto& s = slots[i];
        const bool low = i == 1;
        double x, y;
        if (side) {
            x = sign.Width() + stroke - (low ? italic : 0.);
            const double shift = layout.ScriptOffset(profile, em, !low, s.box);
            y = low ? std::max(shift, b - em / 4 - s.box.top)
                    : std::min(shift, t + em / 4 - s.box.bottom);
            if (!low) y = std::min(y, slots[1].baseline + slots[1].box.top -
                                      layout.ScriptGap(profile, em) - s.box.bottom);
        } else {
            x = center + (low ? -italic : italic) / 2 - s.width / 2;
            if (low) y = b + (math ? std::max(unit * math->lowerDrop, unit * math->lowerGap - s.box.top)
                                   : stroke - s.box.top);
            else y = t - (math ? std::max(unit * math->upperRise, unit * math->upperGap + s.box.bottom)
                               : stroke + s.box.bottom);
        }
        Place(i, x, y);
    }
    Place(0, width + em / 6, 0);
}

void FormulaLayout::Template::Radical()
{
    CenterRows();
    const auto box = slots[0].box;
    const double clearance = math ? (level || !math->displayRadicalGap ?
                                      math->radicalGap : math->displayRadicalGap) * unit : gap;
    const double rule = math && math->radicalRule > 0 ? math->radicalRule * unit : stroke;
    const double needed = box.bottom - box.top + clearance + rule;
    auto hook = Select(L'√', em, needed);
    // FullAdvance includes the part's bearings. Cambria's assembled top
    // ends one design unit short of its nominal extent.
    if (hook.Height() < needed && hook.glyph.em == em)
        hook = Select(L'√', em, needed + (needed - hook.Height()) + unit);
    const double usable = hook.Height() - rule * hook.glyph.em / em;
    if (usable > 0 && usable < needed - rule) hook.glyph.Resize((needed - rule) / usable);
    const double thickness = rule * hook.glyph.em / em;
    // Keep the extension flush with the flat end of the hook. Share excess
    // variant height between the clearance and the bottom of the radical.
    const double extra = std::max(0., hook.Height() - (box.bottom - box.top + clearance + thickness));
    const double bar = box.top - clearance - thickness - extra / 2;
    double x = 0;
    if (count == 2) {
        const auto& degree = slots[1];
        const double before = math ? unit * math->degreeBefore : stroke;
        const double after = math ? unit * math->degreeAfter : -em / 4;
        const double raise = math && math->degreeRaise > 0 && math->degreeRaise <= 100
                           ? math->degreeRaise / 100. : .6;
        x = std::max(0., before + degree.width + after);
        Place(1, x - after - degree.width, bar + hook.Height() * (1 - raise) - degree.box.bottom);
    }
    const auto& g = hook.glyph;
    const double bearing = g.assembled ? 0 : std::max(0., g.ink.left);
    Draw(hook, x + bearing, bar);
    const double join = x + bearing + hook.Width();
    // The top overhang of a radical is already part of the rule.
    const double advance = g.assembled ? join : x + hook.face->Metrics(g.elements.front().id, g.em).advance;
    Place(0, std::clamp(advance, join - thickness, join), 0);
    Line(join - std::min(thickness, hook.Width() / 4), bar, width, bar + thickness);
    if (math) bounds.top = std::min(bounds.top, bar - unit * math->radicalExtra);
}

void FormulaLayout::Template::Fraction()
{
    const bool small = kind == smallFraction;
    const double k = (small ? layout.levels_[level + 1] : em) / em;
    const double margin = kind == stack ? 0 : 1.2 * 72 / 72.27 * k;
    const double span = std::max(slots[0].width, slots[1].width) + 2 * margin;
    const auto a = slots[0].box, b = slots[1].box;
    double top, bottom;
    if (kind == stack) {
        top = math ? -math->stackUp * unit : -em / 2;
        bottom = math ? math->stackDown * unit : em / 2;
        const double missing = (math ? math->stackGap * unit : gap) - (bottom + b.top - top - a.bottom);
        if (missing > 0) {
            top -= missing / 2;
            bottom += missing / 2;
        }
    } else {
        const double rule = (math ? unit * math->rule : stroke) * k;
        const bool display = !small && !level && math && math->displayNumerator && math->displayDenominator;
        const double aboveGap = (math ? unit * (display ? math->displayNumeratorGap : math->numeratorGap) : gap) * k;
        const double belowGap = (math ? unit * (display ? math->displayDenominatorGap : math->denominatorGap) : gap) * k;
        // The small fraction has its own em, but shares the parent axis.
        const double offset = axis * (1 - k);
        const double up = math ? unit * (display ? math->displayNumerator : math->numerator) * k : 0.;
        const double down = math ? unit * (display ? math->displayDenominator : math->denominator) * k : 0.;
        top = std::min(offset - up, axis - rule / 2 - aboveGap - a.bottom);
        bottom = std::max(offset + down, axis + rule / 2 + belowGap - b.top);
        Line(margin, axis - rule / 2, span - margin, axis + rule / 2);
    }
    Place(0, (span - slots[0].width) / 2, top);
    Place(1, (span - slots[1].width) / 2, bottom);
}

void FormulaLayout::Template::Slash()
{
    const bool flat = kind == inlineSlash;
    const double size = kind == smallSlash ? layout.levels_[level + 1] : em;
    const double lift = flat ? 0 : size / 4 + (math ? math->skewVertical * size / layout.math_->units : stroke) / 2;
    const double offset = axis * (1 - size / em);
    const double a = offset - lift, b = offset + lift;
    const double top = std::min(a + slots[0].box.top, b + slots[1].box.top);
    const double bottom = std::max(a + slots[0].box.bottom, b + slots[1].box.bottom);
    const auto sign = Select(flat ? L'/' : L'⁄', size, bottom - top);
    const double clearance = math ? math->skewHorizontal * size / layout.math_->units : 2 * gap;
    const double space = std::max(size / 24, (clearance - sign.Width()) / 2);
    Place(0, flat ? pad : 0, a);
    Draw(sign, width + space, (top + bottom - sign.Height()) / 2);
    Place(1, width + space, b);
}

void FormulaLayout::Template::Division()
{
    CenterRows();
    const auto box = slots[0].box;
    const double weight = math ? unit * math->rule : stroke;
    const double needed = box.bottom - box.top + gap;
    auto sign = Select(L'⟌', em, needed + weight);
    const double usable = sign.Height() - weight * sign.glyph.em / em;
    if (usable > 0 && usable < needed) sign.glyph.Resize(needed / usable);
    const double rule = weight * sign.glyph.em / em;
    const double bar = box.top - gap - rule;
    const double start = sign.Width();
    Draw(sign, 0, bar);
    Place(0, start, 0);
    if (kind == quotient) Place(1, start, bar - gap - slots[1].box.bottom);
    Line(start - std::min(rule, start / 4), bar, width + gap, bar + rule);
}

void FormulaLayout::Template::Scripts(int lower, int upper, double x, bool before)
{
    const double span = std::max(lower < 0 ? 0. : slots[lower].width, upper < 0 ? 0. : slots[upper].width);
    for (int i : {lower, upper}) {
        if (i < 0) continue;
        const auto box = slots[i].box;
        double y = layout.ScriptOffset(profile, em, i == upper, box);
        if (!before) {
            const auto body = slots[0].box;
            y = i == upper ? std::min(y, body.top + em / 4 - box.bottom)
                           : std::max(y, body.bottom - em / 4 - box.top);
        }
        if (i == upper && lower >= 0)
            y = std::min(y, slots[lower].baseline + slots[lower].box.top - layout.ScriptGap(profile, em) - box.bottom);
        Place(i, before ? span - slots[i].width : x, y);
    }
}

void FormulaLayout::Template::LimitsAndBraces()
{
    CenterRows();
    const auto& base = slots[0];
    const bool low = kind == below || (Limits(kind) && (kind - postLimits) % 3 == 1) ||
                     (Brace(kind) && (kind - brace) % 2);
    if (Limits(kind) && kind < centeredLimits) {
        Place(0, pad, 0);
        Scripts(low ? 1 : count == 3 ? 2 : -1, low ? -1 : 1, width + stroke, false);
        return;
    }
    const double label = std::max(slots[1].width, slots[2].width);
    double span = std::max(base.width + 2 * pad, label);
    double top = base.box.top, bottom = base.box.bottom;
    if (Brace(kind)) {
        const auto sign = Horizontal(braces[kind - brace], base.width);
        span = std::max(span, sign.Width());
        const double y = low ? bottom + stroke : top - stroke - sign.Height();
        Draw(sign, (span - sign.Width()) / 2, y);
        if (low) bottom = y + sign.Height();
        else top = y;
    }
    Place(0, (span - base.width) / 2, 0);
    for (int i = 1; i < count; ++i) {
        const auto& s = slots[i];
        const double drop = math ? std::max(unit * math->lowerDrop, unit * math->lowerGap - s.box.top)
                                 : gap - s.box.top;
        const double rise = math ? std::max(unit * math->upperRise, unit * math->upperGap + s.box.bottom)
                                 : gap + s.box.bottom;
        Place(i, (span - s.width) / 2, low || i == 2 ? bottom + drop : top - rise);
    }
}

void FormulaLayout::Template::Accent()
{
    CenterRows();
    const bool low = kind >= under && kind < arrow;
    const auto ch = kind >= extraAccent ? extras[kind - extraAccent]
                    : kind >= wideAccent ? std::wstring_view(L"˜^⌢⎴")[kind - wideAccent]
                    : low                ? unders[kind - under]
                                         : accents[kind - accent];
    const auto& base = slots[0];
    const double w = base.width;
    double target = w / 2, top = base.box.top, bottom = base.box.bottom;
    // A single shaped glyph has a font-specified attachment. For a string
    // use its center, with vertical clearance based on the actual ink.
    if (!layout.runs_.empty()) {
        const auto& r = layout.runs_.back();
        if (r.first == base.start && r.end == base.end) {
            top = -(math ? unit * math->accentHeight : em / 2);
            bottom = 0;
            for (size_t i = 0; i < r.glyphs.ids.size(); ++i) {
                const auto id = r.glyphs.ids[i];
                const auto ink = r.face->Metrics(id, r.em).ink;
                const auto offset = r.glyphs.offsets[i];
                if (!low && r.glyphs.ids.size() == 1)
                    target = layout.stops_[base.start].x + r.origin.x + offset.x + Attachment(*r.face, id, r.em, ink);
                top = std::min(top, ink.top + offset.y);
                bottom = std::max(bottom, ink.bottom + offset.y);
            }
        }
    }
    if (ch == L'_' || ch == L'¯' || ch == L'=') {
        const int weight = math ? (low ? math->underRule : math->overRule) : 0;
        const double rule = weight > 0 ? unit * weight : stroke;
        const double clearance = math ? unit * (low ? math->underGap : math->overGap) : gap;
        const double y = low ? bottom + clearance : top - clearance - rule;
        Place(0, pad, 0);
        Line(pad, y, pad + w, y + rule);
        if (ch == L'=') {
            const double other = y + (low ? 3 : -3) * rule;
            Line(pad, other, pad + w, other + rule);
        }
        return;
    }
    const bool wide = (kind >= wideAccent && kind < extraAccent) ||
                      std::wstring_view(L"→←↔⌢⏞⏟↼⇀").find(ch) != std::wstring_view::npos;
    const auto mark = low && ch == L'⇀' ? L'⇁' : low && ch == L'↼' ? L'↽' : Combining(ch);
    const auto sign = Horizontal(layout.math_->Index(mark) ? mark : ch, wide ? w : 0);
    const bool prime = std::wstring_view(L"′″‴⁗‵").find(ch) != std::wstring_view::npos;
    const double start = prime ? w + stroke : target - sign.AttachmentX();
    const double inset = std::max(pad, -start);
    const double y = prime ? top : low ? bottom + stroke : top - stroke - sign.Height();
    Place(0, inset, 0);
    Draw(sign, inset + start, y);
}

void FormulaLayout::Template::ArrowsWithLabels()
{
    const bool paired = kind >= pairedArrow;
    const int variant = kind - (paired ? pairedArrow : arrow);
    const double span = std::max({1.5 * em, slots[0].width + 2 * gap, slots[1].width + 2 * gap});
    const bool harpoon = paired && variant >= 9;
    const double upper = paired && (variant / 3) % 3 == 2 ? span * 2 / 3 : span;
    const double lower = paired && (variant / 3) % 3 == 1 ? span * 2 / 3 : span;
    const auto a = Horizontal(paired ? (harpoon ? L'⇀' : L'→') : arrows[variant / 3], upper);
    const auto b = paired ? Horizontal(harpoon ? L'↽' : L'←', lower) : Sign{};
    const double column = std::max({span, a.Width(), b.Width()});
    const double top = paired ? axis - stroke - a.Height() : axis - a.Height() / 2;
    const double bottom = paired ? axis + stroke + b.Height() : top + a.Height();
    auto draw = [&](const Sign& sign, double length, double y, bool reverse) {
        const double x = (column - length) / 2;
        if (sign.glyph.assembled || sign.Width() >= length - stroke) {
            Draw(sign, (column - sign.Width()) / 2, y);
            return;
        }
        const double rule = math ? math->rule * unit : stroke;
        // Without an assembly a double-ended arrow has no flat end to
        // extend. Keep both heads, and both strokes of a double shaft.
        if (!paired && variant / 3 >= 2) {
            const double mid = y + sign.Height() / 2;
            const bool twoLines = variant / 3 >= 3;
            const bool toLeft = variant / 3 != 3, toRight = variant / 3 != 4;
            const double depth = std::min(length / 4, sign.Height() / 2);
            const double from = x + (toLeft ? rule : 0), to = x + length - (toRight ? rule : 0);
            auto shaft = [&](double center) { Line(from, center - rule / 2, to, center + rule / 2); };
            if (twoLines) {
                shaft(mid - rule);
                shaft(mid + rule);
            } else shaft(mid);
            auto head = [&](double tip, double dx) {
                layout.shapes_.push_back({anchor, {{tip, mid}, {tip + dx, y}, {tip + dx, y + sign.Height()}}});
            };
            if (toLeft) head(x, depth);
            if (toRight) head(x + length, -depth);
            Include(x + length, y, y + sign.Height());
            return;
        }
        // Cambria harpoons have a flat shaft but no assembly.
        const bool backwards = reverse || (!paired && variant / 3 == 1);
        const double start = backwards ? x : x + length - sign.Width();
        Draw(sign, start, y);
        const double mid = harpoon ? (reverse ? y + rule / 2 : y + sign.Height() - rule / 2)
                                   : y + sign.Height() / 2;
        const double leftEdge = backwards ? start + sign.Width() - rule : x;
        const double rightEdge = backwards ? x + length : start + rule;
        Line(leftEdge, mid - rule / 2, rightEdge, mid + rule / 2);
    };
    draw(a, upper, top, false);
    if (paired) draw(b, lower, axis + stroke, true);
    for (int i = 0; i < count; ++i) {
        const auto& s = slots[i];
        Place(i, (column - s.width) / 2, i || variant % 3 == 1 ? bottom + gap - s.box.top : top - gap - s.box.bottom);
    }
    width = column;
}

void FormulaLayout::Template::Lines()
{
    CenterRows();
    const auto& base = slots[0];
    const double w = base.width, top = base.box.top, bottom = base.box.bottom;
    if (kind == negation) {
        // A mathematical negation crosses the axis at a fixed slope.
        // The separate strike template spans the entire selected box.
        const auto sign = Select(L'\u0338', em, 0);
        const double span = std::max(w, sign.Width());
        Place(0, pad + (span - w) / 2, 0);
        Draw(sign, pad + (span - sign.Width()) / 2, axis - sign.Height() / 2);
    } else if (kind >= strike) {
        Place(0, pad, 0);
        const double edge = pad + w;
        const double mid = (top + bottom) / 2;
        if (kind == strike || kind == strike + 4) Line(pad, mid, edge, mid + stroke);
        if (kind == strike + 4) Line(pad, mid - 3 * stroke, edge, mid - 2 * stroke);
        if (kind == strike + 1 || kind == strike + 2)
            layout.shapes_.push_back({anchor, {{pad, bottom - stroke}, {edge - stroke, top}, {edge, top + stroke}, {pad + stroke, bottom}}});
        if (kind == strike + 1 || kind == strike + 3)
            layout.shapes_.push_back({anchor, {{pad, top + stroke}, {pad + stroke, top}, {edge, bottom - stroke}, {edge - stroke, bottom}}});
    } else {
        const double a = w + 4 * gap, b = top - gap, d = bottom + gap;
        constexpr int flags[] = {9, 15, 3, 6, 12, 5}; // left, top, right, bottom
        const int mask = flags[kind - frame];
        Place(0, 2 * gap, 0);
        if (mask & 1) Line(0, b, stroke, d);
        if (mask & 2) Line(0, b, a, b + stroke);
        if (mask & 4) Line(a - stroke, b, a, d);
        if (mask & 8) Line(0, d - stroke, a, d);
        width = a;
    }
}

FormulaLayout::Bounds FormulaLayout::MeasureTemplate(FontSource& fonts, const FormulaData& data,
                                                     int level, int& at, double& x)
{
    Template t(*this, fonts, data, level, at, x);
    const auto kind = t.kind;
    if (const int pair = FenceIndex(kind); pair >= 0 || kind == braKet) t.Fences(pair, data.marks[t.anchor].fenceAlign);
    else if (Operator(kind)) t.OperatorSign();
    else if (kind == root || kind == radical) t.Radical();
    else if (kind == fraction || kind == smallFraction || kind == stack) t.Fraction();
    else if (kind == slash || kind == smallSlash || kind == inlineSlash) t.Slash();
    else if (kind == division || kind == quotient) t.Division();
    else if (kind >= preSup && kind <= preBoth)
        t.Scripts(kind == preSup ? -1 : 0, kind == preSub ? -1 : t.count - 1, 0, true);
    else if (kind <= both || Limits(kind) || Brace(kind)) t.LimitsAndBraces();
    else if (Arrows(kind)) t.ArrowsWithLabels();
    else if ((kind >= frame && kind < postLimits) || (kind >= strike && kind < wideAccent) || kind == negation) t.Lines();
    else t.Accent();
    t.ConnectFields();
    // Keep distinct cursor positions inside and outside a trailing slot.
    x += t.width + (kind == fraction || kind == smallFraction ? 0 : t.pad);
    return t.bounds;
}
