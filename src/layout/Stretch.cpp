#include "Metrics.h"
#include <algorithm>
#include <cmath>

namespace {
// Positions in design units. Horizontal parts go left to right, vertical bottom to top.
bool Assemble(Stretch& out, const MathConstruction& construction, double needed, int overlap, double unit)
{
    using Part = MathConstruction::Part;
    const auto& parts = construction.parts;
    constexpr int maxParts = 512;
    if (parts.empty() || parts.size() > maxParts) return false;
    int fixed = 0, extenders = 0;
    double length = overlap, growth = 0;
    for (const auto& part : parts) {
        if (part.extender) {
            if (part.advance <= overlap) return false;
            growth += part.advance - overlap;
            ++extenders;
        } else {
            length += part.advance - overlap;
            ++fixed;
        }
    }
    if (needed > length && !extenders) return false;
    const double repeats = needed <= length ? 0 : std::ceil((needed - length) / growth);
    if (fixed + repeats * extenders > maxParts) return false;
    std::vector<const Part*> sequence;
    for (const auto& p : parts)
        sequence.insert(sequence.end(), p.extender ? static_cast<int>(repeats) : 1, &p);
    if (sequence.empty()) return false;
    // Use the same fraction of each joint's available slack for symmetric braces.
    std::vector<int> slack(sequence.size());
    double total = 0;
    for (size_t i = 1; i < sequence.size(); ++i) {
        const auto& a = *sequence[i - 1];
        const auto& b = *sequence[i];
        slack[i] = std::min({a.end, b.start, a.advance - 1, b.advance - 1}) - overlap;
        if (slack[i] < 0) return false;
        total += slack[i];
    }
    const double ratio = total ? std::clamp((length + repeats * growth - needed) / total, 0., 1.) : 0.;
    double at = 0;
    for (size_t i = 0; i < sequence.size(); ++i) {
        if (i) at -= overlap + ratio * slack[i];
        out.elements.push_back({sequence[i]->id, at * unit});
        at += sequence[i]->advance;
    }
    out.assembled = true;
    out.advance = at * unit;
    return true;
}
}

void Stretch::Resize(double factor)
{
    em *= factor;
    advance *= factor;
    italic *= factor;
    ink = {ink.left * factor, ink.top * factor, ink.right * factor, ink.bottom * factor};
    for (auto& part : elements) part.position *= factor;
}

Stretch SelectGlyph(const Typeface& face, GlyphId base, double em, double target, bool horizontal)
{
    Stretch out;
    out.em = em;
    const double unit = em / face.units;
    const MathConstruction* construction = nullptr;
    if (face.math) {
        const auto& variants = horizontal ? face.math->horizontal : face.math->vertical;
        if (const auto it = variants.find(base); it != variants.end()) construction = &it->second;
    }
    GlyphId id = base;
    double advance = 0;
    if (construction) {
        for (const auto& v : construction->variants) {
            const double a = v.advance * unit;
            if (!advance || (advance < target && a > advance) || (a >= target && a < advance)) {
                id = v.id;
                advance = a;
            }
        }
        if (advance < target) Assemble(out, *construction, target / unit, face.math->overlap, unit);
    }
    if (!out.assembled) {
        if (!advance) {
            auto ink = face.Metrics(id, em).ink;
            advance = horizontal ? ink.Width() : ink.Height();
        }
        // A taller delimiter can use a larger point size. For an accent or
        // arrow retain the last real variant, regardless of the label length.
        if (!horizontal && advance > 0 && advance < target) out.em *= target / advance;
        out.advance = advance * out.em / em;
        out.elements.push_back({id, 0});
        if (face.math) {
            const auto it = face.math->italic.find(id);
            if (it != face.math->italic.end()) out.italic = it->second * out.em / face.units;
        }
    } else {
        out.italic = construction->italic * unit;
    }
    bool first = true;
    for (const auto& part : out.elements) {
        const auto b = face.Metrics(part.id, out.em).ink.Moved(horizontal ? Point{part.position, 0}
                                                                         : Point{0, -part.position});
        if (first) out.ink = b;
        first = false;
        out.ink = {std::min(out.ink.left, b.left), std::min(out.ink.top, b.top),
                   std::max(out.ink.right, b.right), std::max(out.ink.bottom, b.bottom)};
    }
    return out;
}
