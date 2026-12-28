#include "MathTable.h"

// Offset16 is relative to the containing subtable, including inside constructions.
namespace {
struct BadTable {};
struct Reader {
    std::span<const uint8_t> bytes;
    unsigned glyphCount;
    void Check(size_t at, size_t length) const {
        if (at > bytes.size() || length > bytes.size() - at) throw BadTable{};
    }
    unsigned U(size_t i) const {
        Check(i, 2);
        return (bytes[i] << 8) | bytes[i + 1];
    }
    int Value(size_t i) const {
        Check(i, 4); // ignore device-specific deltas in unhinted geometry
        return static_cast<int16_t>(U(i));
    }
    GlyphId Glyph(size_t at) const {
        const auto id = U(at);
        if (id >= glyphCount) throw BadTable{};
        return static_cast<GlyphId>(id);
    }
    Reader Sub(size_t at, size_t header) const {
        const auto offset = U(at);
        if (offset < header) throw BadTable{};
        Check(offset, 2);
        return {bytes.subspan(offset), glyphCount};
    }
    std::vector<GlyphId> Coverage(unsigned expected) const {
        const auto format = U(0), count = U(2);
        if (expected > glyphCount || (format != 1 && format != 2)) throw BadTable{};
        std::vector<GlyphId> glyphs;
        for (unsigned i = 0; i < count; ++i) {
            const size_t at = 4 + i * (format == 1 ? 2 : 6);
            const unsigned start = Glyph(at), end = format == 1 ? start : Glyph(at + 2);
            if ((format == 2 && U(at + 4) != glyphs.size()) || end < start ||
                (!glyphs.empty() && start <= glyphs.back()) || glyphs.size() + end - start >= expected)
                throw BadTable{};
            for (auto g = start; g <= end; ++g) glyphs.push_back(static_cast<GlyphId>(g));
        }
        if (glyphs.size() != expected) throw BadTable{};
        return glyphs;
    }
    void Info(std::map<GlyphId, int>& values) const {
        const auto count = U(2);
        Check(4, 4 * count);
        const auto ids = Sub(0, 4 + 4 * count).Coverage(count);
        for (unsigned i = 0; i < count; ++i) values.emplace(ids[i], Value(4 + 4 * i));
    }
    MathConstruction Construction(size_t& budget) const {
        MathConstruction result;
        const auto count = U(2);
        if (count > budget) throw BadTable{};
        budget -= count;
        Check(4, 4 * count);
        for (unsigned i = 0; i < count; ++i) {
            const size_t at = 4 + i * 4;
            const auto advance = static_cast<int>(U(at + 2));
            if (!advance) throw BadTable{};
            result.variants.push_back({Glyph(at), advance});
        }
        if (U(0)) {
            const auto a = Sub(0, 4 + count * 4);
            result.italic = a.Value(0);
            const auto n = a.U(4);
            if (!n || n > budget) throw BadTable{};
            budget -= n;
            a.Check(6, n * 10);
            for (unsigned i = 0; i < n; ++i) {
                const size_t at = 6 + 10 * i;
                const int start = a.U(at + 2), end = a.U(at + 4), advance = a.U(at + 6);
                if (!advance || start > advance || end > advance) throw BadTable{};
                result.parts.push_back({a.Glyph(at), start, end, advance, (a.U(at + 8) & 1) != 0});
            }
        }
        return result;
    }
    void Variants(MathTable& m) const {
        m.overlap = U(0);
        const auto v = U(6), h = U(8);
        Check(10, (v + h) * 2);
        const auto header = 10 + (v + h) * 2;
        size_t budget = 262144; // also bound expansion of shared offsets
        size_t at = 10;
        for (int direction : {0, 1}) {
            const auto n = direction ? h : v;
            if (!n) continue;
            const auto ids = Sub(2 + direction * 2, header).Coverage(n);
            auto& out = direction ? m.horizontal : m.vertical;
            for (auto id : ids) {
                out.emplace(id, Sub(at, header).Construction(budget));
                at += 2;
            }
        }
    }
};
}

std::optional<MathTable> ReadMathTable(std::span<const uint8_t> bytes, unsigned glyphCount)
{
    try {
        Reader root{bytes, glyphCount};
        if (root.U(0) != 1 || root.U(2) != 0) return {};
        const auto c = root.Sub(4, 10);
        c.Check(0, 214);
        MathTable m{};
        m.script = c.U(0);
        m.scriptScript = c.U(2);
        m.displayMin = c.U(6);
        m.axis = c.Value(12);
        m.accentHeight = c.Value(16);
        m.subTop = c.Value(28);
        m.supBottom = c.Value(44);
        m.scriptGap = c.Value(52);
        m.upperGap = c.Value(64);
        m.upperRise = c.Value(68);
        m.lowerGap = c.Value(72);
        m.lowerDrop = c.Value(76);
        m.stackUp = c.Value(80);
        m.stackDown = c.Value(88);
        m.stackGap = c.Value(96);
        m.numerator = c.Value(120);
        m.displayNumerator = c.Value(124);
        m.denominator = c.Value(128);
        m.displayDenominator = c.Value(132);
        m.numeratorGap = c.Value(136);
        m.displayNumeratorGap = c.Value(140);
        m.rule = c.Value(144);
        m.denominatorGap = c.Value(148);
        m.displayDenominatorGap = c.Value(152);
        m.skewHorizontal = c.Value(156);
        m.skewVertical = c.Value(160);
        m.overGap = c.Value(164);
        m.overRule = c.Value(168);
        m.underGap = c.Value(176);
        m.underRule = c.Value(180);
        m.radicalGap = c.Value(188);
        m.displayRadicalGap = c.Value(192);
        m.radicalRule = c.Value(196);
        m.radicalExtra = c.Value(200);
        m.degreeBefore = c.Value(204);
        m.degreeAfter = c.Value(208);
        m.degreeRaise = c.U(212);
        if (m.rule <= 0) throw BadTable{};
        const auto info = root.Sub(6, 10);
        info.Check(0, 8);
        if (info.U(0)) info.Sub(0, 8).Info(m.italic);
        if (info.U(2)) info.Sub(2, 8).Info(m.accent);
        root.Sub(8, 10).Variants(m);
        return m;
    } catch (BadTable&) {
        return {};
    }
}
