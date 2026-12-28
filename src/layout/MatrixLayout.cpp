#include "FormulaLayout.h"
#include <algorithm>
#include <cmath>

namespace {
using Horizontal = MatrixSpec::Horizontal;
using Vertical = MatrixSpec::Vertical;

// Keep both sides of the alignment point. A long integer part and a long
// fractional part, or a tall ascender and a deep descender, can be in
// different cells of the same column or row.
struct Track {
    double before = 0, after = 0, position = 0;
    void Include(double a, double b) {
        before = std::max(before, a);
        after = std::max(after, b);
    }
};

std::vector<double> Arrange(std::vector<Track>& tracks, bool equal, double spacing,
                            const std::vector<MatrixLine>& lines, double thickness, double clearance)
{
    if (equal) {
        Track largest;
        for (auto& t : tracks) largest.Include(t.before, t.after);
        std::fill(tracks.begin(), tracks.end(), largest);
    }
    // Keep an outside rule entirely inside the bounds. Interior rules
    // occupy the middle of the normal gap, unless the rule is too thick.
    auto inset = [&](size_t i) {
        const bool outer = i == 0 || i == tracks.size();
        const double half = spacing / 2;
        if (lines.empty() || lines[i] == MatrixLine::None) return outer ? 0. : half;
        return outer ? std::max(half, clearance) + thickness : std::max(half, clearance + thickness / 2);
    };
    std::vector<double> edges(tracks.size() + 1);
    for (size_t i = 0; i < tracks.size(); ++i) {
        auto& t = tracks[i];
        t.position = edges[i] + inset(i) + t.before;
        edges[i + 1] = t.position + t.after + inset(i + 1);
    }
    return edges;
}
}

FormulaLayout::Bounds FormulaLayout::MeasureMatrix(FontSource& fonts, const FormulaData& data,
                                                   int level, int& at, double& x)
{
    const int anchor = at++;
    const auto& spec = *data.marks[anchor].matrix;
    const double em = levels_[level], pad = em / 14;
    const double thickness = data.profile.matrixLineThick.Points(em);
    const int count = spec.rows * spec.cols;
    struct Entry { int first, last; double pivot, rise; };
    std::vector<Entry> entries(count);
    std::vector<Track> rows(spec.rows), cols(spec.cols);

    auto pivot = [&](int first, int end, double width) {
        if (spec.horizontal == Horizontal::Left) return 0.;
        if (spec.horizontal == Horizontal::Center) return width / 2;
        if (spec.horizontal == Horizontal::Right) return width;
        for (int i = first; i < end; ++i) {
            if (stops_[i].field != first) continue; // ignore nested expressions
            const auto ch = data.text[i];
            if (spec.horizontal == Horizontal::Equals ? IsRelation(ch) : ch == L',' || ch == L'.') {
                // Do not include an overhanging glyph or a following spacing
                // correction in the width of the alignment character.
                const auto& letter = letters_[i];
                const auto id = letter.face->Index(display_[i]);
                return stops_[i].x + letter.before + letter.face->Metrics(id, letter.em).advance / 2;
            }
        }
        return spec.horizontal == Horizontal::Equals ? 0. : width;
    };

    for (int i = 0; i < count; ++i) {
        const int first = at;
        double width = 0;
        const auto box = Measure(fonts, data, level, at, width);
        // Align the actual content edge (e.g. digit and fraction), keeping
        // enough space in the row for the caret on either side of that edge.
        const double offsetY = spec.vertical == Vertical::Top ? -box.top :
                               spec.vertical == Vertical::Bottom ? -box.bottom : 0.;
        const double offset = pivot(first, at, width);
        rows[i / spec.cols].Include(std::max(.78 * em, -box.top) - offsetY,
                                   std::max(.22 * em, box.bottom) + offsetY);
        cols[i % spec.cols].Include(offset, width - offset);
        entries[i] = {first, at++, offset, offsetY};
    }

    const auto xs = Arrange(cols, spec.equalCols, data.profile.matrixColSpacing.Points(em),
                            spec.colLines, thickness, em / 8);
    const auto ys = Arrange(rows, spec.equalRows, std::max(0., data.profile.matrixRowSpacing.Points(em) - em),
                            spec.rowLines, thickness, em / 8);
    const double top = -em * axis_ / Em() - ys.back() / 2;
    for (int i = 0; i < count; ++i) {
        const int r = i / spec.cols, c = i % spec.cols;
        const auto& e = entries[i];
        const double dx = x + pad + cols[c].position - e.pivot;
        for (int j = e.first; j <= e.last; ++j) stops_[j].x += dx;
        Shift(e.first, e.last + 1, top + rows[r].position + e.rise);
        Connect(e.first, e.last, r ? entries[i - spec.cols].first : -1,
                r + 1 < spec.rows ? entries[i + spec.cols].first : -1);
        matrixCells_.push_back({anchor, e.first, e.last,
            {pad + xs[c], top + ys[r], pad + xs[c + 1], top + ys[r + 1]}});
    }

    // A series of filled rectangles gives the same dash phase and thickness
    // on screen and in the vector representation embedded in Word.
    auto rules = [&](const std::vector<MatrixLine>& lines, const std::vector<double>& edges,
                     bool vertical, double length, int span) {
        if (thickness <= 0) return;
        for (size_t i = 0; i < lines.size(); ++i) {
            const auto style = lines[i];
            if (style == MatrixLine::None) continue;
            const double start = std::clamp(edges[i] - thickness / 2, 0., edges.back() - thickness);
            int segments = 1;
            double dash = length;
            if (style != MatrixLine::Solid && length > 2 * thickness) {
                const bool dotted = style == MatrixLine::Dotted;
                const double period = std::max(em / 20, thickness) * (dotted ? 3 : 9);
                // Bound complexity by cell count, even for nested matrices
                // with a very wide entry repeated across equal columns.
                segments = int(std::clamp(std::round(length / period), 2., 24. * span));
                dash = dotted ? thickness : std::max(thickness, .6 * length / segments);
            }
            const double step = segments > 1 ? (length - dash) / (segments - 1) : 0.;
            for (int j = 0; j < segments; ++j) {
                const double left = pad + (vertical ? start : j * step);
                const double y = top + (vertical ? j * step : start);
                const double right = left + (vertical ? thickness : dash);
                const double bottom = y + (vertical ? dash : thickness);
                shapes_.push_back({anchor, {{left, y}, {right, y}, {right, bottom}, {left, bottom}}});
            }
        }
    };
    rules(spec.rowLines, ys, false, xs.back(), spec.cols);
    rules(spec.colLines, xs, true, ys.back(), spec.rows);
    x += 2 * pad + xs.back();
    return {top, top + ys.back()};
}
