#include "FormulaLayout.h"
#include "core/MathOperators.h"
#include <algorithm>
#include <cmath>

namespace {
using namespace MathOperators;
constexpr std::wstring_view spaces = L" \u2003\u2004\u2005\u2009\u200a\u200b";
constexpr std::wstring_view opening = L"([{⟨";
constexpr std::wstring_view closing = L")]}⟩,;";

bool Contains(std::wstring_view set, wchar_t c) { return set.find(c) != set.npos; }

double OperatorSpace(std::wstring_view text, size_t i, double em, double percent)
{
    // TeX's thin, medium and thick spaces are 3, 4 and 5 mu (1 em = 18 mu).
    const double mu = em * percent / 1800;
    if (Contains(relations, text[i])) return 5 * mu;
    if (Contains(large, text[i]) || Contains(L",;", text[i])) return 3 * mu;
    if (Contains(binary, text[i])) {
        // A sign following an opening boundary or another operator is unary.
        size_t left = i;
        while (left && Contains(spaces, text[left - 1])) --left;
        if (!left) return 0;
        const auto previous = text[left - 1];
        if (previous == Formula::separator || previous == L'\n' || Formula::Opens(previous) || Contains(opening, previous) ||
            Contains(relations, previous) || Contains(binary, previous) || Contains(L",;", previous)) return 0;
        size_t right = i + 1;
        while (right < text.size() && Contains(spaces, text[right])) ++right;
        // A trailing sign after an operand is already binary while typing.
        if (right < text.size() && (Contains(closing, text[right]) || Contains(relations, text[right]))) return 0;
        return 4 * mu;
    }
    return 0;
}
}

bool FormulaLayout::IsRelation(wchar_t c) { return Contains(relations, c); }

FormulaLayout::FormulaLayout(const FormulaData& data, FontSource& fonts)
{
    const auto& text = data.text;
    const auto& profile = data.profile;
    for (int d = 0; d <= Formula::maxDepth; ++d) levels_[d] = profile.Points({}, d);
    char32_t sum = U'∑';
    math_ = fonts.Resolve({L"Cambria Math"}, sum);
    axis_ = Em() * (math_->math ? double(math_->math->axis) / math_->units : .25);
    auto styles = ResolveStyles(text, data.marks);
    display_ = text;
    letters_.resize(text.size());
    const auto levels = Formula::Levels(text);
    int depth = 0;
    std::array<bool, Formula::maxDepth + 1> decimal{};
    for (size_t i = 0; i < text.size(); ++i) {
        if (Formula::Token(text[i])) {
            if (Formula::Opens(text[i])) {
                decimal[++depth] = text[i] == Tpl::matrix &&
                    data.marks[i].matrix->horizontal == MatrixSpec::Horizontal::Decimal;
            } else if (text[i] == Formula::close) --depth;
            continue;
        }
        const auto& mark = data.marks[i];
        if (i && text[i] >= 0x300 && text[i] <= 0x36f && mark == data.marks[i-1] &&
            !Formula::Token(text[i-1])) styles[i] = styles[i-1];
        const auto& font = styles[i] == Style::Other ? mark.custom : profile.Font(styles[i]);
        auto& letter = letters_[i];
        letter.em = profile.Points(mark, levels[i]);
        char32_t scalar = mark.style == Style::Greek ? GreekLetter(text[i]) : text[i];
        if (mark.style == Style::Math && (scalar == U'≤' || scalar == U'≥'))
            scalar = scalar == U'≤' ? U'⩽' : U'⩾';
        const bool pair = scalar >= 0xd800 && scalar <= 0xdbff;
        if (pair) scalar = 0x10000 + (scalar - 0xd800) * 1024 + text[i+1] - 0xdc00;
        letter.greek = styles[i] == Style::Greek || styles[i] == Style::UpperGreek;
        letter.variable = styles[i] == Style::Variable;
        letter.face = fonts.Resolve(font, scalar);
        if (scalar <= 0xffff) display_[i] = static_cast<wchar_t>(scalar);
        if (pair) {
            letters_[i+1] = letter;
            if (scalar <= 0xffff) display_[i+1] = 0; // fallback has one UTF-16 unit
            ++i;
            continue;
        }
        if (mark.style != Style::Math || levels[i]) continue;
        // A decimal comma is part of the number, with no punctuation gap.
        if (decimal[depth] && text[i] == L',' && i + 1 < text.size() &&
            text[i+1] >= L'0' && text[i+1] <= L'9') continue;
        const double space = OperatorSpace(text, i, letter.em, profile.operatorSpacing);
        if (!space) continue;
        if (i && !Contains(L",;", text[i]) && !Contains(spaces,text[i-1]) &&
            !Formula::Opens(text[i-1]) && !letters_[i-1].after &&
            (text[i-1] > L' ' || text[i-1] == Formula::close) && !Contains(opening, text[i-1]))
            letter.before = space;
        if (i + 1 < text.size() && text[i+1] > L' ' && !Contains(closing, text[i+1]) && !Contains(spaces,text[i+1]))
            letter.after = space;
    }
    stops_.resize(text.size() + 1);
    int at = 0;
    Finish(Measure(fonts, data, 0, at, advance_));
    letters_.clear();
    display_.clear();
}

void FormulaLayout::AddGlyph(int anchor, const Face& face, GlyphId id, double em, Point origin)
{
    const auto advance = static_cast<float>(face->Metrics(id, em).advance);
    runs_.push_back({anchor, anchor + 1, face, em, origin, {{id}, {advance}, {{}}, {0}}});
}

// Resolve all nested translations once, then include left and right overhangs.
void FormulaLayout::Finish(Bounds bounds)
{
    bool empty = true;
    auto include = [&](Point p) {
        if (empty) ink_ = {p.x, p.y, p.x, p.y};
        empty = false;
        ink_.left = std::min(ink_.left, p.x);
        ink_.right = std::max(ink_.right, p.x);
        ink_.top = std::min(ink_.top, p.y);
        ink_.bottom = std::max(ink_.bottom, p.y);
    };
    for (auto& shape : shapes_) {
        const auto& s = stops_[shape.anchor];
        for (auto& p : shape.path) {
            p.x += s.x;
            p.y += s.baseline;
            include(p);
        }
    }
    for (auto& run : runs_) {
        run.origin.x += stops_[run.first].x;
        run.origin.y += stops_[run.first].baseline;
        double x = 0;
        const auto& g = run.glyphs;
        for (size_t i = 0; i < g.ids.size(); ++i) {
            const auto ink = run.face->Metrics(g.ids[i], run.em).ink.Moved(g.offsets[i]);
            if (ink.Width() > 0 && ink.Height() > 0) {
                include({run.origin.x + x + ink.left, run.origin.y + ink.top});
                include({run.origin.x + x + ink.right, run.origin.y + ink.bottom});
            }
            x += g.advances[i];
        }
    }
    const double dx = -std::min(0., ink_.left);
    baseline_ = -std::min(bounds.top, ink_.top);
    size_ = {0, 0, dx + std::max(advance_, ink_.right), baseline_ + std::max(bounds.bottom, ink_.bottom)};
    if (!empty) ink_ = ink_.Moved({dx, baseline_});
    for (auto& s : stops_) {
        s.x += dx;
        s.baseline += baseline_;
    }
    for (auto& row : rows_) {
        const auto& start = stops_[row.first];
        row.bounds.left = start.x;
        row.bounds.right = stops_[row.last].x + stops_[row.last].blank;
        row.bounds.top += start.baseline;
        row.bounds.bottom += start.baseline;
    }
    for (auto& object : objects_) {
        const auto& start = stops_[object.first];
        object.bounds = object.bounds.Moved({start.x, start.baseline});
    }
    for (auto& r : runs_) {
        r.origin.x += dx;
        r.origin.y += baseline_;
    }
    for (auto& shape : shapes_) for (auto& p : shape.path) {
        p.x += dx;
        p.y += baseline_;
    }
}

void FormulaLayout::Shift(int first, int end, double dy)
{
    for (int i = first; i < end; ++i) stops_[i].baseline += dy;
}

FormulaLayout::Bounds FormulaLayout::Measure(FontSource& fonts, const FormulaData& data, int level, int& at, double& x)
{
    const int field = at;
    const double left = x;
    const double step = levels_[level] * data.profile.lineSpacing / 100;
    // At 150% MathType leaves about half an em between tall rows even
    // when the distance between their baselines already exceeds the step.
    const double clearance = std::max(0., step - levels_[level]);
    const auto firstRow = rows_.size();
    Bounds bounds{}, previous{};
    double baseline = 0;
    for (;;) {
        const int first = at;
        double right = left;
        const auto box = MeasureLine(fonts, data, level, field, at, right);
        if (first != field) baseline += (std::max)(step, previous.bottom - box.top + clearance);
        Shift(first, at + 1, baseline);
        const Bounds row{baseline + box.top, baseline + box.bottom};
        if (first == field) bounds.top = row.top;
        bounds.bottom = row.bottom;
        rows_.push_back({first, at, {0, box.top, 0, box.bottom}});
        x = (std::max)(x, right);
        if (at == static_cast<int>(data.text.size()) || data.text[at] != L'\n') break;
        previous = box;
        ++at;
    }
    // Align the first marker of each row within this field only.
    std::vector<std::pair<size_t, double>> anchors;
    double target = left;
    for (auto i = firstRow; i < rows_.size(); ++i) {
        const auto& row = rows_[i];
        if (stops_[row.first].field != field) continue;
        for (int j = row.first; j < row.last; ++j) {
            if (data.text[j] != Formula::alignPoint || stops_[j].field != field) continue;
            anchors.emplace_back(i, stops_[j].x);
            target = std::max(target, stops_[j].x);
            break;
        }
    }
    for (auto [i, pos] : anchors) {
        const auto& row = rows_[i];
        for (int j = row.first; j <= row.last; ++j) stops_[j].x += target-pos;
        x = std::max(x, stops_[row.last].x + stops_[row.last].blank);
    }
    const auto align = data.AlignmentAt(at);
    if (anchors.empty() && align != RowAlign::Left) {
        for (auto i = firstRow; i < rows_.size(); ++i) {
            const auto& row = rows_[i];
            if (stops_[row.first].field != field) continue;
            const auto& last = stops_[row.last];
            const double dx = (x - last.x - last.blank) * (align == RowAlign::Center ? .5 : 1.);
            for (int j = row.first; j <= row.last; ++j) stops_[j].x += dx;
        }
    }
    return bounds;
}

double FormulaLayout::ScriptOffset(const Profile& profile, double em, bool upper, Bounds box) const
{
    const double shift = em * (upper ? -profile.upper : profile.lower) / 100;
    if (!math_->math) return shift;
    const auto& m = *math_->math;
    const double unit = em / math_->units;
    return upper ? std::min(shift, -unit * m.supBottom - box.bottom)
                 : std::max(shift, -unit * m.subTop - box.top);
}

double FormulaLayout::ScriptGap(const Profile& profile, double em) const
{
    return em * std::max(profile.gap / 100,
                         math_->math ? double(math_->math->scriptGap) / math_->units : 0.);
}

void FormulaLayout::Connect(int first, int end, int above, int below)
{
    for (int i = first; i <= end; ++i) {
        auto& s = stops_[i];
        if (s.field == first) {
            s.above = above;
            s.below = below;
        }
    }
}

FormulaLayout::Bounds FormulaLayout::MeasureLine(FontSource& fonts, const FormulaData& data, int level, int field, int& at, double& x)
{
    const auto& text = data.text;
    const auto& profile = data.profile;
    const double em = levels_[level], gap = em / 24;
    const int first = at, end = static_cast<int>(text.size());
    Bounds bounds{0, 0};
    if (at == end || text[at] < L' ') bounds = {-.78 * em, .21 * em};
    wchar_t previous = 0;
    double column = x, italicCorrection = 0, advanceEnd = x;
    int previousStart = 0;
    Bounds other{}, base{};
    for (;;) {
        stops_[at] = {x, 0, level, field};
        stops_[at].em = at > first && letters_[at - 1].face ? letters_[at - 1].em : em;
        const bool lineEnd = at == end || text[at] == Formula::close || text[at] == Formula::separator || text[at] == L'\n';
        // The script correction is capped. Keep the insertion stop at the
        // full advance of lambda both before scripts and at the end of a field.
        if (at > first && text[at-1] == L'λ' && (lineEnd || text[at] == Formula::sub || text[at] == Formula::sup))
            stops_[at].x = advanceEnd;
        if (lineEnd) {
            if (at == first) {
                stops_[at].blank = .45 * em;
                x += stops_[at].blank;
            }
            return bounds;
        }
        if (text[at] == L'\t' || text[at] == Formula::alignPoint) {
            base = {};
            if (text[at] == L'\t') {
                const double left = stops_[first].x, step = 2 * em;
                x = left + (std::floor((x-left)/step) + 1) * step;
            }
            previous = 0;
            italicCorrection = 0;
            ++at;
            continue;
        }
        if (Tpl::Reserved(text[at])) {
            italicCorrection = 0;
            if (!level && Tpl::Operator(text[at]) && at > first && !letters_[at-1].after &&
                !Contains(spaces, text[at-1]) && !Contains(opening, text[at-1])) {
                x += em * profile.operatorSpacing / 600;
                stops_[at].x = x;
            }
            const int start = at;
            const auto box = text[at] == Tpl::matrix ? MeasureMatrix(fonts, data, level, at, x)
                                                     : MeasureTemplate(fonts, data, level, at, x);
            objects_.push_back({start, at, {0, box.top, x - stops_[start].x, box.bottom}});
            base = box;
            bounds.top = (std::min)(bounds.top, box.top);
            bounds.bottom = (std::max)(bounds.bottom, box.bottom);
            previous = 0;
            continue;
        }
        if (Formula::Opens(text[at])) {
            const auto kind = text[at++];
            // Adjacent lower and upper fields share a column. Leave enough
            // room for nested scripts in either half of the pair.
            const bool paired = previous && previous != kind;
            if (!paired) column = x;
            // The slanted top needs room beside a superscript. A subscript
            // starts at the advance, even when it is entered second.
            const bool upper = kind == Formula::sup;
            // The rightmost part of italic lambda is at the foot, away
            // from the superscript. Use the same column for both scripts.
            if (!paired && at - 1 > first && text[at-2] == L'λ') {
                column -= italicCorrection;
                italicCorrection = 0;
            }
            const double left = column + gap - (upper ? 0 : italicCorrection);
            double right = left;
            const int child = at;
            const auto box = Measure(fonts, data, level + 1, at, right);
            double dy = ScriptOffset(profile, em, upper, box);
            // Both members of a pair attach to the same nucleus. At a tall
            // fence the upper baseline is about a quarter em inside its top,
            // the lower one just below its foot (MathType 7).
            if (upper && base.top < -.8 * em) dy = std::min(dy, base.top + em / 4);
            if (!upper && base.bottom > .3 * em) dy = std::max(dy, base.bottom + em / 12);
            if (paired) {
                const double between = ScriptGap(profile, em);
                if (upper) dy = (std::min)(dy, other.top - between - box.bottom);
                else dy = (std::max)(dy, other.bottom + between - box.top);
                stops_[child - 1].join = true;
                Connect(previousStart, child - 2, upper ? child : -1, upper ? -1 : child);
                Connect(child, at, upper ? -1 : previousStart, upper ? previousStart : -1);
            }
            previousStart = child;
            ++at; // closing token
            Shift(child, at, dy);
            other = {box.top + dy, box.bottom + dy};
            const double origin = stops_[child - 1].x;
            objects_.push_back({child - 1, at, {left - origin, other.top, right - origin, other.bottom}});
            bounds.top = (std::min)(bounds.top, other.top);
            bounds.bottom = (std::max)(bounds.bottom, other.bottom);
            x = (std::max)(x, right + gap);
            previous = paired ? 0 : kind;
            if (paired || (at < end && text[at] == kind)) {
                base = {};
                italicCorrection = 0;
            }
            continue;
        }
        previous = 0;
        const int start = at;
        const auto& letter = letters_[start];
        ++at;
        if (!letter.before && !letter.after) {
            while (at < end && letters_[at].face == letter.face && letters_[at].em == letter.em &&
                   !letters_[at].before && !letters_[at].after) ++at;
        }
        auto display = display_.substr(start, at - start);
        std::erase(display, L'\0');
        auto glyphs = letter.face->Shape(display, letter.em);
        std::vector<double> positions{0};
        double inkStart = 0, inkEnd = 0;
        const bool alignOperator = data.marks[start].style == Style::Math && at == start + 1 &&
                                   Contains(L"=+-−", text[start]);
        // The caret is a UI affordance. A short letter in a field must not
        // force the radical, fence or fraction to clear an entire line box.
        for (size_t i = 0; i < glyphs.ids.size(); ++i) {
            auto ink = letter.face->Metrics(glyphs.ids[i], letter.em).ink.Moved(glyphs.offsets[i]);
            if (alignOperator) {
                const double dy = -axis_ * letter.em / Em() - ink.Center().y;
                glyphs.offsets[i].y += dy;
                ink = ink.Moved({0, dy});
            }
            inkStart = std::min(inkStart, positions.back() + ink.left);
            inkEnd = std::max(inkEnd, positions.back() + ink.right);
            bounds.top = std::min(bounds.top, ink.top);
            bounds.bottom = std::max(bounds.bottom, ink.bottom);
            base = {ink.top, ink.bottom};
            positions.push_back(positions.back() + glyphs.advances[i]);
        }
        if (start == first) stops_[start].em = letter.em;
        // Negative bearings (notably Times Italic f) can run into a
        // preceding subscript. Shift the run and its insertion stops once.
        if ((field && start == first) || (start > first && text[start-1] == Formula::close)) {
            x -= std::min(0., inkStart + letter.before);
            stops_[start].x = x;
        }
        size_t index = 0;
        for (int i = start + 1; i < at; ++i) {
            if (display_[i]) ++index;
            const auto cluster = glyphs.clusters[index];
            auto& stop = stops_[i];
            stop = {x + letter.before + positions[cluster], 0, level, field, letter.em};
            stop.continuation = !display_[i] || cluster == glyphs.clusters[index-1] ||
                                (text[i] >= 0xdc00 && text[i] <= 0xdfff);
        }
        // Keep the italic f clear of the following parenthesis or script.
        const bool next = field || (at < end && (text[at] >= L' ' || Formula::Opens(text[at])));
        const double overhang = std::max(0., inkEnd - positions.back());
        italicCorrection = letter.face->style.italic && at < end && Formula::Opens(text[at]) ?
            std::min(overhang, letter.em * .2) : 0.;
        advanceEnd = x + letter.before + positions.back() + letter.after;
        // A switch between Times Italic and Symbol Italic splits a word
        // into runs. As within one run, use advances between variables.
        const bool mixedWord = at < end &&
            ((letters_[at-1].greek && letters_[at].variable) ||
             (letters_[at-1].variable && letters_[at].greek));
        x = advanceEnd + (next && !mixedWord ? overhang : 0.);
        runs_.push_back({start, at, letter.face, letter.em, {letter.before, 0}, std::move(glyphs)});
    }
}

Box FormulaLayout::Caret(int pos) const
{
    return Caret(pos, stops_[pos].em);
}

Box FormulaLayout::InputCaret(const Formula& formula) const
{
    const int pos = formula.Caret();
    if (formula.Selected()) return Caret(pos);
    return Caret(pos, formula.Data().profile.Points(formula.Current(), stops_[pos].level));
}

std::optional<Box> FormulaLayout::InputLine(int pos, bool includeRoot) const
{
    const auto& stop = stops_[pos];
    if (!includeRoot && !stop.field && !stop.blank) return {};
    for (const auto& row : rows_)
        if (row.first <= pos && pos <= row.last && stops_[row.first].field == stop.field)
            return row.bounds;
    return {};
}

Box FormulaLayout::Caret(int pos, double em) const
{
    const auto& s = stops_[pos];
    return {s.x, s.baseline - .78 * em, s.x + em / 20, s.baseline + .21 * em};
}

Box FormulaLayout::Cell(int pos) const
{
    const auto& s = stops_[pos];
    auto rect = Caret(pos);
    if (s.blank) rect.right = s.x + s.blank;
    else if (pos + 1 < static_cast<int>(stops_.size())) {
        int next = pos + 1;
        while (stops_[next].continuation) ++next;
        if (stops_[next].field == s.field && stops_[next].em != s.em) rect = Caret(pos, stops_[next].em);
        rect.right = stops_[next].x;
    }
    return rect;
}

int FormulaLayout::HitLine(Point point) const
{
    // Measure records the lines of a slot before the surrounding line.
    // A click on a sign itself therefore falls through to its parent.
    for (const auto& row : rows_) {
        const auto& box = row.bounds;
        if (point.x >= box.left && point.x <= box.right && point.y >= box.top && point.y <= box.bottom)
            return row.first;
    }
    return Hit(point);
}

std::optional<Box> FormulaLayout::SelectedLine(int first, int last) const
{
    if (first < last) {
        for (const auto& row : rows_)
            if (row.first == first && row.last == last && row.bounds.Height() > 0) return row.bounds;
    }
    return {};
}

std::vector<Box> FormulaLayout::SelectionBoxes(const Formula& formula) const
{
    const auto [first, last] = formula.Selection();
    if (first == last) return {};
    if (auto line = SelectedLine(first, last)) return {*line};

    // Selection() balances delimiters. Draw only the outermost objects
    // in the range, leaving unselected siblings in the same column clear.
    std::vector<Box> boxes;
    const int field = stops_[first].field;
    for (const auto& object : objects_) {
        const auto& start = stops_[object.first];
        if (object.first < first || object.last > last || start.field != field) continue;
        const auto& box = object.bounds;
        if (start.join && object.first > first && !boxes.empty()) {
            auto& pair = boxes.back();
            pair = {std::min(pair.left, box.left), std::min(pair.top, box.top),
                    std::max(pair.right, box.right), std::max(pair.bottom, box.bottom)};
        } else boxes.push_back(box);
    }
    for (int i = first; i < last; ++i) {
        const auto& s = stops_[i];
        if (s.field != field || s.continuation || Formula::Opens(formula.Text()[i])) continue;
        auto box = Cell(i);
        if (formula.Text()[i] == L'\n') box.right = box.left + .45 * s.em;
        boxes.push_back(box);
    }
    return boxes;
}

int FormulaLayout::Hit(Point point) const
{
    // Restrict the search to the visible row, even when another row is wider.
    const Row* row = &rows_.front();
    double verticalDistance = INFINITY;
    for (const auto& candidate : rows_) {
        if (stops_[candidate.first].field != 0) continue;
        const double y = point.y;
        const double distance = (std::max)({candidate.bounds.top - y, y - candidate.bounds.bottom, 0.});
        if (distance < verticalDistance) {
            row = &candidate;
            verticalDistance = distance;
        }
    }
    // Include the free space around a short entry in its own cell. Children
    // were measured first, so the innermost matching rectangle wins.
    int first = row->first, last = row->last;
    for (const auto& cell : matrixCells_) {
        if (cell.anchor < first || cell.anchor > last) continue;
        const auto& origin = stops_[cell.anchor];
        const auto box = cell.bounds.Moved({origin.x, origin.baseline});
        if (point.x < box.left || point.x > box.right || point.y < box.top || point.y > box.bottom) continue;
        first = cell.first;
        last = cell.last;
        break;
    }
    int best = first;
    double distance = INFINITY;
    for (int i = first; i <= last; ++i) {
        const auto& s = stops_[i];
        if (s.continuation || s.join) continue;
        const auto rect = Caret(i);
        if (s.blank && point.x >= s.x && point.x < s.x + s.blank &&
            point.y >= rect.top && point.y <= rect.bottom) return i;
        const double dx = point.x - s.x;
        const double dy = point.y - rect.Center().y;
        const auto d = dx * dx + dy * dy;
        if (d < distance) {
            best = i;
            distance = d;
        }
    }
    return best;
}

int FormulaLayout::Vertical(int pos, bool down) const
{
    const auto from = Caret(pos).Center();
    const auto& current = stops_[pos];
    const int sibling = down ? current.below : current.above;
    double nextRow = INFINITY;
    for (const auto& s : stops_) {
        if (s.field != current.field) continue;
        const double dy = down ? s.baseline - current.baseline : current.baseline - s.baseline;
        if (dy > 0) nextRow = (std::min)(nextRow, dy);
    }
    const bool across = nextRow == INFINITY && sibling >= 0;
    // At an outer row, a taller entry in the adjacent column may have a
    // different baseline. It is still on the same row, never above or below.
    int skipFirst = 0, skipLast = -1;
    if (nextRow == INFINITY && !across) {
        for (const auto& cell : matrixCells_) {
            if (cell.first == current.field) skipFirst = cell.anchor + 1;
            if (cell.anchor + 1 == skipFirst) skipLast = cell.last;
        }
    }
    int best = pos;
    double distance = INFINITY;
    for (int i = 0; i < static_cast<int>(stops_.size()); ++i) {
        const auto& s = stops_[i];
        if (i >= skipFirst && i <= skipLast) continue;
        if (s.continuation || s.join) continue;
        if (across && s.field != sibling) continue;
        const double baselineDelta = down ? s.baseline - current.baseline : current.baseline - s.baseline;
        if (!across && baselineDelta <= 0) continue;
        if (nextRow != INFINITY && (s.field != current.field || baselineDelta != nextRow)) continue;
        const auto to = Caret(i).Center();
        const double d = 2 * std::abs(to.x - from.x) + std::abs(baselineDelta);
        if (d < distance) {
            best = i;
            distance = d;
        }
    }
    return best;
}
