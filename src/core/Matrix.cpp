#include "Formula.h"
#include <algorithm>
#include <numeric>

namespace {
bool ValidLines(const std::vector<MatrixLine>& lines, int count)
{
    return lines.empty() || (lines.size() == size_t(count + 1) &&
        std::all_of(lines.begin(), lines.end(), [](MatrixLine line) {
            return line >= MatrixLine::None && line <= MatrixLine::Dotted;
        }));
}

bool SameLines(const std::vector<MatrixLine>& a, const std::vector<MatrixLine>& b)
{
    if (!a.empty() && !b.empty()) return a == b;
    const auto& lines = a.empty() ? b : a;
    return std::all_of(lines.begin(), lines.end(), [](MatrixLine line) { return line == MatrixLine::None; });
}

// A uniform set of internal rules continues through inserted rows/columns.
// For mixed rules, retain each existing partition and leave new gaps clear.
MatrixLine NewRule(const std::vector<MatrixLine>& lines)
{
    if (lines.size() < 3) return MatrixLine::None;
    return std::all_of(lines.begin() + 1, lines.end() - 1,
                       [&](MatrixLine line) { return line == lines[1]; })
           ? lines[1] : MatrixLine::None;
}

void ResizeLines(std::vector<MatrixLine>& lines, int count)
{
    // Resizing at the bottom/right must move the outer border with the edge.
    const auto edge = lines.empty() ? MatrixLine::None : lines.back();
    const auto inner = NewRule(lines);
    if (!lines.empty()) lines.pop_back();
    lines.resize(count, inner);
    lines.push_back(edge);
}
}

bool MatrixSpec::Valid() const
{
    return rows > 0 && cols > 0 && rows <= Formula::maxLength / cols &&
        horizontal >= Horizontal::Left && horizontal <= Horizontal::Decimal &&
        vertical >= Vertical::Top && vertical <= Vertical::Bottom &&
        ValidLines(rowLines, rows) && ValidLines(colLines, cols);
}

bool MatrixSpec::operator==(const MatrixSpec& other) const
{
    return rows == other.rows && cols == other.cols && horizontal == other.horizontal &&
        vertical == other.vertical && equalRows == other.equalRows && equalCols == other.equalCols &&
        SameLines(rowLines, other.rowLines) && SameLines(colLines, other.colLines);
}

void MatrixSpec::Resize(int r, int c)
{
    rows = r;
    cols = c;
    if (r <= 0 || c <= 0 || r > Formula::maxLength / c) return;
    ResizeLines(rowLines, rows);
    ResizeLines(colLines, cols);
}

int Formula::MatrixStart() const
{
    if (Selected()) {
        const auto [first, last] = Selection();
        if (Text()[first] == Tpl::matrix && FieldEnd(first + 1, false, true) + 1 == last) return first;
    }
    for (int p = Caret(); p > 0;) {
        p = FieldStart(p, false, true) - 1;
        if (p >= 0 && Text()[p] == Tpl::matrix) return p;
    }
    return -1;
}

std::optional<MatrixSpec> Formula::CurrentMatrix() const
{
    const int p = MatrixStart();
    if (p < 0) return {};
    return *Data().marks[p].matrix;
}

// Keep each whole cell as an interval of the original text. Its end may
// follow nested separators and line breaks. Maps describe which old row
// and column to copy at each destination, with -1 for a new empty cell.
struct Formula::MatrixRange {
    const MatrixSpec& spec;
    std::vector<int> starts, rowMap, colMap;
    int row = 0, col = 0;

    MatrixRange(const Formula& f, int open)
        : spec(*f.Data().marks[open].matrix), starts{open + 1}, rowMap(spec.rows), colMap(spec.cols)
    {
        std::iota(rowMap.begin(), rowMap.end(), 0);
        std::iota(colMap.begin(), colMap.end(), 0);
        for (int i = 0; i < spec.rows * spec.cols; ++i) {
            if (starts.back() <= f.Caret()) {
                row = i / spec.cols;
                col = i % spec.cols;
            }
            starts.push_back(f.FieldEnd(starts.back()) + 1);
        }
        if (f.Caret() >= starts.back()) row = col = 0;
    }
};

bool Formula::MatrixWouldLoseData(const MatrixSpec& spec) const
{
    const int p = MatrixStart();
    if (p < 0) return false;
    const MatrixRange range(*this, p);
    for (int i = 0; i < range.spec.rows * range.spec.cols; ++i) {
        if ((i / range.spec.cols >= spec.rows || i % range.spec.cols >= spec.cols) &&
            range.starts[i+1] > range.starts[i] + 1) return true;
    }
    return false;
}

bool Formula::ChangeMatrix(const MatrixSpec& spec)
{
    const int p = MatrixStart();
    if (p < 0 || !spec.Valid()) return false;
    if (spec == *Data().marks[p].matrix) return true;
    MatrixRange range(*this, p);
    range.rowMap.resize(spec.rows, -1);
    range.colMap.resize(spec.cols, -1);
    return ReplaceMatrix(range, spec, std::min(range.row, spec.rows-1), std::min(range.col, spec.cols-1));
}

bool Formula::EditMatrix(MatrixAction action)
{
    using enum MatrixAction;
    const int p = MatrixStart();
    if (p < 0 || action < Above || action > DeleteCol) return false;
    MatrixRange range(*this, p);
    auto spec = range.spec;
    const bool row = action == Above || action == Below || action == DeleteRow;
    auto& count = row ? spec.rows : spec.cols;
    auto& lines = row ? spec.rowLines : spec.colLines;
    auto& indices = row ? range.rowMap : range.colMap;
    int at = row ? range.row : range.col;
    if (action == DeleteRow || action == DeleteCol) {
        if (count == 1) return false;
        indices.erase(indices.begin() + at);
        if (!lines.empty()) lines.erase(lines.begin() + std::max(1, at));
        --count;
        at = std::min(at, count - 1);
    } else {
        if (action == Below || action == Right) ++at;
        indices.insert(indices.begin() + at, -1);
        if (!lines.empty()) lines.insert(lines.begin() + std::max(1, at), NewRule(lines));
        ++count;
        if (!spec.Valid()) return false;
        // MathType keeps the same row and column numbers. Inserting before
        // moves into the blank cell, inserting after keeps the original cell.
        at = row ? range.row : range.col;
    }
    return ReplaceMatrix(range, spec, row ? at : range.row, row ? range.col : at);
}

bool Formula::ReplaceMatrix(const MatrixRange& range, const MatrixSpec& spec, int row, int col)
{
    const int open = range.starts.front() - 1;
    std::wstring value(1, Tpl::matrix);
    std::vector<Mark> marks(1);
    marks.front().matrix = spec;
    int caret = open + 1;
    bool sameCell = false;
    for (int r = 0; r < spec.rows; ++r) {
        for (int c = 0; c < spec.cols; ++c) {
            const int fromRow = range.rowMap[r], fromCol = range.colMap[c];
            const int source = fromRow * range.spec.cols + fromCol;
            if (r == row && c == col) {
                caret = open + int(value.size());
                sameCell = fromRow == range.row && fromCol == range.col &&
                           Caret() > open && Caret() < range.starts.back();
                if (sameCell) caret += Caret() - range.starts[source];
                else if (fromRow >= 0 && fromCol >= 0)
                    caret += range.starts[source + 1] - range.starts[source] - 1;
            }
            if (fromRow >= 0 && fromCol >= 0) {
                const int start = range.starts[source], end = range.starts[source + 1] - 1;
                value.append(Text(), start, end - start);
                marks.insert(marks.end(), Data().marks.begin() + start, Data().marks.begin() + end);
            }
            value += separator;
            marks.emplace_back();
        }
    }
    value.back() = close;
    if (!Replace(open, range.starts.back(), value, caret, marks)) return false;
    if (!sameCell) Move(caret);
    return true;
}
