#include "Formula.h"
#include <algorithm>
#include <cmath>

namespace {
// Contents is a sequence of little-endian 16-bit words on Windows.
static_assert(sizeof(wchar_t) == 2);
constexpr std::wstring_view header = L"\x4e49\x5844\x0001"; // ASCII INDX, version 1

bool high(wchar_t c) { return c >= 0xd800 && c <= 0xdbff; }
bool low(wchar_t c) { return c >= 0xdc00 && c <= 0xdfff; }

// Only the one-word run for a matrix opener carries this extension.
// Two bits per boundary, rows first, starting at the least significant bit.
void WriteMatrix(std::wstring& meta, const MatrixSpec& spec)
{
    meta += wchar_t(spec.rows);
    meta += wchar_t(spec.cols);
    meta += wchar_t(int(spec.horizontal) | (int(spec.vertical) << 3) |
                    (int(spec.equalRows) << 5) | (int(spec.equalCols) << 6));
    int bit = 0;
    auto write = [&](const std::vector<MatrixLine>& lines, int count) {
        for (int i = 0; i <= count; ++i) {
            if (!bit) meta += wchar_t(0);
            if (!lines.empty()) meta.back() |= wchar_t(int(lines[i]) << bit);
            bit = (bit + 2) % 16;
        }
    };
    write(spec.rowLines, spec.rows);
    write(spec.colLines, spec.cols);
}

bool ReadMatrix(std::wstring_view& meta, Mark& mark)
{
    if (meta.size() < 3) return false;
    MatrixSpec spec;
    spec.rows = meta[0];
    spec.cols = meta[1];
    const int flags = meta[2];
    spec.horizontal = MatrixSpec::Horizontal(flags & 7);
    spec.vertical = MatrixSpec::Vertical((flags >> 3) & 3);
    spec.equalRows = (flags & 32) != 0;
    spec.equalCols = (flags & 64) != 0;
    if (flags > 127 || !spec.Valid()) return false;
    meta.remove_prefix(3);
    const int boundaries = spec.rows + spec.cols + 2;
    const size_t words = (boundaries + 7) / 8;
    if (meta.size() < words || (boundaries % 8 && (meta[words-1] >> (2 * (boundaries % 8))))) return false;
    spec.Resize(spec.rows, spec.cols);
    int i = 0;
    for (auto* lines : {&spec.rowLines, &spec.colLines}) {
        for (auto& line : *lines) {
            line = MatrixLine((meta[i / 8] >> (2 * (i % 8))) & 3);
            ++i;
        }
    }
    meta.remove_prefix(words);
    mark.matrix = spec;
    return true;
}
}

std::wstring FormulaData::Contents() const
{
    const auto meta = Metadata();
    std::wstring result(header);
    result += static_cast<wchar_t>(text.size());
    result += text;
    result += static_cast<wchar_t>(meta.size());
    result += meta;
    return result;
}

std::optional<FormulaData> FormulaData::ReadContents(std::wstring_view contents)
{
    if (!contents.starts_with(header) || contents.size() < header.size() + 2) return {};
    contents.remove_prefix(header.size());
    const size_t count = contents.front();
    if (count > maxUnits || contents.size() < count + 2 || contents[count + 1] != contents.size() - count - 2)
        return {};
    FormulaData data;
    data.text = contents.substr(1, count);
    if (!data.ReadMetadata(contents.substr(count + 2))) return {};
    return data;
}

// UTF-16 EQP followed by runs. Lengths count UTF-16 code units, including
// delimiters. A custom face belongs only to its own run.
std::wstring FormulaData::Metadata() const
{
    const auto eqp = profile.Eqp();
    std::wstring result(1, static_cast<wchar_t>(eqp.size()));
    result += eqp;
    for (size_t i = 0; i < marks.size();) {
        const auto& m = marks[i];
        size_t end = i + 1;
        while (!m.matrix && end < marks.size() && marks[end] == m) ++end;
        // Runs have at most 3072 units. Pack both alignments above the 12-bit count.
        result += static_cast<wchar_t>((end - i) | (int(m.fenceAlign) << 12) | (int(m.alignment) << 14));
        result += static_cast<wchar_t>(m.style);
        result += static_cast<wchar_t>(m.size);
        if (m.size == SizeKind::Other) result += static_cast<wchar_t>(m.hundredths);
        if (m.style == Style::Other) {
            result += static_cast<wchar_t>((m.custom.bold ? 1 : 0) | (m.custom.italic ? 2 : 0));
            result += static_cast<wchar_t>(m.custom.name.size());
            result += m.custom.name;
        }
        if (m.matrix && m.matrix->Valid()) WriteMatrix(result, *m.matrix);
        i = end;
    }
    if (alignment != RowAlign::Left) {
        result += L'\0'; // zero-length run introduces the root alignment
        result += static_cast<wchar_t>(alignment);
    }
    return result;
}

bool FormulaData::ReadMetadata(std::wstring_view meta)
{
    if (meta.empty() || meta.size() > maxMetadata || text.size() > maxUnits) return false;
    const size_t n = meta.front();
    if (n >= meta.size()) return false;
    auto parsed = Profile::Parse(meta.substr(1, n));
    if (!parsed) return false;
    meta.remove_prefix(n + 1);
    std::vector<Mark> values;
    RowAlign root = RowAlign::Left;
    while (!meta.empty()) {
        if (meta.size() == 2 && !meta[0] && (meta[1] == 1 || meta[1] == 2)) {
            root = static_cast<RowAlign>(meta[1]);
            break;
        }
        const size_t count = meta[0] & 0xfff;
        if (meta.size() < 3 || !count || count > text.size() - values.size() ||
            meta[1] >= static_cast<int>(Style::Mixed) || meta[2] >= static_cast<int>(SizeKind::Mixed))
            return false;
        Mark m;
        m.fenceAlign = static_cast<FenceAlign>((meta[0] >> 12) & 3);
        m.alignment = static_cast<RowAlign>(meta[0] >> 14);
        m.style = static_cast<Style>(meta[1]);
        m.size = static_cast<SizeKind>(meta[2]);
        meta.remove_prefix(3);
        if (m.size == SizeKind::Other) {
            if (meta.empty() || meta[0] < 100 || meta[0] > 14400) return false;
            m.hundredths = meta[0];
            meta.remove_prefix(1);
        }
        if (m.style == Style::Other) {
            if (meta.size() < 2 || meta[0] > 3 || meta[1] > meta.size() - 2) return false;
            m.custom = {std::wstring(meta.substr(2, meta[1])), !!(meta[0] & 1), !!(meta[0] & 2)};
            if (!m.custom.Valid()) return false;
            meta.remove_prefix(2 + meta[1]);
        }
        if (low(text[values.size()])) return false;
        if (text[values.size()] == Tpl::matrix && (count != 1 || m != Mark{} || !ReadMatrix(meta, m))) return false;
        values.insert(values.end(), count, m);
    }
    if (values.size() != text.size() || !Formula::Valid(text, true, values)) return false;
    alignment = root;
    profile = std::move(*parsed);
    marks = std::move(values);
    return true;
}

bool FormulaData::Valid() const
{
    return alignment >= RowAlign::Left && alignment <= RowAlign::Right && text.size() == marks.size() && Formula::Valid(text, true, marks);
}

bool Formula::Valid(std::wstring_view text, bool structured, std::span<const Mark> marks)
{
    if (text.size() > maxUnits || (!marks.empty() && marks.size() != text.size())) return false;
    int depth = 0, fields = 0, length = 0;
    int remaining[maxDepth + 1]{};
    for (size_t i = 0; i < text.size(); ++i) {
        const auto c = text[i];
        if (!marks.empty()) {
            const auto mode = marks[i].fenceAlign;
            if (mode < FenceAlign::Symmetric || mode > FenceAlign::Center ||
                (mode != FenceAlign::Symmetric && !Tpl::IsFence(c))) return false;
            const auto align = marks[i].alignment;
            if (align < RowAlign::Left || align > RowAlign::Right ||
                (align != RowAlign::Left && c != separator && c != close)) return false;
            if (c != Tpl::matrix && Token(c)) {
                Mark expected;
                expected.fenceAlign = mode;
                expected.alignment = align;
                if (marks[i] != expected) return false;
            } else if (c != Tpl::matrix && marks[i].matrix) return false;
        }
        if (structured && Opens(c)) {
            if (++depth > maxDepth || ++fields > maxLength) return false;
            int slots = Tpl::Reserved(c) ? Tpl::Fields(c) : 1;
            if (c == Tpl::matrix) {
                // A text-only check knows the field boundaries, but the
                // exact arity is available only with the opening mark.
                if (marks.empty()) {
                    remaining[depth] = -1;
                    continue;
                }
                const auto& m = marks[i];
                if (!m.matrix || !m.matrix->Valid() || m.style != Style::Math || m.size != SizeKind::Auto ||
                    m.custom != FontStyle{} || m.hundredths) return false;
                slots = m.matrix->rows * m.matrix->cols;
            }
            if (!slots) return false;
            remaining[depth] = slots - 1;
        } else if (structured && c == separator) {
            if (!depth || !remaining[depth] || ++fields > maxLength) return false;
            if (remaining[depth] > 0) --remaining[depth];
        } else if (structured && c == close) {
            if (!depth || remaining[depth] > 0) return false;
            --depth;
        } else {
            if ((c < L' ' && c != L'\n' && c != L'\t' && c != alignPoint) || low(c) || Tpl::Reserved(c)) return false;
            if (high(c)) {
                if (++i == text.size() || !low(text[i])) return false;
                if (!marks.empty() && marks[i] != marks[i-1]) return false;
                ++length;
            }
            if (++length > maxLength) return false;
        }
    }
    return depth == 0;
}

std::wstring Formula::Linear(std::wstring_view text, std::span<const Mark> marks)
{
    using namespace Tpl;
    std::wstring result;
    struct Parent { wchar_t kind; int columns = 0, cell = 0; };
    std::vector<Parent> parents;
    for (size_t i = 0; i < text.size(); ++i) {
        const auto c = text[i];
        if (c == alignPoint) continue;
        if (Opens(c)) parents.push_back({c});
        if (c == close && !parents.empty()) {
            const auto open = parents.back().kind;
            if (parents.back().columns) result += L'}';
            parents.pop_back();
            const int index = FenceIndex(open);
            const auto ch = index >= 0 ? right[index] : open == braKet ? L'⟩' : L'}';
            if (ch != L' ') result += ch;
        } else if (c == separator) {
            if (!parents.empty() && parents.back().kind == braKet) result += L'|';
            else if (!parents.empty() && parents.back().columns && ++parents.back().cell % parents.back().columns == 0)
                result += L"}}{{";
            else result += L"}{";
        } else if (c == matrix) {
            result += L"matrix{";
            if (i < marks.size() && marks[i].matrix) {
                parents.back().columns = marks[i].matrix->cols;
                result += L'{';
            }
        } else if (c == sub) result += L"_{";
        else if (c == sup) result += L"^{";
        else if (c == braKet) result += L'⟨';
        else if (const int index = FenceIndex(c); index >= 0) {
            if (left[index] != L' ') result += left[index];
        } else if (Fields(c)) {
            if (Operator(c)) result += operators[(c-op)/5];
            else if (c == fraction || c == smallFraction || c == slash ||
                     c == smallSlash || c == inlineSlash) result += L"frac";
            else if (c == root || c == radical) result += L'√';
            else if (c == division || c == quotient) result += L'⟌';
            else if (c == preSup || c == preSub || c == preBoth) result += L"pre";
            else if (c == negation) result += L"not";
            else if (c >= extraAccent) result += extras[c-extraAccent];
            else if (c >= wideAccent) result += std::wstring_view(L"˜^⌢⎴")[c-wideAccent];
            else if (c >= strike) result += std::wstring_view(L"−×/\\=")[c-strike];
            else if (c >= pairedArrow) result += c >= pairedArrow+9 ? L'⇌' : L'⇄';
            else if (Brace(c)) result += braces[c-brace];
            else if (Limits(c)) result += L"limits";
            else if (c >= frame) result += L'□';
            else if (Arrows(c)) result += arrows[(c-arrow)/3];
            else if (c >= under) result += unders[c-under];
            else if (c >= accent) result += accents[c-accent];
            else result += L"stack";
            result += L'{';
        } else result += c;
    }
    return result;
}

void Formula::Load(std::wstring text)
{
    FormulaData data;
    data.text = std::move(text);
    data.marks.resize(data.text.size());
    LoadData(std::move(data));
}

void Formula::LoadData(FormulaData data)
{
    if (!data.Valid()) return;
    const int end = static_cast<int>(data.text.size());
    state_ = {std::move(data), end, end, {}};
    once_ = Style::Math;
    undo_.clear();
}

void Formula::Remember()
{
    if (undo_.size() == 100) undo_.erase(undo_.begin());
    undo_.push_back(state_);
}

void Formula::SetAlignment(RowAlign alignment)
{
    const int end = FieldEnd(Selection().first);
    if (Data().AlignmentAt(end) == alignment) return;
    Remember();
    if (end == Size()) state_.data.alignment = alignment;
    else state_.data.marks[end].alignment = alignment;
}

void Formula::SetProfile(const Profile& profile)
{
    if (profile == Data().profile) return;
    Remember();
    state_.data.profile = profile;
}

std::vector<int> Formula::Levels(std::wstring_view text)
{
    struct Parent { wchar_t kind; int level, slot; };
    std::vector<Parent> parents;
    std::vector<int> levels;
    int level = 0;
    for (auto c : text) {
        levels.push_back(level);
        if (Opens(c)) {
            parents.push_back({c, level, 0});
            level += Tpl::Small(c, 0);
        } else if (c == separator) {
            auto& p = parents.back();
            level = p.level + Tpl::Small(p.kind, ++p.slot);
        } else if (c == close) {
            level = parents.back().level;
            parents.pop_back();
        }
    }
    levels.push_back(level);
    return levels;
}

int Formula::Depth() const
{
    return Levels(Text())[Caret()];
}

Mark Formula::Current() const
{
    Mark mark = state_.input;
    bool found = false;
    const auto [first, last] = Selection();
    for (int i = first; i < last; ++i) {
        if (Token(Text()[i])) continue;
        const auto& m = Data().marks[i];
        if (!found) mark = m;
        else {
            if (mark.style != m.style || mark.custom != m.custom) mark.style = Style::Mixed;
            if (mark.size != m.size || mark.hundredths != m.hundredths) mark.size = SizeKind::Mixed;
        }
        found = true;
    }
    if (once_ != Style::Math) mark.style = once_;
    return mark;
}

void Formula::SetStyle(Style style, const FontStyle& custom)
{
    once_ = Style::Math;
    const auto [first, last] = Selection();
    auto set = [&](Mark& mark) { mark.style = style; mark.custom = custom; };
    if (first == last) return set(state_.input);
    bool changed = false;
    for (int i = first; i < last; ++i) {
        auto& m = state_.data.marks[i];
        if (Token(Text()[i]) || (m.style == style && m.custom == custom)) continue;
        if (!changed) Remember();
        changed = true;
        set(m);
    }
}

void Formula::SetSize(SizeKind kind, int hundredths)
{
    const auto [first, last] = Selection();
    auto set = [&](Mark& m) { m.size = kind; m.hundredths = hundredths; };
    if (first == last) return set(state_.input);
    bool changed = false;
    for (int i = first; i < last; ++i) {
        auto& m = state_.data.marks[i];
        if (Token(Text()[i]) || (m.size == kind && m.hundredths == hundredths)) continue;
        if (!changed) Remember();
        changed = true;
        set(m);
    }
}

void Formula::AdjustSize(int direction)
{
    const auto& profile = Data().profile;
    const double delta = direction * profile.sizes.back().Points(profile.Full());
    auto adjust = [&](Mark& m, int depth) {
        const double points = profile.Points(m, depth) + delta;
        m.size = SizeKind::Other;
        m.hundredths = (std::clamp)(static_cast<int>(std::lround(points * 100)), 100, 14400);
    };
    if (!Selected()) return adjust(state_.input, Depth());
    Remember();
    const auto [first, last] = Selection();
    const auto levels = Levels(Text());
    for (int i = first; i < last; ++i)
        if (!Token(Text()[i])) adjust(state_.data.marks[i], levels[i]);
}

int Formula::Next(int pos) const
{
    return pos == Size() ? pos : pos + (high(Text()[pos]) ? 2 : 1);
}

int Formula::Previous(int pos) const
{
    return pos == 0 ? pos : pos - (low(Text()[pos - 1]) ? 2 : 1);
}

int Formula::FieldStart(int pos, bool line, bool whole) const
{
    int depth = 0;
    for (int i = pos - 1; i >= 0; --i) {
        if (!depth && ((!whole && Text()[i] == separator) || (line && Text()[i] == L'\n'))) return i + 1;
        if (Text()[i] == close) ++depth;
        if (Opens(Text()[i])) {
            if (!depth) return i + 1;
            --depth;
        }
    }
    return 0;
}

int Formula::FieldEnd(int pos, bool line, bool whole) const
{
    int depth = 0;
    for (int i = pos; i < Size(); ++i) {
        if (!depth && ((!whole && Text()[i] == separator) || (line && Text()[i] == L'\n'))) return i;
        if (Opens(Text()[i])) ++depth;
        if (Text()[i] == close) {
            if (!depth) return i;
            --depth;
        }
    }
    return Size();
}

std::pair<int, int> Formula::Selection() const
{
    // Extend partial cross-field selections to whole fields. A cut, paste or
    // wrapping operation can then never leave an unmatched delimiter.
    auto [first, last] = std::minmax(state_.anchor, state_.caret);
    int a = first, b = last, depth = 0;
    for (int i = first; i < last; ++i) {
        if (!depth && Text()[i] == separator) {
            a = FieldStart(a, false, true) - 1;
            ++depth;
        }
        if (Opens(Text()[i])) ++depth;
        if (Text()[i] == close) {
            if (depth) --depth;
            else a = FieldStart(a, false, true) - 1;
        }
    }
    while (depth-- > 0) b = FieldEnd(b, false, true) + 1;
    return {a, b};
}

void Formula::Move(int position, bool extend)
{
    once_ = Style::Math;
    position = (std::clamp)(position, 0, Size());
    if (position < Size() && low(Text()[position])) --position;
    state_.caret = position;
    if (!extend) {
        state_.anchor = position;
        const int neighbor = position && !Token(Text()[position - 1]) ? position - 1 : position;
        if (neighbor == Size() || Token(Text()[neighbor])) state_.input = {};
        else {
            const auto& mark = Data().marks[neighbor];
            // A Greek glyph (e.g. Ctrl+G, L) must never switch the keyboard
            // into persistent Greek input. Only an explicit style command can.
            if (mark.style == Style::Greek) {
                state_.input.size = mark.size;
                state_.input.hundredths = mark.hundredths;
            } else state_.input = mark;
        }
    }
}

void Formula::SelectLine(int position)
{
    Move(position);
    const int end = LineEnd();
    Move(LineStart());
    Move(end, true);
}

void Formula::Step(bool right, bool extend, bool skipField)
{
    if (!extend && Selected()) {
        const auto [first, last] = Selection();
        Move(right ? last : first);
        return;
    }
    const int p = Caret();
    Move(right ? Next(p) : Previous(p), extend);
    if (!skipField && !extend) return;
    if (right && p < Size() && Opens(Text()[p])) Move(FieldEnd(Caret(), false, true) + 1, extend);
    if (!right && p > 0 && Text()[p - 1] == close) Move(FieldStart(Caret(), false, true) - 1, extend);
}

void Formula::Tab(bool backwards)
{
    const int boundary = backwards ? FieldStart() : FieldEnd();
    const bool inside = backwards ? boundary > 0 : boundary < Size();
    int pos = inside ? boundary + (backwards ? -1 : 1) : Caret();
    if (inside && Text()[backwards ? boundary - 1 : boundary] == separator) {
        Move(pos);
        return;
    }
    if (backwards) {
        while (!inside && pos > 0 && Text()[pos - 1] != close) --pos;
        if (pos > 0 && Text()[pos - 1] == close) Move(pos - 1);
        else if (inside) Move(pos);
    } else {
        while (!inside && pos < Size() && !Opens(Text()[pos])) ++pos;
        if (pos < Size() && Opens(Text()[pos])) Move(pos + 1);
        else if (inside) Move(pos);
    }
}

bool Formula::Replace(int first, int last, std::wstring_view value, int caret, const std::vector<Mark>& marks)
{
    if (marks.size() != value.size()) return false;
    auto next = Text();
    next.replace(first, last - first, value);
    if (!Valid(next, true)) return false;
    Remember();
    auto& target = state_.data.marks;
    target.erase(target.begin() + first, target.begin() + last);
    target.insert(target.begin() + first, marks.begin(), marks.end());
    state_.data.text = std::move(next);
    state_.anchor = state_.caret = caret;
    if (!value.empty()) once_ = Style::Math;
    return true;
}

bool Formula::Insert(std::wstring_view text)
{
    if (!Valid(text, false)) return false;
    const auto [first, last] = Selection();
    auto mark = state_.input;
    if (once_ != Style::Math) {
        mark.style = once_;
        mark.custom = {};
    }
    std::vector<Mark> marks(text.size(), mark);
    std::wstring value(text);
    for (size_t i = 0; i < text.size(); ++i) {
        if (Token(text[i])) marks[i] = {};
        else if (mark.style == Style::Greek) value[i] = GreekLetter(text[i]);
    }
    return Replace(first, last, value, first + static_cast<int>(text.size()), marks);
}

FormulaData Formula::Fragment() const
{
    const auto [a, b] = Selection();
    return {Text().substr(a, b - a), {Data().marks.begin() + a, Data().marks.begin() + b}, Data().profile, Alignment()};
}

bool Formula::CanMoveSelection(int target) const
{
    if (!Selected() || target < 0 || target > Size() || (target < Size() && low(Text()[target]))) return false;
    const auto [first, last] = Selection();
    if (target >= first && target <= last) return false;
    // Both ends are balanced, so the only structural limit that can change
    // is nesting depth at the destination (also for moves between slots).
    int depth = 0;
    for (int i = 0; i < target; ++i)
        depth += int(Opens(Text()[i])) - int(Text()[i] == close);
    for (int i = first; i < last; ++i) {
        depth += int(Opens(Text()[i])) - int(Text()[i] == close);
        if (depth > maxDepth) return false;
    }
    return true;
}

bool Formula::MoveSelection(int target)
{
    if (!CanMoveSelection(target)) return false;
    const auto [first, last] = Selection();
    Remember();
    auto shift = [&](auto& sequence) {
        auto base = sequence.begin();
        if (target < first) std::rotate(base + target, base + first, base + last);
        else std::rotate(base + first, base + last, base + target);
    };
    shift(state_.data.text);
    shift(state_.data.marks);
    const int start = target < first ? target : target - (last - first);
    Move(start);
    Move(start + (last - first), true);
    return true;
}

bool Formula::Paste(const FormulaData& fragment)
{
    if (!fragment.Valid()) return false;
    const auto [first, last] = Selection();
    const bool whole = first == FieldStart(first) && last == FieldEnd(first);
    const int end = first + static_cast<int>(fragment.text.size());
    if (!Replace(first, last, fragment.text, end, fragment.marks)) return false;
    if (whole && fragment.text.find(L'\n') != std::wstring::npos) {
        if (end == Size()) state_.data.alignment = fragment.alignment;
        else state_.data.marks[end].alignment = fragment.alignment;
    }
    return true;
}

std::vector<int> Formula::SelectedFences() const
{
    const auto [first, last] = Selection();
    std::vector<int> targets;
    // Selection() expands partial objects to whole templates.
    for (int i = first; i < last; ++i)
        if (Tpl::IsFence(Text()[i])) targets.push_back(i);
    if (!targets.empty()) return targets;

    // Inside a slot, skip completed siblings and climb to the nearest fence.
    int depth = 0;
    for (int i = first - 1; i >= 0; --i) {
        const auto c = Text()[i];
        if (c == close) ++depth;
        else if (Opens(c)) {
            if (depth) --depth;
            else if (Tpl::IsFence(c)) return {i};
        }
    }
    return {};
}

void Formula::AlignFences(std::optional<FenceAlign> mode)
{
    bool changed = false;
    for (int i : SelectedFences()) {
        auto& current = state_.data.marks[i].fenceAlign;
        const auto next = mode.value_or(FenceAlign((int(current) + 1) % 3));
        if (current == next) continue;
        if (!changed) Remember();
        current = next;
        changed = true;
    }
}

bool Formula::Accent(wchar_t kind)
{
    if (Selected() || Caret() == LineStart() || Token(Text()[Caret()-1])) return Wrap(kind);
    const int end = Caret(), first = Previous(end);
    std::wstring value(1, kind);
    value.append(Text(), first, end-first);
    value += close;
    std::vector<Mark> marks(value.size());
    std::copy(Data().marks.begin()+first, Data().marks.begin()+end, marks.begin()+1);
    return Replace(first, end, value, end+2, marks);
}

bool Formula::Wrap(wchar_t kind, FenceAlign mode)
{
    return WrapTemplate(kind, Tpl::Fields(kind), {}, mode);
}

bool Formula::InsertMatrix(const MatrixSpec& spec)
{
    return spec.Valid() && WrapTemplate(Tpl::matrix, spec.rows * spec.cols, spec);
}

bool Formula::WrapTemplate(wchar_t kind, int count, const MatrixMark& matrix, FenceAlign mode)
{
    if (!count) return false;
    const auto [first, last] = Selection();
    std::wstring value(1, kind);
    value.append(Text(), first, last-first);
    value.append(count-1, separator);
    value += close;
    std::vector<Mark> marks(value.size());
    marks.front().matrix = matrix;
    if (Tpl::IsFence(kind)) marks.front().fenceAlign = mode;
    std::copy(Data().marks.begin()+first, Data().marks.begin()+last, marks.begin()+1);
    if (Text().find(L'\n', first) < size_t(last)) marks[last-first+1].alignment = Alignment();
    if (!Replace(first, last, value, last+1, marks)) return false;
    state_.input = {};
    return true;
}

bool Formula::Script(wchar_t kind, bool both)
{
    if (kind != sub && kind != sup) return false;
    const auto [first, last] = Selection();
    std::wstring field(1, kind);
    field.append(Text(), first, last - first);
    field += close;
    if (both) {
        field += kind == sub ? sup : sub;
        field += close;
    }
    std::vector<Mark> marks(field.size());
    std::copy(Data().marks.begin() + first, Data().marks.begin() + last, marks.begin() + 1);
    if (Text().find(L'\n', first) < size_t(last)) marks[last-first+1].alignment = Alignment();
    if (!Replace(first, last, field, last + 1, marks)) return false;
    state_.input = {};
    return true;
}

void Formula::Erase(bool right)
{
    if (Selected()) {
        Insert(L"");
        return;
    }
    const int p = Caret();
    int a = right ? p : Previous(p), b = right ? Next(p) : p;
    if (a == b) return;
    if (Text()[a] == separator || Opens(Text()[a]) || Text()[a] == close) {
        const int start = Opens(Text()[a]) ? a : FieldStart(a, false, true)-1;
        const int end = FieldEnd(start+1, false, true);
        if (!right) {
            // Inside Ctrl+J each script is independent. From outside, use
            // the same left-to-right pairing of adjacent scripts as layout.
            int first = start;
            if (Text()[a] == close && (Text()[start] == sub || Text()[start] == sup)) {
                int partner = start;
                bool paired = false;
                for (int i = start; i > 0 && Text()[i-1] == close;) {
                    const int prev = FieldStart(i-1, false, true) - 1;
                    if (Text()[prev] != (Text()[i] == sub ? sup : sub)) break;
                    if (i == start) partner = prev;
                    paired = !paired;
                    i = prev;
                }
                if (paired) first = partner;
            }
            // Selecting a template for deletion must not adopt the style
            // of the character following the template.
            state_.anchor = end + 1;
            state_.caret = first;
            return;
        }
        const auto& matrix = Data().marks[start].matrix;
        const int slots = matrix ? matrix->rows * matrix->cols :
            (Tpl::Reserved(Text()[start]) ? Tpl::Fields(Text()[start]) : 1);
        if (end-start == slots) {
            Replace(start, end+1, L"", start, {});
            return;
        }
        state_.anchor = state_.caret = b;
        return;
    }
    Replace(a, b, L"", a, {});
}

void Formula::Undo()
{
    once_ = Style::Math;
    if (!CanUndo()) return;
    state_ = std::move(undo_.back());
    undo_.pop_back();
}
