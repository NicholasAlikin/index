#include "Latex.h"
#include "LatexSymbols.h"

namespace Latex {
namespace {
using namespace std::literals;

std::wstring depthError()
{
    return L"Превышена допустимая вложенность полей (" + std::to_wstring(Formula::maxDepth) + L").";
}

// Limits and root degrees precede the body in LaTeX, but follow it in INDX.
// Keep their marks alongside the text while reordering the fields.
struct Field {
    std::wstring text;
    std::vector<Mark> marks;

    void Token(wchar_t c) {
        text += c;
        marks.emplace_back();
    }

    void Append(const Field& other) {
        Token(Formula::separator);
        text += other.text;
        marks.insert(marks.end(), other.marks.begin(), other.marks.end());
    }
};

bool boundary(std::wstring_view t, bool degree)
{
    return t.empty() || t == L"}" || t == L"\\right" || t == L"\\end" || t == L"$" || t == L"\\)" || t == L"\\]" ||
           (degree && t == L"]");
}

class Parser {
public:
    explicit Parser(std::wstring_view source) : source_(source) {}
    Field Run();

private:
    std::wstring_view source_;
    size_t pos_ = 0, length_ = 0;
    int groups_ = 0, fields_ = 0;

    std::wstring_view Peek(bool math = true);
    bool Eat(std::wstring_view t);
    [[noreturn]] void Unexpected(const wchar_t* message);
    void Put(Field& out, std::wstring_view text, size_t start, Style style = Style::Math);
    enum class Mode { Group, Term, MatrixCell };
    void Sequence(Field& out, int depth, bool degree = false, Mode mode = Mode::Group);
    void Atom(Field& out, int depth, bool degree, bool argument = false);
    std::wstring_view Environment();
    void Matrix(Field& out, int depth);
    void Text(Field& out);
    wchar_t Fence();
    void Operator(Field& out, int row, int depth, bool degree);
};

// All positions refer to the unmodified UTF-16 input, including wrappers and
// whitespace. A control word ends at the first non-ASCII letter.
std::wstring_view Parser::Peek(bool math)
{
    if (math)
        while (pos_ < source_.size() && L" \r\n\t"sv.find(source_[pos_]) != source_.npos) ++pos_;
    if (pos_ == source_.size()) return {};
    size_t end = pos_;
    if (source_[pos_] == L'\\' && pos_ + 1 < source_.size()) {
        ++end;
        if (Letter(source_[end])) {
            while (end < source_.size() && Letter(source_[end])) ++end;
            return source_.substr(pos_, end - pos_);
        }
    }
    if (source_[end] >= 0xd800 && source_[end] <= 0xdbff && end + 1 < source_.size() &&
        source_[end + 1] >= 0xdc00 && source_[end + 1] <= 0xdfff) ++end;
    return source_.substr(pos_, end + 1 - pos_);
}

bool Parser::Eat(std::wstring_view t)
{
    if (Peek() != t) return false;
    pos_ += t.size();
    return true;
}

void Parser::Unexpected(const wchar_t* message)
{
    const auto t = Peek();
    throw Error{pos_, t.size(), message};
}

void Parser::Put(Field& out, std::wstring_view text, size_t start, Style style)
{
    if (!Formula::Valid(text, false))
        throw Error{start, pos_ - start, L"Недопустимый символ в формуле."};
    length_ += text.size();
    if (length_ > Formula::maxLength)
        throw Error{start, pos_ - start, L"Формула длиннее 1024 единиц UTF-16."};
    out.text += text;
    Mark mark;
    mark.style = style;
    out.marks.insert(out.marks.end(), text.size(), mark);
}

Field Parser::Run()
{
    if (source_.size() > maxSource)
        throw Error{maxSource, source_.size() - maxSource, L"Слишком длинный исходный текст LaTeX."};
    const auto end = Eat(L"$") ? L"$"sv : Eat(L"\\(") ? L"\\)"sv : Eat(L"\\[") ? L"\\]"sv : L""sv;
    Field out;
    Sequence(out, 0);
    if (!end.empty() && !Eat(end)) Unexpected(L"Ожидается конец математического фрагмента.");
    if (!Peek().empty()) Unexpected(L"Лишняя закрывающая скобка или текст за пределами формулы.");
    if (!Formula::Valid(out.text, true, out.marks)) Unexpected(L"Неверная структура формулы.");
    // Let the usual math style recognize isolated names. Keep explicit
    // function marks where adjacent letters would turn e.g. \sin x into sinx.
    for (size_t i = 0; i < out.text.size();) {
        if (!Letter(out.text[i])) { ++i; continue; }
        const auto start = i++;
        while (i < out.text.size() && Letter(out.text[i])) ++i;
        if (Function(std::wstring_view(out.text).substr(start, i - start)))
            for (size_t j = start; j < i; ++j)
                if (out.marks[j].style == Style::Function) out.marks[j].style = Style::Math;
    }
    return out;
}

void Parser::Sequence(Field& out, int depth, bool degree, Mode mode)
{
    // An unbraced sum or integral consumes one term. Braces explicitly
    // delimit a longer or shorter body, as they do in our own export.
    const size_t first = out.text.size();
    int brackets = 0;
    for (;;) {
        const auto t = Peek();
        if (boundary(t, degree)) return;
        if (mode != Mode::Group && t == L"&") return;
        if (mode == Mode::MatrixCell && t == L"\\\\") return;
        if (mode == Mode::Term) {
            if (!brackets) {
                if (t == L"\\\\" || t == L")" || t == L"]") return;
                const wchar_t c = t.front() == L'\\' ? Symbol(t.substr(1)) : t.front();
                if (L"=<>≤≥⩽⩾≠≈≡∼∈∉→"sv.find(c) != source_.npos) return;
                if (out.text.size() != first && L"+-−±∓"sv.find(c) != source_.npos) return;
            }
            if (t == L"(" || t == L"[") ++brackets;
            if (t == L")" || t == L"]") --brackets;
        }
        Atom(out, depth, degree);
    }
}

void Parser::Atom(Field& out, int depth, bool degree, bool argument)
{
    const auto t = Peek();
    if (boundary(t, degree) || (argument && (t == L"_" || t == L"^")))
        Unexpected(L"Ожидается аргумент. Для пустого поля введите {}.");
    const size_t start = pos_;
    pos_ += t.size();
    if (t == L"{" || t == L"\\begin") {
        const auto env = t == L"{" ? L""sv : Environment();
        if (env == L"matrix") {
            if (depth >= Formula::maxDepth)
                throw Error{start, t.size(), depthError()};
            Matrix(out, depth + 1);
        } else {
            if (!env.empty() && env != L"gathered")
                throw Error{start, pos_ - start, L"Поддерживаются только окружения matrix и gathered."};
            // Neither plain groups nor gathered add a template to the model.
            if (++groups_ > Formula::maxDepth + 32)
                throw Error{start, t.size(), L"Слишком много вложенных групп LaTeX."};
            Sequence(out, depth);
            --groups_;
        }
        if (env.empty()) {
            if (!Eat(L"}")) Unexpected(L"Ожидается закрывающая фигурная скобка }.");
        } else {
            if (!Eat(L"\\end")) Unexpected(L"Ожидается команда \\end для закрытия окружения.");
            const auto end = pos_;
            if (Environment() != env)
                throw Error{end, pos_ - end, L"Ожидается \\end{" + std::wstring(env) + L"}."};
        }
        return;
    }
    if (t == L"\\\\") return Put(out, L"\n", start);
    if (t == L"\\text") return Text(out);
    const auto name = t.front() == L'\\' ? t.substr(1) : L""sv;
    const int row = OperatorRow(name);
    if (t != L"_" && t != L"^" && name != L"frac" && name != L"sqrt" && name != L"left" && row < 0) {
        if (t.front() != L'\\') {
            if (L"#%&~"sv.find(t.front()) != source_.npos)
                throw Error{start, t.size(), L"Специальный символ LaTeX. Укажите его командой."};
            return Put(out, t, start);
        }
        if (const auto c = Symbol(name)) return Put(out, {&c, 1}, start);
        if (Function(name)) return Put(out, name, start, Style::Function);
        if (name == L"limits" || name == L"nolimits")
            throw Error{start, t.size(), L"Положение пределов задаётся сразу после оператора."};
        throw Error{start, t.size(), L"Неизвестная команда LaTeX " + std::wstring(t.substr(0, 40))};
    }
    if (++depth > Formula::maxDepth)
        throw Error{start, t.size(), depthError()};
    const size_t open = out.text.size();
    out.Token(0); // Resolve the template once all its arguments are known.
    if (t == L"_" || t == L"^") {
        out.text[open] = t == L"_" ? Formula::sub : Formula::sup;
        Atom(out, depth, degree, true);
    } else if (name == L"frac") {
        out.text[open] = Tpl::fraction;
        Atom(out, depth, degree, true);
        out.Token(Formula::separator);
        Atom(out, depth, degree, true);
    } else if (name == L"sqrt") {
        const bool indexed = Eat(L"[");
        Field index;
        if (indexed) {
            Sequence(index, depth, true);
            if (!Eat(L"]")) Unexpected(L"Ожидается ] после степени корня.");
        }
        out.text[open] = indexed ? Tpl::radical : Tpl::root;
        Atom(out, depth, degree, true);
        if (indexed) out.Append(index);
    } else if (name == L"left") {
        const auto left = Fence();
        Sequence(out, depth);
        if (!Eat(L"\\right")) Unexpected(L"Для \\left требуется парная команда \\right.");
        const auto right = Fence();
        const auto i = Tpl::left.find(left);
        for (size_t j = i; j < Tpl::left.size(); j = Tpl::left.find(left, j + 1)) {
            if (Tpl::right[j] == right) {
                out.text[open] = static_cast<wchar_t>(j < 24 ? Tpl::fence + j : Tpl::halfFence + j - 24);
                break;
            }
        }
        if (!out.text[open]) throw Error{start, pos_ - start, L"Такой пары скобок нет в палитре."};
    } else {
        Operator(out, row, depth, degree);
    }
    fields_ += Tpl::Reserved(out.text[open]) ? Tpl::Fields(out.text[open]) : 1;
    if (fields_ > Formula::maxLength) throw Error{start, t.size(), L"В формуле больше 1024 полей."};
    out.Token(Formula::close);
}

std::wstring_view Parser::Environment()
{
    if (!Eat(L"{")) Unexpected(L"Ожидается название окружения в фигурных скобках.");
    const auto start = pos_;
    while (pos_ < source_.size() && Letter(source_[pos_])) ++pos_;
    const auto name = source_.substr(start, pos_ - start);
    if (name.empty() || !Eat(L"}")) Unexpected(L"Ожидается название окружения и скобка }.");
    return name;
}

void Parser::Matrix(Field& out, int depth)
{
    const auto open = out.text.size();
    out.Token(Tpl::matrix);
    MatrixSpec spec;
    spec.rows = spec.cols = 0;
    do {
        int width = 0;
        do {
            if (++fields_ > Formula::maxLength) Unexpected(L"В формуле больше 1024 полей.");
            if (spec.rows || width) out.Token(Formula::separator);
            Sequence(out, depth, false, Mode::MatrixCell);
            ++width;
        } while (Eat(L"&"));
        if (!spec.rows) spec.cols = width;
        if (width != spec.cols) Unexpected(L"Во всех строках матрицы должно быть одинаковое число ячеек.");
        ++spec.rows;
    } while (Eat(L"\\\\") && Peek() != L"\\end");
    out.marks[open].matrix = spec;
    out.Token(Formula::close);
}

void Parser::Text(Field& out)
{
    if (!Eat(L"{")) Unexpected(L"Ожидается { после \\text.");
    for (;;) {
        auto t = Peek(false);
        const size_t start = pos_;
        pos_ += t.size();
        if (t.empty()) Unexpected(L"Ожидается } после текста.");
        if (t == L"}") return;
        if (t == L"{") throw Error{start, 1, L"Для скобки в тексте введите \\{."};
        if (t == L"\\textbackslash" || t == L"\\textasciicircum" || t == L"\\textasciitilde") {
            if (source_.substr(pos_).starts_with(L"{}")) pos_ += 2;
            t = t == L"\\textbackslash" ? L"\\"sv : t == L"\\textasciicircum" ? L"^"sv : L"~"sv;
        } else if (t.front() == L'\\') {
            if (t.size() != 2 || L"{}$#%&_ "sv.find(t[1]) == source_.npos)
                throw Error{start, t.size(), L"Команда не поддерживается внутри \\text."};
            t.remove_prefix(1);
        } else if (t == L"\r" || t == L"\n" || t == L"\t") {
            if (t == L"\r" && source_.substr(pos_).starts_with(L"\n")) ++pos_;
            t = L" ";
        }
        Put(out, t, start, Style::Text);
    }
}

wchar_t Parser::Fence()
{
    const auto t = Peek();
    const auto c = t == L"\\|" ? L'‖' : Delimiter(t.starts_with(L'\\') ? t.substr(1) : t);
    if (!c) Unexpected(L"Ожидается скобка или точка для пустой стороны.");
    pos_ += t.size();
    return c;
}

void Parser::Operator(Field& out, int row, int depth, bool degree)
{
    const auto open = out.text.size() - 1;
    const bool side = Eat(L"\\limits") ? false : Eat(L"\\nolimits") ? true : row >= 1 && row <= 9;
    Field lower, upper;
    bool low = false, high = false;
    while (Peek() == L"_" || Peek() == L"^") {
        const bool up = source_[pos_] == L'^';
        if (up && row >= 5 && row <= 9) Unexpected(L"У контурного интеграла нет верхнего предела.");
        auto& seen = up ? high : low;
        if (seen) Unexpected(L"Предел указан дважды.");
        seen = true;
        ++pos_;
        Atom(up ? upper : lower, depth, degree, true);
    }
    const int variant = !low && !high ? 0 : (side ? 3 : 1) + (high ? 1 : 0);
    out.text[open] = static_cast<wchar_t>(Tpl::op + row * 5 + variant);
    if (Peek() == L"{") Atom(out, depth, degree);
    else Sequence(out, depth, degree, Mode::Term);
    if (low || high) out.Append(lower);
    if (high) out.Append(upper);
}
}

Import Parse(std::wstring_view source, const Profile& profile)
{
    try {
        auto out = Parser(source).Run();
        return {{std::move(out.text), std::move(out.marks), profile}, {}};
    } catch (const Error& error) {
        return {{}, error};
    }
}
}
