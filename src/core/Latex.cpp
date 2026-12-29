#include "Latex.h"
#include "LatexSymbols.h"
#include <algorithm>
#include <iterator>

namespace Latex {
namespace {
using namespace std::literals;
struct SymbolName { wchar_t value; std::wstring_view name; };

// The first spelling of a character is its export form. Plain Unicode
// remains available for letters without standard TeX control sequences.
constexpr SymbolName symbols[] = {
    {L'α', L"alpha"}, {L'β', L"beta"}, {L'γ', L"gamma"}, {L'δ', L"delta"},
    {L'ϵ', L"epsilon"}, {L'ε', L"varepsilon"}, {L'ζ', L"zeta"}, {L'η', L"eta"},
    {L'θ', L"theta"}, {L'ϑ', L"vartheta"}, {L'ι', L"iota"}, {L'κ', L"kappa"},
    {L'λ', L"lambda"}, {L'μ', L"mu"}, {L'ν', L"nu"}, {L'ξ', L"xi"},
    {L'π', L"pi"}, {L'ϖ', L"varpi"}, {L'ρ', L"rho"}, {L'ϱ', L"varrho"},
    {L'σ', L"sigma"}, {L'ς', L"varsigma"}, {L'τ', L"tau"}, {L'υ', L"upsilon"},
    {L'ϕ', L"phi"}, {L'φ', L"varphi"}, {L'χ', L"chi"}, {L'ψ', L"psi"}, {L'ω', L"omega"},
    {L'Γ', L"Gamma"}, {L'Δ', L"Delta"}, {L'Θ', L"Theta"}, {L'Λ', L"Lambda"},
    {L'Ξ', L"Xi"}, {L'Π', L"Pi"}, {L'Σ', L"Sigma"}, {L'Υ', L"Upsilon"},
    {L'Φ', L"Phi"}, {L'Ψ', L"Psi"}, {L'Ω', L"Omega"},
    {L'∂', L"partial"}, {L'∞', L"infty"}, {L'∇', L"nabla"}, {L'ℓ', L"ell"}, {L'ℏ', L"hbar"},
    {L'±', L"pm"}, {L'∓', L"mp"}, {L'×', L"times"}, {L'÷', L"div"}, {L'⋅', L"cdot"},
    {L'∗', L"ast"}, {L'∘', L"circ"}, {L'⊕', L"oplus"}, {L'⊗', L"otimes"},
    {L'≤', L"leq"}, {L'≥', L"geq"}, {L'≠', L"neq"}, {L'≈', L"approx"}, {L'≡', L"equiv"},
    {L'⩽', L"leqslant"}, {L'⩾', L"geqslant"},
    {L'≪', L"ll"}, {L'≫', L"gg"}, {L'∼', L"sim"}, {L'≃', L"simeq"}, {L'∝', L"propto"},
    {L'∈', L"in"}, {L'∉', L"notin"}, {L'⊂', L"subset"}, {L'⊆', L"subseteq"},
    {L'∪', L"cup"}, {L'∩', L"cap"}, {L'∅', L"emptyset"}, {L'∀', L"forall"}, {L'∃', L"exists"},
    {L'→', L"to"}, {L'←', L"leftarrow"}, {L'↔', L"leftrightarrow"}, {L'⇒', L"Rightarrow"},
    {L'⇐', L"Leftarrow"}, {L'⇔', L"Leftrightarrow"}, {L'…', L"ldots"}, {L'⋯', L"cdots"},
    {L' ', L" "}, {L'\u2009', L","}, {L'\u2004', L";"}, {L'\u2005', L":"}, {L'\u2003', L"quad"},
    {L'\\', L"backslash"}, {L'_', L"_"}, {L'%', L"%"}, {L'#', L"#"}, {L'$', L"$"}, {L'&', L"&"},
    {L'^', L"textasciicircum"}, {L'~', L"textasciitilde"},
    {L'{', L"{"}, {L'}', L"}"}, {L'⟨', L"langle"}, {L'⟩', L"rangle"}, {L'‖', L"Vert"},
    {L'⌊', L"lfloor"}, {L'⌋', L"rfloor"}, {L'⌈', L"lceil"}, {L'⌉', L"rceil"},
    {L'⟦', L"llbracket"}, {L'⟧', L"rrbracket"},
};
constexpr SymbolName aliases[] = {
    {L'≤', L"le"}, {L'≥', L"ge"}, {L'≠', L"ne"}, {L'→', L"rightarrow"}, {L'…', L"dots"},
    {L'{', L"lbrace"}, {L'}', L"rbrace"}, {L'[', L"lbrack"}, {L']', L"rbrack"},
    {L'|', L"vert"}, {L'|', L"lvert"}, {L'|', L"rvert"}, {L'‖', L"lVert"}, {L'‖', L"rVert"},
    {L'‖', L"|"}, {L'\u2009', L"thinspace"}, {L'\u2004', L"thickspace"},
    {L'ο', L"omicron"}, {L'Α', L"Alpha"}, {L'Β', L"Beta"}, {L'Ε', L"Epsilon"},
    {L'Ζ', L"Zeta"}, {L'Η', L"Eta"}, {L'Ι', L"Iota"}, {L'Κ', L"Kappa"}, {L'Μ', L"Mu"},
    {L'Ν', L"Nu"}, {L'Ο', L"Omicron"}, {L'Ρ', L"Rho"}, {L'Τ', L"Tau"}, {L'Χ', L"Chi"},
};
constexpr std::wstring_view operators[] = {
    L"sum", L"int", L"", L"iint", L"iiint", L"oint", L"", L"", L"", L"",
    L"prod", L"coprod", L"bigcup", L"bigcap", L"bigvee", L"bigwedge", L"bigoplus", L"bigotimes"
};
static_assert(std::size(operators) == Tpl::operators.size());

std::wstring_view functionPrefix(std::wstring_view word)
{
    constexpr std::wstring_view names[] = {
        L"sin", L"cos", L"tan", L"cot", L"sec", L"csc", L"arcsin", L"arccos", L"arctan",
        L"sinh", L"cosh", L"tanh", L"coth", L"ln", L"lg", L"log", L"exp", L"lim", L"min", L"max",
        L"det", L"dim", L"gcd", L"sup", L"inf", L"arg", L"ker", L"deg", L"Pr"
    };
    std::wstring_view best;
    for (const auto name : names)
        if (name.size() > best.size() && word.starts_with(name)) best = name;
    return best;
}

std::wstring mathChar(wchar_t c)
{
    if (c == Formula::alignPoint) return L"";
    if (c == L'\t') return L"\\qquad";
    if (c == L'\n') return L"\\\\";
    for (auto [value, name] : symbols)
        if (value == c) return L"\\" + std::wstring(name);
    return std::wstring(1, c);
}

std::wstring fence(wchar_t c)
{
    return c == L' ' ? L"." : mathChar(c);
}

std::wstring textChar(wchar_t c)
{
    switch (c) {
    case L'\\': return L"\\textbackslash{}";
    case L'^': return L"\\textasciicircum{}";
    case L'~': return L"\\textasciitilde{}";
    default:
        if (L"{}$#%&_"sv.find(c) != std::wstring_view::npos) return std::wstring{L'\\', c};
        return std::wstring(1, c);
    }
}

// Separate a control word from a following letter without adding a space
// to the formula. User-entered spaces are exported as explicit commands.
void append(std::wstring& out, std::wstring_view part)
{
    if (!part.empty() && Letter(part.front()) && !out.empty() && Letter(out.back())) out += L' ';
    out += part;
}

class Writer {
    const FormulaData& data_;
    size_t pos_ = 0;
    Error error_;
    bool formatting_ = false;

    std::wstring group(bool matrixCell = false)
    {
        auto body = field(matrixCell);
        if (pos_ < data_.text.size()) ++pos_; // separator or close
        return body;
    }

    std::wstring matrix(const MatrixSpec& spec)
    {
        MatrixSpec plain;
        plain.rows = spec.rows;
        plain.cols = spec.cols;
        if (spec != plain) formatting_ = true;
        std::wstring out = L"\\begin{matrix}";
        for (int r = 0; r < spec.rows; ++r) {
            if (r) out += L" \\\\ ";
            for (int c = 0; c < spec.cols; ++c) {
                if (c) out += L" & ";
                const auto cell = group(true);
                if (!error_.message.empty()) return {};
                out += cell.empty() ? L"{}" : cell;
            }
        }
        return out + L"\\end{matrix}";
    }

    std::wstring structure(wchar_t code)
    {
        const auto start = pos_++;
        if (code == Tpl::matrix) return matrix(*data_.marks[start].matrix);
        if (code == Formula::sub || code == Formula::sup)
            return (code == Formula::sub ? L"_{" : L"^{") + group() + L"}";
        if (const int index = Tpl::FenceIndex(code); index >= 0) {
            auto out = L"\\left" + fence(Tpl::left[index]);
            append(out, group());
            return out + L"\\right" + fence(Tpl::right[index]);
        }
        if (code == Tpl::fraction) {
            const auto num = group();
            return L"\\frac{" + num + L"}{" + group() + L"}";
        }
        if (code == Tpl::root) return L"\\sqrt{" + group() + L"}";
        if (code == Tpl::radical) {
            const auto body = group();
            auto degree = group();
            if (degree.find(L']') != degree.npos) degree = L"{" + degree + L"}";
            return L"\\sqrt[" + degree + L"]{" + body + L"}";
        }
        if (Tpl::Operator(code)) {
            const auto name = operators[(code - Tpl::op) / 5];
            if (!name.empty()) {
                std::wstring out = L"\\" + std::wstring(name);
                const auto body = group();
                if (Tpl::Fields(code) > 1) {
                    out += (code - Tpl::op) % 5 >= 3 ? L"\\nolimits" : L"\\limits";
                    out += L"_{" + group() + L"}";
                    if (Tpl::Fields(code) == 3) out += L"^{" + group() + L"}";
                }
                // The braces delimit the editable operator body, even if it is empty.
                return out + L"{" + body + L"}";
            }
        }
        error_ = {start, 1, L"Этот шаблон пока нельзя скопировать как LaTeX."};
        return {};
    }

    std::wstring field(bool matrixCell = false)
    {
        const auto& text = data_.text;
        std::wstring result;
        int scripts = 0;
        bool multiline = false;
        while (pos_ < text.size() && error_.message.empty()) {
            const auto c = text[pos_];
            if (c == Formula::separator || c == Formula::close) break;
            if (c == L'\n') multiline = true;
            if (c == Formula::sub || c == Formula::sup) {
                if (scripts & c) {
                    result += L"{}";
                    scripts = 0;
                }
                scripts |= c;
            } else scripts = 0;
            if (Formula::Opens(c)) {
                result += structure(c);
            } else if (data_.marks[pos_].style == Style::Text) {
                result += L"\\text{";
                while (pos_ < text.size() && data_.marks[pos_].style == Style::Text)
                    result += textChar(text[pos_++]);
                result += L'}';
            } else if (Letter(c)) {
                const auto style = data_.marks[pos_].style;
                const auto start = pos_++;
                while (pos_ < text.size() && Letter(text[pos_]) && data_.marks[pos_].style == style)
                    ++pos_;
                auto word = std::wstring_view(text).substr(start, pos_ - start);
                if (style == Style::Function) {
                    // Adjacent commands such as \sin\cos share a single mark run.
                    while (!word.empty()) {
                        const auto name = functionPrefix(word);
                        if (name.empty()) { formatting_ = true; break; }
                        result += L'\\';
                        result += name;
                        word.remove_prefix(name.size());
                    }
                } else if (style == Style::Math && Function(word)) result += L'\\';
                append(result, word);
            } else {
                if (data_.marks[pos_].style == Style::Function) formatting_ = true;
                result += mathChar(text[pos_++]);
            }
        }
        // A bare \\ in a matrix would start another row instead of staying
        // in the current cell. gathered keeps its line breaks local.
        if (matrixCell && multiline) return L"\\begin{gathered}" + result + L"\\end{gathered}";
        return result;
    }

public:
    explicit Writer(const FormulaData& data) : data_(data) {}

    Export run()
    {
        if (!data_.Valid())
            return {{}, {0, 0, L"Повреждена структура формулы."}};
        auto text = field();
        if (!error_.message.empty()) return {{}, std::move(error_)};
        const bool formatting = std::any_of(data_.marks.begin(), data_.marks.end(), [](const Mark& mark) {
            return mark.size != SizeKind::Auto ||
                   (mark.style != Style::Math && mark.style != Style::Text && mark.style != Style::Function);
        });
        return {std::move(text), {}, formatting || formatting_};
    }
};
}

wchar_t Symbol(std::wstring_view name)
{
    for (auto [value, command] : symbols) if (command == name) return value;
    for (auto [value, command] : aliases) if (command == name) return value;
    return 0;
}

wchar_t Delimiter(std::wstring_view name)
{
    if (name == L".") return L' ';
    if (name == L"<") return L'⟨';
    if (name == L">") return L'⟩';
    const auto c = name.size() == 1 ? name.front() : Symbol(name);
    return L"()[]{}|‖⟨⟩⌊⌋⌈⌉⟦⟧"sv.find(c) != std::wstring_view::npos ? c : 0;
}

int OperatorRow(std::wstring_view name)
{
    if (!name.empty())
        for (int i = 0; i < int(std::size(operators)); ++i)
            if (operators[i] == name) return i;
    return -1;
}

bool Function(std::wstring_view name)
{
    return !name.empty() && functionPrefix(name) == name;
}

Export Write(const FormulaData& data)
{
    return Writer(data).run();
}
}
