#include "PaletteData.h"
#include "StyleDialog.h"
#include <iterator>

namespace Palette {
using namespace Tpl;
namespace {
std::wstring range(wchar_t start, size_t count)
{
    std::wstring s;
    while (count--)
        s += start++;
    return s;
}

std::wstring largeOperators(int start, int count)
{
    return range(static_cast<wchar_t>(op + 5 * start), 5 * count);
}

std::wstring integrals()
{
    std::wstring s;
    // MathType orders the oriented contours anticlockwise, then clockwise.
    // Keep the original INDX codes of both directions.
    constexpr int rows[] = {1, 2, 3, 4, 5, 6, 7, 9, 8};
    for (const int i : rows)
    {
        const auto code = static_cast<wchar_t>(op + 5 * i);
        s += code;
        const int fields = i == 1 ? 2 : 1;
        s += static_cast<wchar_t>(code + fields);
        s += static_cast<wchar_t>(code + fields + 2);
    }
    // Only ordinary double and triple integrals have extra upper limits.
    for (const int i : rows)
    {
        if (i != 3 && i != 4) continue;
        s += L'\0';
        s += static_cast<wchar_t>(op + 5 * i + 2);
        s += static_cast<wchar_t>(op + 5 * i + 4);
    }
    return s;
}

}

const Group groups[] = {
    {L"Отношения", L"⩽ ≠ ≈", 4, L"⩽⩾≪≫≺≻⊲⊳∼≈≃≅≠≡≜≙≐∝"},
    // Leave room for MathType's alignment and modifier removal commands.
    {L"Пробелы и многоточия", L"a b ⋱", 3, {0, 0x200b, 0x200a, 0x2009, 0x2004, 0x2003,
                                        L'…', L'⋯', L'⋮', L'⋰', L'⋱', 0x2005}},
    {L"Диакритические знаки",
     L"ẋ x̂ ẍ",
     5,
     {0,          accent + 11, accent + 12, accent + 13,      extraAccent + 1,
      negation,   strike,      strike + 1,  strike + 2,       strike + 3,
      accent + 8, accent + 9,  accent + 10, extraAccent + 11, 0,
      under + 5,  under + 6,   under + 7,   under + 12,       0,
      accent,     accent + 7,  accent + 4,  accent + 18,      accent + 6,
      under,      under + 13,  under + 14,  under + 15,       0,
      accent + 1, accent + 2,  accent + 3,  accent + 20,      accent + 19,
      under + 1,  under + 2,   under + 3,   under + 8,        under + 9,
      strike + 4, accent + 22, under + 11,  under + 4}},
    {L"Операторы", L"± • ⊗", 4, L"±∓×∗÷⊕⊗⊙⋅∙•∘⟨⟩⟦⟧−+·⊖⊘⊞⊟⊠⊡⊎⊓⊔∖∸∤∣∔"},
    {L"Стрелки", L"→ ⇔ ↓", 6, L"↔→←↕↑↓⇔⇒⇐⇕⇑⇓⤢↗↙⤡↘↖⇄⥂⥄⇌\uf084\uf085↦↵⟶⟵⟷⟹⟸⟺⇋↪↩↣↢↠↞↝↭↺↻⇆⇀↽⇁↼"},
    {L"Логика и кванторы", L"∴ ∇ ∃", 2, L"∴∵∋∃∀¬∧∨∄⊻⊼⊽⊢⊣⊤⊥⊨⊩"},
    {L"Множества", L"∉ ∩ ⊂", 2, L"∈∉∪∩⋃⋂⊂⊃⊆⊇⊄∅∋∌⊅⊈⊉⊊⊋∖"},
    {L"Разные символы", L"∂ ∞ ℓ", 5, L"∂℘ℑℜℵℝℤℂℚℕ∞ℏƛℓ†∆∇Ω℧◊∑∏∐∫°∠∡∢⊥∥△□▭▱○√ℙÅℇℯ′″‴‡§¶‰♠♣♥♦≮≯≰≱≢≉≇≈"},
    {L"Греческие строчные", L"λ ω θ", 4, L"αβχδεϕφγηικλμνοπϖθϑρσςτυωξψζϱϵ"},
    {L"Греческие прописные", L"Λ Ω Θ", 4, L"ΑΒΧΔΕΦΓΗΙΚΛΜΝΟΠΘΡΣΤϒΩΞΨΖΥ"},
    {L"Скобки", L"(▫) [▫]", 4, {fence,      fence + 1,  fence + 2,     fence + 3,     fence + 4,     fence + 5,
                                fence + 6,  fence + 7,  fence + 9,     fence + 8,     fence + 18,    fence + 19,
                                fence + 20, fence + 21, fence + 22,    fence + 23,    fence + 12,    fence + 13,
                                fence + 14, fence + 15, fence + 10,    fence + 11,    halfFence,     halfFence + 1,
                                fence + 16, fence + 17, halfFence + 2, halfFence + 3, halfFence + 4, halfFence + 5,
                                braKet,     0,          brace,         brace + 1,     brace + 2,     brace + 3}},
    {L"Дроби и корни",
     L"½ √▫",
     2,
     {fraction, smallFraction, slash, smallSlash, inlineSlash, stack, root, radical, division, quotient}},
    {L"Индексы и пределы",
     L"x² xᵢ",
     3,
     {Formula::sup, Formula::sub, pairScript, preSup, preSub, preBoth, above, below, both, postLimits,
      postLimits + 1, postLimits + 2, centeredLimits, centeredLimits + 1, centeredLimits + 2}},
    {L"Суммы", L"∑ ∑", 3, largeOperators(0, 1)},
    {L"Интегралы", L"∫ ∮", 3, integrals()},
    {L"Над и под выражением", L"ā →", 4, {wideAccent,  wideAccent + 1, wideAccent + 2, wideAccent + 3, accent,
                                          accent + 21, under,          under + 10,     accent + 1,     accent + 2,
                                          accent + 20, accent + 3,     under + 1,      under + 2,      under + 8,
                                          under + 3,   strike,         strike + 1,     strike + 2,     strike + 3,
                                          accent + 19, under + 9}},
    {L"Стрелки с подписями", L"⟶ ⇌", 3, range(arrow, 9) + range(pairedArrow, 18) + range(arrow + 9, 9)},
    {L"Большие операторы", L"∏ ⋃", 5,
     largeOperators(10, 2) + largeOperators(13, 1) + largeOperators(12, 1) +
         largeOperators(14, int(operators.size()) - 14)},
    {L"Матрицы", L"▫▫ ▦", 3, range(matrixFirst, 12)},
    {L"Рамки и линии", L"⌊▫ □", 2, {frame + 2, frame + 3, frame, frame + 4, frame + 1, frame + 5}}};
static_assert(std::size(groups) == paletteCount);

MatrixSpec MatrixPreset(wchar_t code)
{
    const int cell = code - matrixFirst;
    const int size = 2 + cell / 3;
    MatrixSpec spec;
    spec.rows = cell % 3 == 0 ? 1 : size;
    spec.cols = cell % 3 == 1 ? 1 : size;
    return spec;
}

bool Insert(Formula& f, wchar_t code)
{
    if (!code) return false;
    if (MatrixCell(code)) return code < matrixRow && f.InsertMatrix(MatrixPreset(code));
    if (code == pairScript) return f.Script(Formula::sub, true);
    if (code == Formula::sup || code == Formula::sub) return f.Script(code);
    if (IsFence(code)) return f.Wrap(code, NewFenceAlignment());
    if (Reserved(code)) return f.Wrap(code);
    return f.Insert({&code, 1});
}

}
