#pragma once
#include <string_view>

// Stable INDX 1 ids. Keep palette order independent of the stored code.
namespace Tpl
{
constexpr wchar_t first = 0xe100, end = 0xe200;
constexpr wchar_t fence = first, fraction = first + 24, slash = fraction + 1, root = fraction + 2,
                  radical = fraction + 3, stack = fraction + 4, smallFraction = fraction + 5,
                  smallSlash = first + 30, inlineSlash = first + 31, above = first + 32, below = above + 1,
                  both = above + 2, division = first + 35, quotient = first + 36, preSup = first + 37,
                  preSub = first + 38, preBoth = first + 39, accent = first + 40, under = first + 64,
                  arrow = first + 80, frame = first + 100, postLimits = first + 106, centeredLimits = first + 109,
                  op = first + 112, halfFence = first + 202, braKet = first + 208, brace = first + 209,
                  pairedArrow = first + 213, strike = first + 231, wideAccent = first + 236,
                  extraAccent = first + 240, negation = first + 252, matrix = first + 253;
inline constexpr std::wstring_view left = L"([{⟨|‖⌊⌈([{ ( [ | |⟨[]]⟦⟨ ‖ ⟦ ";
inline constexpr std::wstring_view right = L")]}⟩|‖⌋⌉]) } ) ] |⟩|[][⟧ ⟩ ‖ ⟧";
inline constexpr std::wstring_view accents = L"¯→←↔⌢⏞^˜˙¨…′″‴˚ˇ´ˋ˘↼⇀=∴∵";
inline constexpr std::wstring_view unders = L"_→←↔⏟˙¨…⇀↼=∴\u20dc˜⏜⏝";
inline constexpr std::wstring_view arrows = L"→←↔⇒⇐⇔";
inline constexpr std::wstring_view braces = L"⏞⏟⎴⎵";
inline constexpr std::wstring_view extras = L"⁗‵˘¯˜^ˇ⌢˙¨…\u20dc";
inline constexpr std::wstring_view operators = L"∑∫∫∬∭∮∯∰∲∳∏∐⋃⋂⋁⋀⨁⨂";
constexpr bool Reserved(wchar_t c)
{
    return c >= first && c < end;
}
constexpr int FenceIndex(wchar_t c)
{
    if (c >= fence && c < fraction) return c - fence;
    if (c >= halfFence && c < braKet) return 24 + c - halfFence;
    return -1;
}
constexpr bool IsFence(wchar_t c) { return FenceIndex(c) >= 0 || c == braKet; }
constexpr bool Operator(wchar_t c)
{
    if (c < op || c >= halfFence) return false;
    // ∮ ∯ ∰ ∲ ∳ only take a contour below or at the lower right.
    const int row = (c - op) / 5, variant = (c - op) % 5;
    return row < 5 || row > 9 || variant == 0 || variant == 1 || variant == 3;
}
constexpr bool Limits(wchar_t c)
{
    return c >= postLimits && c < op;
}
constexpr bool Arrows(wchar_t c)
{
    return (c >= arrow && c < arrow + int(arrows.size()) * 3) || (c >= pairedArrow && c < strike);
}
constexpr bool Brace(wchar_t c)
{
    return c >= brace && c < pairedArrow;
}
// Fixed-arity templates. Matrix dimensions belong to the opening mark.
constexpr int Fields(wchar_t c)
{
    if (Operator(c))
    {
        const int shape = (c - op) % 5;
        return shape == 0 ? 1 : (shape == 1 || shape == 3 ? 2 : 3);
    }
    if (Arrows(c)) return (c - (c >= pairedArrow ? pairedArrow : arrow)) % 3 == 2 ? 2 : 1;
    if (Limits(c)) return (c - postLimits) % 3 == 2 ? 3 : 2;
    if (c == both) return 3;
    if (c == above || c == below || c == radical || c == fraction || c == slash || c == stack ||
        c == smallFraction || c == smallSlash || c == inlineSlash || c == quotient || c == preBoth ||
        c == braKet || Brace(c))
        return 2;
    return FenceIndex(c) >= 0 || c == root || c == division || c == preSup || c == preSub || c == negation ||
           (c >= accent && c < accent + int(accents.size())) || (c >= under && c < under + int(unders.size())) ||
           (c >= frame && c < frame + 6) || (c >= strike && c < extraAccent + int(extras.size()));
}
constexpr bool Small(wchar_t c, int slot)
{
    return c == 1 || c == 2 || c == smallFraction || c == smallSlash || Arrows(c) ||
           (c >= preSup && c <= preBoth) ||
           (slot && (c == radical || Operator(c) || Limits(c) || (c >= above && c <= both) || Brace(c)));
}
static_assert(left.size() == right.size() && left.size() == 30);
static_assert(under + unders.size() <= arrow && extraAccent + extras.size() <= negation && matrix < end);
static_assert(op + 5 * operators.size() == halfFence);
} // namespace Tpl
