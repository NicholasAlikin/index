#pragma once
#include "Formula.h"

// One slot map for both directions. MTEF has explicit null lines for
// absent fields. The index model only stores the editable fields.
namespace Mtef::Detail {
using namespace Tpl;
struct Template {
    int selector = -1, variation = 0;
    std::wstring glyphs;
    std::vector<int> slots{0};
    Template(int id = -1, int bits = 0, std::wstring signs = {}, std::vector<int> order = {0})
        : selector(id), variation(bits), glyphs(std::move(signs)), slots(std::move(order)) {}
};

inline Template Describe(wchar_t c)
{
    if (const int f = FenceIndex(c); f >= 0) {
        const auto l = left[f], r = right[f];
        constexpr std::wstring_view pairs = L"⟨({[|‖⌊⌈⟦", mates = L"⟩)}]|‖⌋⌉⟧";
        // MathType draws each side of an absolute value with its own MTCode.
        if (l == L'|' && r == L'|') return {4,3,L"\uec07\uec08"};
        if (l == L'|' && r == L' ') return {4,1,L"\uec07"};
        if (l == L' ' && r == L'|') return {4,2,L"\uec08"};
        const auto i = l == L' ' ? mates.find(r) : pairs.find(l);
        if (i != pairs.npos && (r == L' ' || r == mates[i]))
            return {int(i), (l != L' ') + 2 * (r != L' '),
                    l == L' ' ? std::wstring{r} : r == L' ' ? std::wstring{l} : std::wstring{l,r}};
        constexpr std::wstring_view ends = L"()[]";
        if (ends.find(l) != ends.npos && ends.find(r) != ends.npos)
            return {9, int(ends.find(l) + 16 * ends.find(r)), {l,r}};
        if (l == L'⟨' && r == L'|') return {30,1,L"⟨|",{0,-1}};
        if (l == L'|' && r == L'⟩') return {30,2,L"|⟩",{-1,0}};
        return {};
    }
    if (c == braKet) return {30,3,L"⟨|⟩",{0,1}};
    if (c == root) return {10,0,{}, {0,-1}};
    if (c == radical) return {10,1,{}, {0,1}};
    if (c == fraction || c == smallFraction || c == slash || c == smallSlash || c == inlineSlash)
        return {11, c == fraction ? 0 : c == smallFraction ? 1 : c == slash ? 2 :
                    c == smallSlash ? 3 : 6, {}, {0,1}};
    if (c == Formula::sub || c == preSub) return {27,c == preSub,{}, {0,-1}};
    if (c == Formula::sup || c == preSup) return {28,c == preSup,{}, {-1,0}};
    if (c == preBoth) return {29,1,{}, {0,1}};
    if (Operator(c)) {
        const int row = (c - op) / 5, variant = (c - op) % 5;
        constexpr int selectors[] = {16,15,15,15,15,15,15,15,15,15,17,18,19,20,22,22,22,22};
        constexpr int integrals[] = {0,0x101,1,0x102,0x103,0x105,0x106,0x107,0x10d,0x109};
        int bits = row >= 1 && row <= 9 ? integrals[row] : 0;
        if (variant == 1 || variant == 2 || (!variant && selectors[row] != 15)) bits |= 0x40;
        if (Fields(c) >= 2) bits |= 0x10;
        if (Fields(c) == 3) bits |= 0x20;
        return {selectors[row],bits,{operators[row]}, {0, Fields(c) >= 2 ? 1 : -1, Fields(c) == 3 ? 2 : -1}};
    }
    if (Limits(c) || (c >= above && c <= both)) {
        const int variant = Limits(c) ? (c - postLimits) % 3 : c - above;
        return {23, (c >= postLimits && c < centeredLimits ? 0 : 64) |
                    (variant == 0 ? 32 : variant == 1 ? 16 : 48), {},
                {0, variant == 0 ? -1 : variant == 1 ? 1 : 2, variant == 1 ? -1 : 1}};
    }
    if (c == under || c == under+10) return {12,c != under};
    if (c == accent || c == accent+21) return {13,c != accent};
    if (c >= wideAccent && c < extraAccent) return {32+c-wideAccent};
    if (c >= frame && c < postLimits) {
        constexpr int bits[] = {18,30,10,12,20,6};
        return {37,bits[c-frame]};
    }
    if (c >= strike && c < strike+4) {
        constexpr int bits[] = {1,6,2,4};
        return {36,bits[c-strike]};
    }
    if (c == division || c == quotient) return {26,c == quotient,{}, {0,c == quotient ? 1 : -1}};
    if (Brace(c)) return {24+(c-brace)/2,1-(c-brace)%2,{braces[c-brace]}, {0,1}};
    if ((c > accent && c <= accent+3) || (c > under && c <= under+3)) {
        const int direction = c - (c > under ? under : accent);
        return {31,(c > under ? 4 : 0) + (direction == 1 ? 2 : direction == 2 ? 1 : 3)};
    }
    if (c == accent+19 || c == accent+20) return {31,c == accent+19 ? 9 : 10};
    if (c == under+8 || c == under+9) return {31,c == under+9 ? 13 : 14};
    return {};
}

// EMBELL codes attach to a single character rather than an arbitrary slot.
inline constexpr wchar_t embellishments[] = {
    0,0, accent+8,accent+9,accent+10,accent+11,accent+12,extraAccent+1,accent+7,accent+6,
    negation,accent+1,accent+2,accent+3,accent+20,accent+19,strike,accent,accent+13,
    accent+4,accent+18,strike+1,strike+2,strike+3,extraAccent+11,under+5,under+6,
    under+7,under+12,under,under+13,under+14,under+15,under+1,under+2,under+3,under+8,under+9
};
inline constexpr Style styles[] = {Style::Math, Style::Text, Style::Function, Style::Variable,
    Style::Greek, Style::UpperGreek, Style::Symbol, Style::Vector, Style::Number,
    Style::User1, Style::User2, Style::Extra, Style::Text};
}
