#pragma once
#include "core/Formula.h"

namespace Palette {
inline constexpr wchar_t pairScript = 6;
inline constexpr int paletteCount = 20;
// UI commands only. In the document the opening token is always Tpl::matrix.
inline constexpr wchar_t matrixFirst = 11, matrixRow = matrixFirst + 9,
                         matrixColumn = matrixRow + 1, matrixNew = matrixRow + 2;
constexpr bool MatrixCell(wchar_t code) { return code >= matrixFirst && code <= matrixNew; }
MatrixSpec MatrixPreset(wchar_t code);
struct Group
{
    const wchar_t* name;
    const wchar_t* label;
    int columns;
    std::wstring cells;
};

extern const Group groups[];
bool Insert(Formula& f, wchar_t code);
std::wstring Name(wchar_t code);
std::wstring Hint(int group, int cell);
}
