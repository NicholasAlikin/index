#pragma once

#include <string_view>

namespace Latex {
inline bool Letter(wchar_t c)
{
    return (c >= L'a' && c <= L'z') || (c >= L'A' && c <= L'Z');
}

// Control sequences without the leading backslash. Unknown symbols return
// zero, unknown operators return -1. Rows correspond to Tpl::operators.
wchar_t Symbol(std::wstring_view name);
wchar_t Delimiter(std::wstring_view name);
int OperatorRow(std::wstring_view name);
bool Function(std::wstring_view name);
}
