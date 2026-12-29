#pragma once
#include "Formula.h"
#include <cstdint>

// MathType Equation Format v5. This is the payload of "MathType EF".
// Only the Equation Native stream has an additional OLE header.
namespace Mtef {
using Bytes = std::vector<std::uint8_t>;
inline constexpr size_t maxBytes = 1024 * 1024;
struct Export {
    Bytes bytes;
    std::wstring error;
};
struct Import {
    FormulaData data;
    std::wstring error;
};
Export Write(const FormulaData& data);
Import Read(std::span<const std::uint8_t> bytes);
}
