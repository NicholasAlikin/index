#pragma once

#include "Formula.h"

namespace Latex {
inline constexpr size_t maxSource = 65535;

// Offsets are UTF-16 units in the original source or the model, respectively.
// An empty message indicates success. A failure never returns a partial formula.
struct Error {
    size_t offset = 0, length = 0;
    std::wstring message;
};
struct Import {
    FormulaData data;
    Error error;
};
struct Export {
    std::wstring text;
    Error error;
    bool formatting = false;  // explicit formatting lost in plain LaTeX
};

Import Parse(std::wstring_view source, const Profile& profile = Profile::Factory());
Export Write(const FormulaData& data);
}
