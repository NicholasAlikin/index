#pragma once
#include "layout/Metrics.h"

std::optional<MathTable> ReadMathTable(std::span<const uint8_t> bytes, unsigned glyphCount);
