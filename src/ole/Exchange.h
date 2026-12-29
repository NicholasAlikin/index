#pragma once
#include "core/Mtef.h"

struct IStorage;
namespace Exchange {
bool ReadNative(IStorage* storage, Mtef::Import& result);
int Convert(bool toIndex, bool batch);
}
