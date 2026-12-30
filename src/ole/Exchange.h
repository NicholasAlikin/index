#pragma once
#include "core/Mtef.h"
#include <afxwin.h>

struct IStorage;
namespace Exchange {
bool ReadObject(HGLOBAL block, Mtef::Import& result, bool indexOnly = false);
bool ReadNative(IStorage* storage, Mtef::Import& result);
int Convert(bool toIndex, bool batch, int halfPoints = 0);
}
