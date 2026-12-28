#pragma once
#include <afxole.h>
#include "core/Formula.h"

CLIPFORMAT FragmentFormat();
void CacheFragment(COleDataSource& source, const FormulaData& data, const std::wstring& latex);
bool ReadFragment(HGLOBAL block, FormulaData& data);
