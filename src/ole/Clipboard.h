#pragma once
#include <afxole.h>
#include "core/Formula.h"
#include "core/Mtef.h"

CLIPFORMAT FragmentFormat();
CLIPFORMAT MathTypeFormat();
void CacheMathType(COleDataSource& source, const Mtef::Bytes& bytes);
bool CanPasteFormula();
bool ReadMathType(Mtef::Import& result);
void CacheFragment(COleDataSource& source, const FormulaData& data, const std::wstring& latex);
bool ReadFragment(HGLOBAL block, FormulaData& data);
