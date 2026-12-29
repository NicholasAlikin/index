#pragma once
#include "FormulaEdit.h"

FenceAlign NewFenceAlignment();
void DefineFenceAlignment(FormulaEdit& edit, Formula& formula);
void DefineProfile(FormulaEdit& edit, Formula& formula, bool sizes);
void OtherStyle(FormulaEdit& edit, Formula& formula, bool size);
void SelectKeyboard(bool text);
