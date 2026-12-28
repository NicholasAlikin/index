#pragma once

#include <afxwin.h>
#include "core/Formula.h"

bool ShowMatrixDialog(CWnd* parent, Formula& formula, MatrixSpec spec, bool editing);
void ShowMatrixHelp(CWnd* parent);
