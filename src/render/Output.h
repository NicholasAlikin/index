#pragma once
#include "layout/FormulaLayout.h"
#include <windows.h>

namespace Render {
FormulaLayout Layout(const FormulaData&);
RECT PixelRect(Box box, ViewTransform view);
struct CaretRects { RECT stem, underline; };
CaretRects PixelCaret(const FormulaLayout& layout, const Formula& formula, ViewTransform view, UINT dpi);
CaretRects DropCaret(const FormulaLayout& layout, int position, ViewTransform view, UINT dpi);
void DrawScreen(HDC dc, RECT clip, const FormulaLayout& layout, ViewTransform view,
                const Formula* editing = nullptr, const CaretRects* caret = nullptr);
bool DrawCurves(HDC dc, const FormulaLayout& layout, ViewTransform view);
SIZE Extent(const FormulaLayout&);
bool DrawWmf(HDC target, const FormulaLayout&);
HENHMETAFILE EnhancedPreview(const FormulaLayout&);
#ifdef INDEX_RENDER_TEST
void FailNextPaint(HRESULT failure);
#endif
}
