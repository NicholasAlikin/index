#pragma once

#include <afxwin.h>
#include "render/Output.h"

class FormulaEdit final : public CWnd {
public:
    bool Create(CWnd* parent, UINT id, Formula& formula);
    void SetScale(int dpiZoom);
    void Refresh(bool rebuild = true);
    void Insert(std::wstring_view text);
    void Script(wchar_t kind, bool both = false);
    void Edit(UINT id);
    void Place(CPoint point, bool extend);

protected:
    afx_msg void OnPaint();
    afx_msg LRESULT OnPrintClient(WPARAM dc, LPARAM);
    afx_msg void OnSetFocus(CWnd* oldWindow);
    afx_msg void OnKillFocus(CWnd* newWindow);
    afx_msg void OnTimer(UINT_PTR id);
    afx_msg void OnKeyDown(UINT key, UINT repeat, UINT flags);
    afx_msg void OnChar(UINT ch, UINT repeat, UINT flags);
    afx_msg void OnLButtonDown(UINT flags, CPoint point);
    afx_msg void OnLButtonDblClk(UINT flags, CPoint point);
    afx_msg void OnLButtonUp(UINT flags, CPoint point);
    afx_msg void OnMouseMove(UINT flags, CPoint point);
    afx_msg void OnCaptureChanged(CWnd* window);
    afx_msg void OnContextMenu(CWnd*, CPoint point);
    DECLARE_MESSAGE_MAP()

private:
    void Paint(CDC& dc, CRect area);
    void ResetBlink(bool visible);
    int DropTarget(CPoint point) const;
    enum class Drag { None, Pressed, Moving } drag_ = Drag::None;
    CPoint press_{};
    int drop_ = -1;
    void Paste();
    Formula* formula_ = nullptr;  // owned by FormulaDoc
    FormulaLayout layout_;
    Render::CaretRects caret_{};
    bool caretVisible_ = false;
    CPoint origin_{0, 0};
    ViewTransform View() const { return {scale_, {double(origin_.x), double(origin_.y)}}; }
    int em_ = 0;
    double scale_ = 0;
    wchar_t high_ = 0;
};
