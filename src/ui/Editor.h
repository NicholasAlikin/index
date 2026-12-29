#pragma once

#include <afxwin.h>
#include "Palette.h"
#include "Shortcuts.h"

class EditorFrame : public CFrameWnd {
    DECLARE_DYNCREATE(EditorFrame)
public:
    void ActivateFrame(int show = -1) override;

protected:
    BOOL PreCreateWindow(CREATESTRUCT& cs) override;
    afx_msg void OnGetMinMaxInfo(MINMAXINFO* info);
    afx_msg LRESULT OnDpiChanged(WPARAM, LPARAM rect);
    DECLARE_MESSAGE_MAP()
};

class EditorView : public CView {
    DECLARE_DYNCREATE(EditorView)
public:
    void SyncFromDocument();

protected:
    void OnDraw(CDC* dc) override;
    void OnUpdate(CView*, LPARAM, CObject*) override;
    BOOL PreTranslateMessage(MSG* message) override;
    afx_msg int OnCreate(LPCREATESTRUCT cs);
    afx_msg void OnSize(UINT type, int width, int height);
    afx_msg void OnSetFocus(CWnd* oldWindow);
    afx_msg void OnLButtonDown(UINT flags, CPoint point);
    afx_msg void OnScript(UINT id);
    afx_msg void OnPalette(UINT id);
    afx_msg void OnMatrix(UINT id);
    afx_msg void OnUpdateMatrix(CCmdUI* ui);
    afx_msg void OnEdit(UINT id);
    afx_msg void OnLatexInsert();
    afx_msg void OnLatexCopy();
    afx_msg void OnUpdateEdit(CCmdUI* ui);
    afx_msg void OnZoom();
    afx_msg void OnZoomIn();
    afx_msg void OnZoomOut();
    afx_msg void OnFenceAlign(UINT id);
    afx_msg void OnAlign(UINT id);
    afx_msg void OnUpdateAlign(CCmdUI* ui);
    afx_msg void OnStyle(UINT id);
    afx_msg void OnSizeCommand(UINT id);
    afx_msg void OnUpdateFormat(CCmdUI* ui);
    afx_msg void OnDefineStyles();
    afx_msg void OnDefineSizes();
    afx_msg void UpdateStatus();
    afx_msg void CancelSequence();
    DECLARE_MESSAGE_MAP()

private:
    void Layout();
    int Px(int units) const { return MulDiv(units, dpi_, 96); }

    static constexpr int columns = 10;
    FormulaEdit edit_;
    PaletteButton symbols_[Palette::paletteCount];
    CStatic stylePane_, sizePane_, zoomPane_, hintPane_;
    PalettePopup popup_;
    Keys::Sequence sequence_;
    MatrixSpec lastMatrix_ = Palette::MatrixPreset(Palette::matrixNew);
    CFont uiFont_;
    int dpi_ = 96;
    int zoom_ = 200;
    int customZoom_ = 140;
};
