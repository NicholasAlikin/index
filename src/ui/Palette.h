#pragma once
#include "FormulaEdit.h"
#include "PaletteData.h"

inline constexpr UINT paletteId = 1100;

class PaletteButton final : public CButton
{
  public:
    bool CreateGroup(CWnd* view, int index, UINT id);
    void DrawItem(LPDRAWITEMSTRUCT item) override;

  private:
    int group_ = 0;
};

class PalettePopup final : public CWnd
{
  public:
    void Open(int group, CWnd& button, FormulaEdit& edit, Formula& model, CStatic& hint);
    bool Key(UINT key);
    void Hide();

  protected:
    afx_msg void OnPaint();
    afx_msg void OnMouseMove(UINT, CPoint point);
    afx_msg void OnLButtonDown(UINT, CPoint point);
    afx_msg void OnRButtonDown(UINT, CPoint) { Hide(); }
    afx_msg void OnCaptureChanged(CWnd*);
    DECLARE_MESSAGE_MAP()
  private:
    CRect Cell(int index) const;
    int Hit(CPoint point) const;
    void Choose(int index);
    void Highlight(int cell);
    int group_ = 0, hot_ = -1, cell_ = 0;
    CStatic* hint_ = nullptr;
    FormulaEdit* edit_ = nullptr;
    Formula* model_ = nullptr;
};
