#pragma once

#include <afxwin.h>
#include <afxole.h>
#include "core/Formula.h"

class FormulaDoc final : public COleServerDoc {
    DECLARE_DYNCREATE(FormulaDoc)
public:
    Formula& Draft() { return draft_; }
    const FormulaData& Saved() const { return saved_; }
    bool Copy(FormulaData data, const std::wstring& latex = {});
    void Serialize(CArchive& archive) override;
    BOOL OnNewDocument() override;
    BOOL SaveModified() override;
    void TrackTagPopup();
    void OnCloseDocument() override;

protected:
    COleServerItem* OnGetEmbeddedItem() override;
    afx_msg void SaveToWord();
    afx_msg void SaveAsFile();
    afx_msg void OpenFileWindow();
    afx_msg void Cancel();
    afx_msg void UpdateFileCommand(CCmdUI* ui);
    afx_msg void CopyObject();
    afx_msg void Help();
    DECLARE_MESSAGE_MAP()

private:
    bool Commit();
    void WriteFileCopy(bool choose);
    CString filePath_;
    Formula draft_;
    FormulaData saved_;
    HWND tagPopup_ = nullptr;
    bool busy_ = false;
};
