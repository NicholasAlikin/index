#include "Editor.h"
#include "StyleDialog.h"
#include "core/Latex.h"
#include "ole/FormulaDoc.h"
#include "res/resource.h"
#include <algorithm>

namespace {
class LatexDialog final : public CDialog {
public:
    LatexDialog(CWnd& parent, const Formula& draft) : CDialog(IDD_LATEX, &parent), draft_(draft) {}
    const FormulaData& Fragment() const { return preview_.Data(); }

private:
    const Formula& draft_;
    Formula preview_;
    FormulaLayout layout_;
    Latex::Error error_;
    CEdit source_;
    CFont font_;

    BOOL OnInitDialog() override
    {
        CDialog::OnInitDialog();
        source_.SubclassDlgItem(IDC_LATEX_SOURCE, this);
        // Keep one extra unit so a truncated paste cannot become valid input.
        source_.SetLimitText(UINT(Latex::maxSource + 1));
        if (font_.CreatePointFont(110, L"Consolas")) source_.SetFont(&font_);
        SetDlgItemText(IDOK, draft_.Selected() ? L"Заменить   Ctrl+Enter" : L"Вставить   Ctrl+Enter");
        UpdatePreview();
        source_.SetFocus();
        return FALSE;
    }

    BOOL PreTranslateMessage(MSG* msg) override
    {
        if (msg->hwnd == source_.m_hWnd && msg->message == WM_KEYDOWN && ::GetKeyState(VK_CONTROL) < 0) {
            if (msg->wParam == VK_RETURN) {
                OnOK();
                return TRUE;
            }
            if (msg->wParam == 'A') {
                source_.SetSel(0, -1);
                return TRUE;
            }
        }
        return CDialog::PreTranslateMessage(msg);
    }

    void UpdatePreview()
    {
        CString input;
        source_.GetWindowText(input);
        const std::wstring_view text(input.GetString(), input.GetLength());
        layout_ = {};
        auto result = Latex::Parse(text, draft_.Data().profile);
        error_ = std::move(result.error);
        CString status;
        if (!error_.message.empty()) {
            const auto prefix = text.substr(0, error_.offset);
            const auto line = 1 + std::count(prefix.begin(), prefix.end(), L'\n');
            const auto column = prefix.substr(prefix.rfind(L'\n') + 1).size() + 1;
            status.Format(L"Строка %d, столбец %d. %s", int(line), int(column), error_.message.c_str());
        } else if (result.data.text.empty()) {
            status = L"Введите формулу или вставьте код из буфера обмена, например  \\frac{x+1}{\\sqrt{a}}";
        } else {
            const auto [start, end] = draft_.Selection();
            auto next = draft_.Text();
            next.replace(start, end - start, result.data.text);
            if (!Formula::Valid(next, true)) {
                status = L"После вставки формула превысит ограничение по длине, числу полей или глубине вложения.";
            } else {
                const auto mode = NewFenceAlignment();
                for (size_t i = 0; i < result.data.text.size(); ++i)
                    if (Tpl::IsFence(result.data.text[i])) result.data.marks[i].fenceAlign = mode;
                preview_.LoadData(std::move(result.data));
                try {
                    layout_ = Render::Layout(preview_.Data());
                    status = draft_.Selected() ? L"Фрагмент заменит выделение." : L"Фрагмент появится в позиции каретки.";
                } catch (const std::exception&) {
                    status = L"Не удалось отобразить фрагмент. Проверьте ввод.";
                }
            }
        }
        GetDlgItem(IDOK)->EnableWindow(!layout_.Stops().empty());
        GetDlgItem(IDC_LATEX_ERROR)->ShowWindow(error_.message.empty() ? SW_HIDE : SW_SHOWNA);
        SetDlgItemText(IDC_LATEX_STATUS, status);
        GetDlgItem(IDC_PREVIEW)->Invalidate(FALSE);
    }

    void LocateError()
    {
        source_.SetFocus();
        source_.SetSel(int(error_.offset), int(error_.offset + error_.length));
        source_.SendMessage(EM_SCROLLCARET);
    }

    void OnOK() override
    {
        if (!error_.message.empty()) return LocateError();
        if (!layout_.Stops().empty()) EndDialog(IDOK);
    }

    void OnDrawItem(int id, LPDRAWITEMSTRUCT item)
    {
        if (id != IDC_PREVIEW) return CDialog::OnDrawItem(id, item);
        const CRect r(item->rcItem);
        CDC::FromHandle(item->hDC)->FillSolidRect(r, ::GetSysColor(COLOR_WINDOW));
        if (layout_.Stops().empty()) return;
        const double dpi = ::GetDpiForWindow(m_hWnd);
        const auto size = layout_.Size();
        const auto scale = (std::min)({dpi / 36, (r.Width() - dpi / 8) / (std::max)(1., size.Width()),
                                        (r.Height() - dpi / 8) / (std::max)(1., size.Height())});
        const Point origin{r.left + (r.Width() - size.Width() * scale) / 2,
                           r.top + (r.Height() - size.Height() * scale) / 2};
        Render::DrawScreen(item->hDC, r, layout_, {scale, origin}, &preview_);
    }
    DECLARE_MESSAGE_MAP()
};

BEGIN_MESSAGE_MAP(LatexDialog, CDialog)
    ON_EN_CHANGE(IDC_LATEX_SOURCE, &LatexDialog::UpdatePreview)
    ON_BN_CLICKED(IDC_LATEX_ERROR, &LatexDialog::LocateError)
    ON_WM_DRAWITEM()
END_MESSAGE_MAP()
}

void EditorView::OnLatexInsert()
{
    auto& draft = static_cast<FormulaDoc*>(GetDocument())->Draft();
    // EndDialog can return focus to the editor before DoModal returns.
    // Keep the draft and its layout in sync throughout that focus change.
    LatexDialog dialog(*GetParentFrame(), draft);
    if (dialog.DoModal() == IDOK) {
        if (draft.Paste(dialog.Fragment())) edit_.Refresh();
        else MessageBox(L"Не удалось вставить фрагмент в эту формулу.", L"Вставить LaTeX", MB_ICONWARNING);
    }
    edit_.SetFocus();
}
