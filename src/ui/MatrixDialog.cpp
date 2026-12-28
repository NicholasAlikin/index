#include "MatrixDialog.h"
#include "res/resource.h"
#include "res/MatrixIds.h"
#include <algorithm>

namespace {
// The same boundaries position the cells, draw the rules and handle clicks.
struct Axis {
    int start, length, first, count, gap;
    int Position(int i) const { return start + MulDiv(i - first, length, count); }
    int Nearest(int p) const {
        return first + (std::clamp)(MulDiv(p - start, count, length), 0, count);
    }
};

class MatrixGrid final : public CStatic {
public:
    explicit MatrixGrid(MatrixSpec& spec) : spec_(spec), saved_(spec) {}

    void Resize(int rows, int cols)
    {
        // Typing "12" temporarily leaves just "1". Keep the old lines until
        // the user actually changes one, even if they are temporarily hidden.
        spec_ = saved_;
        spec_.Resize(rows, cols);
        SetRange(SB_HORZ, cols);
        SetRange(SB_VERT, rows);
        SelectVisible();
    }

    void Clear()
    {
        std::fill(spec_.rowLines.begin(), spec_.rowLines.end(), MatrixLine::None);
        std::fill(spec_.colLines.begin(), spec_.colLines.end(), MatrixLine::None);
        saved_ = spec_;
        Invalidate(FALSE);
    }

private:
    MatrixSpec& spec_;
    MatrixSpec saved_;
    static constexpr int page = 12;
    bool vertical_ = true;
    int index_ = 0;

    int Px(int units) const { return MulDiv(units, ::GetDpiForWindow(m_hWnd), 96); }

    void SetRange(int bar, int n)
    {
        SCROLLINFO info{sizeof(info), SIF_RANGE | SIF_PAGE, 0, n - 1, page};
        SetScrollInfo(bar, &info);
    }

    Axis Scale(bool vertical) const
    {
        CRect r;
        GetClientRect(r);
        const int border = Px(4);
        const int length = (std::max)(1, (vertical ? r.Width() : r.Height()) - 2 * border);
        const int total = vertical ? spec_.cols : spec_.rows;
        const int count = (std::min)(page, total);
        const int first = (std::clamp)(GetScrollPos(vertical ? SB_HORZ : SB_VERT), 0, total - count);
        const int gap = (std::min)(Px(4), length / (3 * count));
        return {border, length, first, count, gap};
    }

    void SelectVisible()
    {
        const auto axis = Scale(vertical_);
        index_ = (std::clamp)(index_, axis.first, axis.first + axis.count);
        Invalidate(FALSE);
    }

    void Scroll(int bar, UINT code, int pos)
    {
        int next = GetScrollPos(bar);
        switch (code) {
        case SB_LINEUP: --next; break;
        case SB_LINEDOWN: ++next; break;
        case SB_PAGEUP: next -= page; break;
        case SB_PAGEDOWN: next += page; break;
        case SB_THUMBTRACK: case SB_THUMBPOSITION: next = pos; break;
        default: return;
        }
        SetScrollPos(bar, next);
        SelectVisible();
    }

    void OnHScroll(UINT code, UINT pos, CScrollBar*) { Scroll(SB_HORZ, code, pos); }
    void OnVScroll(UINT code, UINT pos, CScrollBar*) { Scroll(SB_VERT, code, pos); }

    void DrawItem(LPDRAWITEMSTRUCT item) override
    {
        auto& dc = *CDC::FromHandle(item->hDC);
        dc.FillSolidRect(&item->rcItem, ::GetSysColor(COLOR_WINDOW));
        const auto x = Scale(true), y = Scale(false);
        for (int r = y.first; r < y.first + y.count; ++r) {
            for (int c = x.first; c < x.first + x.count; ++c) {
                CRect cell(x.Position(c), y.Position(r), x.Position(c + 1), y.Position(r + 1));
                cell.DeflateRect(x.gap, y.gap);
                dc.FillSolidRect(cell, ::GetSysColor(COLOR_GRAYTEXT));
            }
        }
        const int thickness = Px(1);
        auto rules = [&](bool vertical, const Axis& axis, const Axis& cross, const auto& lines) {
            for (int i = axis.first; i <= axis.first + axis.count; ++i) {
                const int p = axis.Position(i) - thickness / 2;
                const auto rect = [&](int start, int end) {
                    return vertical ? CRect(p, start, p + thickness, end) : CRect(start, p, end, p + thickness);
                };
                const int begin = cross.start, end = begin + cross.length + 1;
                if (vertical == vertical_ && i == index_ && GetFocus() == this) {
                    for (int edge : {begin, end}) {
                        auto handle = rect(edge - Px(1), edge + Px(1));
                        handle.InflateRect(Px(1), Px(1));
                        dc.FillSolidRect(handle, ::GetSysColor(COLOR_HIGHLIGHT));
                    }
                }
                if (lines.empty() || lines[i] == MatrixLine::None) continue;
                const int dash = lines[i] == MatrixLine::Solid ? end - begin :
                                 lines[i] == MatrixLine::Dashed ? Px(5) : thickness;
                for (int j = begin; j < end; j += dash + Px(2))
                    dc.FillSolidRect(rect(j, (std::min)(j + dash, end)), ::GetSysColor(COLOR_WINDOWTEXT));
            }
        };
        rules(true, x, y, spec_.colLines);
        rules(false, y, x, spec_.rowLines);
    }

    void Cycle()
    {
        auto& rule = (vertical_ ? spec_.colLines : spec_.rowLines)[index_];
        rule = rule == MatrixLine::Dotted ? MatrixLine::None : MatrixLine(int(rule) + 1);
        saved_ = spec_;
        Invalidate(FALSE);
    }

    bool Hit(CPoint point, bool& vertical, int& index) const
    {
        const auto x = Scale(true), y = Scale(false);
        const int c = x.Nearest(point.x), r = y.Nearest(point.y);
        const int dx = abs(point.x - x.Position(c)), dy = abs(point.y - y.Position(r));
        if (dx > x.gap && dy > y.gap) return false;
        vertical = dx <= x.gap && (dy > y.gap || dx <= dy);
        index = vertical ? c : r;
        return true;
    }

    BOOL OnSetCursor(CWnd* wnd, UINT hit, UINT msg)
    {
        CPoint point;
        ::GetCursorPos(&point);
        ScreenToClient(&point);
        bool vertical;
        int index;
        if (hit != HTCLIENT || !Hit(point, vertical, index)) return CStatic::OnSetCursor(wnd, hit, msg);
        ::SetCursor(::LoadCursor(nullptr, IDC_HAND));
        return TRUE;
    }

    void OnLButtonDown(UINT, CPoint point)
    {
        if (!Hit(point, vertical_, index_)) return;
        SetFocus();
        Cycle();
    }
    void OnLButtonDblClk(UINT flags, CPoint point) { OnLButtonDown(flags, point); }

    UINT OnGetDlgCode() { return DLGC_WANTARROWS | DLGC_WANTCHARS; }
    void OnSetFocus(CWnd*) { Invalidate(FALSE); }
    void OnKillFocus(CWnd*) { Invalidate(FALSE); }

    void OnKeyDown(UINT key, UINT, UINT)
    {
        if (key == VK_SPACE) return Cycle();
        if (key < VK_LEFT || key > VK_DOWN) return;
        const bool vertical = key == VK_LEFT || key == VK_RIGHT;
        const auto axis = Scale(vertical);
        if (vertical_ != vertical) index_ = axis.first;
        else index_ += key == VK_LEFT || key == VK_UP ? -1 : 1;
        vertical_ = vertical;
        if (index_ < axis.first || index_ > axis.first + axis.count)
            SetScrollPos(vertical ? SB_HORZ : SB_VERT, index_ < axis.first ? index_ : index_ - page);
        SelectVisible();
    }

    DECLARE_MESSAGE_MAP()
};

BEGIN_MESSAGE_MAP(MatrixGrid, CStatic)
    ON_WM_HSCROLL()
    ON_WM_VSCROLL()
    ON_WM_LBUTTONDOWN()
    ON_WM_LBUTTONDBLCLK()
    ON_WM_SETCURSOR()
    ON_WM_GETDLGCODE()
    ON_WM_SETFOCUS()
    ON_WM_KILLFOCUS()
    ON_WM_KEYDOWN()
END_MESSAGE_MAP()

class MatrixDialog final : public CDialog {
public:
    MatrixDialog(CWnd* parent, const Formula& draft, MatrixSpec& spec, bool editing)
        : CDialog(IDD_MATRIX, parent), draft_(draft), spec_(spec), editing_(editing), grid_(spec) {}

private:
    const Formula& draft_;
    MatrixSpec& spec_;
    bool editing_;
    MatrixGrid grid_;
    CString note_;

    BOOL OnInitDialog() override
    {
        CDialog::OnInitDialog();
        SetDlgItemInt(IDC_MATRIX_ROWS, spec_.rows);
        SetDlgItemInt(IDC_MATRIX_COLS, spec_.cols);
        CheckDlgButton(IDC_MATRIX_EQUAL_ROWS, spec_.equalRows);
        CheckDlgButton(IDC_MATRIX_EQUAL_COLS, spec_.equalCols);
        CheckRadioButton(IDC_MATRIX_LEFT, IDC_MATRIX_DECIMAL, IDC_MATRIX_LEFT + int(spec_.horizontal));
        CheckRadioButton(IDC_MATRIX_TOP, IDC_MATRIX_BOTTOM, IDC_MATRIX_TOP + int(spec_.vertical));
        GetDlgItemText(IDC_MATRIX_NOTE, note_);
        grid_.SubclassDlgItem(IDC_MATRIX_GRID, this);
        UpdateDimensions();
        auto* input = GetDlgItem(!editing_ && spec_.rows == 1 ? IDC_MATRIX_COLS : IDC_MATRIX_ROWS);
        input->SetFocus();
        input->SendMessage(EM_SETSEL, 0, -1);
        return FALSE;
    }

    BOOL PreTranslateMessage(MSG* msg) override
    {
        if (msg->message == WM_KEYDOWN) {
            if (msg->wParam == VK_F1) {
                Help();
                return TRUE;
            }
            if (msg->wParam == 'A' && ::GetKeyState(VK_CONTROL) < 0 &&
                (msg->hwnd == GetDlgItem(IDC_MATRIX_ROWS)->m_hWnd || msg->hwnd == GetDlgItem(IDC_MATRIX_COLS)->m_hWnd)) {
                ::SendMessage(msg->hwnd, EM_SETSEL, 0, -1);
                return TRUE;
            }
        }
        return CDialog::PreTranslateMessage(msg);
    }

    int Dimension(int id) const
    {
        CString text;
        GetDlgItemText(id, text);
        int n = 0;
        for (int i = 0; i < text.GetLength(); ++i) {
            if (text[i] < L'0' || text[i] > L'9') return 0;
            n = n * 10 + text[i] - L'0';
            if (n > Formula::maxLength) return 0;
        }
        return n;
    }

    void UpdateDimensions()
    {
        if (!grid_.m_hWnd) return;
        const int rows = Dimension(IDC_MATRIX_ROWS), cols = Dimension(IDC_MATRIX_COLS);
        const bool valid = rows && cols && rows * cols <= Formula::maxLength;
        if (valid) grid_.Resize(rows, cols);
        CString message = note_;
        if (!valid)
            message.Format(L"Введите целые числа от 1 до %d. Всего в матрице может быть до %d ячеек.",
                           Formula::maxLength, Formula::maxLength);
        SetDlgItemText(IDC_MATRIX_NOTE, message);
        GetDlgItem(IDOK)->EnableWindow(valid);
        GetDlgItem(IDC_MATRIX_CLEAR)->EnableWindow(valid);
        grid_.ShowWindow(valid ? SW_SHOWNA : SW_HIDE);
    }

    void ClearLines() { grid_.Clear(); }
    void Help() { ShowMatrixHelp(this); }

    void OnOK() override
    {
        if (!GetDlgItem(IDOK)->IsWindowEnabled()) return;
        spec_.equalRows = IsDlgButtonChecked(IDC_MATRIX_EQUAL_ROWS) == BST_CHECKED;
        spec_.equalCols = IsDlgButtonChecked(IDC_MATRIX_EQUAL_COLS) == BST_CHECKED;
        spec_.horizontal = MatrixSpec::Horizontal(GetCheckedRadioButton(IDC_MATRIX_LEFT, IDC_MATRIX_DECIMAL) - IDC_MATRIX_LEFT);
        spec_.vertical = MatrixSpec::Vertical(GetCheckedRadioButton(IDC_MATRIX_TOP, IDC_MATRIX_BOTTOM) - IDC_MATRIX_TOP);
        if (editing_ && draft_.MatrixWouldLoseData(spec_) &&
            MessageBox(L"В удаляемых ячейках есть данные. Уменьшить матрицу и удалить эти данные?",
                       L"Матрица", MB_YESNO | MB_DEFBUTTON2 | MB_ICONWARNING) != IDYES)
            return;
        EndDialog(IDOK);
    }
    DECLARE_MESSAGE_MAP()
};

BEGIN_MESSAGE_MAP(MatrixDialog, CDialog)
    ON_EN_CHANGE(IDC_MATRIX_ROWS, &MatrixDialog::UpdateDimensions)
    ON_EN_CHANGE(IDC_MATRIX_COLS, &MatrixDialog::UpdateDimensions)
    ON_BN_CLICKED(IDC_MATRIX_CLEAR, &MatrixDialog::ClearLines)
    ON_BN_CLICKED(IDC_MATRIX_HELP, &MatrixDialog::Help)
END_MESSAGE_MAP()
}

bool ShowMatrixDialog(CWnd* parent, Formula& formula, MatrixSpec spec, bool editing)
{
    // Closing a modal dialog can return focus to the old layout. Apply only
    // after DoModal returns, immediately before the caller rebuilds that layout.
    while (MatrixDialog(parent, formula, spec, editing).DoModal() == IDOK) {
        if (editing ? formula.ChangeMatrix(spec) : formula.InsertMatrix(spec)) return true;
        parent->MessageBox(L"Формула превысит ограничение по числу полей или глубине вложения. "
                           L"Уменьшите матрицу или выберите другое место в формуле.",
                           L"Матрица", MB_ICONWARNING);
    }
    return false;
}

void ShowMatrixHelp(CWnd* parent)
{
    CDialog(IDD_MATRIX_HELP, parent).DoModal();
}
