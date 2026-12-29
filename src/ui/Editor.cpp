#include "Editor.h"
#include "core/Latex.h"
#include "ole/FormulaDoc.h"
#include "ole/Clipboard.h"
#include "StyleDialog.h"
#include "MatrixDialog.h"
#include "res/resource.h"

#include <algorithm>

namespace {
constexpr UINT editId = 1001, styleId = 1004, sizeId = 1005, hintId = 1006, zoomId = 1007;
using Palette::paletteCount;
constexpr Style menuStyles[] = {Style::Math, Style::Text, Style::Function, Style::Variable, Style::Greek,
                                Style::Vector, Style::User1, Style::User2, Style::Other};
constexpr Style singleStyles[] = {Style::Vector, Style::User1, Style::User2, Style::Greek};
constexpr int styleWidth = 164, sizeWidth = 190, zoomWidth = 114;
constexpr int toolbarHeight = 78, rulerHeight = 22, statusHeight = 25;
constexpr int minZoom = 25, maxZoom = 800;

class ZoomDialog final : public CDialog {
public:
    ZoomDialog(CWnd* parent, int current, int other)
        : CDialog(IDD_ZOOM, parent), zoom(current), custom(other) {}
    int zoom, custom;

private:
    static constexpr int presets[] = {800, 400, 200, 100};

    BOOL OnInitDialog() override
    {
        CDialog::OnInitDialog();
        int id = IDC_ZOOM_OTHER;
        for (int i = 0; i < std::size(presets); ++i)
            if (zoom == presets[i]) id = IDC_ZOOM_800 + i;
        if (id == IDC_ZOOM_OTHER) custom = zoom;
        CString value;
        value.Format(L"%d%%", custom);
        SetDlgItemText(IDC_ZOOM_VALUE, value);
        CheckRadioButton(IDC_ZOOM_800, IDC_ZOOM_OTHER, id);
        GetDlgItem(IDC_ZOOM_VALUE)->EnableWindow(id == IDC_ZOOM_OTHER);
        GetDlgItem(id)->SetFocus();
        return FALSE;
    }

    BOOL OnCommand(WPARAM w, LPARAM l) override
    {
        const int id = LOWORD(w);
        if (HIWORD(w) == BN_CLICKED && id >= IDC_ZOOM_800 && id <= IDC_ZOOM_OTHER) {
            auto* input = static_cast<CEdit*>(GetDlgItem(IDC_ZOOM_VALUE));
            input->EnableWindow(id == IDC_ZOOM_OTHER);
            if (id == IDC_ZOOM_OTHER) {
                input->SetFocus();
                input->SetSel(0, -1);
            }
            return TRUE;
        }
        return CDialog::OnCommand(w, l);
    }

    void OnOK() override
    {
        const int id = GetCheckedRadioButton(IDC_ZOOM_800, IDC_ZOOM_OTHER);
        if (id == IDC_ZOOM_OTHER) {
            CString text;
            GetDlgItemText(IDC_ZOOM_VALUE, text);
            text.Trim();
            if (text.Right(1) == L"%") text.Truncate(text.GetLength() - 1);
            text.TrimRight();
            const int percent = _wtoi(text);
            if (text.SpanIncluding(L"0123456789") != text || percent < minZoom || percent > maxZoom) {
                MessageBox(L"Введите масштаб от 25 до 800 %.", L"Масштаб", MB_ICONWARNING);
                auto* input = static_cast<CEdit*>(GetDlgItem(IDC_ZOOM_VALUE));
                input->SetFocus();
                input->SetSel(0, -1);
                return;
            }
            custom = zoom = percent;
        } else if (id >= IDC_ZOOM_800 && id <= IDC_ZOOM_100) {
            zoom = presets[id - IDC_ZOOM_800];
        } else return;
        CDialog::OnOK();
    }
};

void makeFont(CFont& font, const wchar_t* name, int height)
{
    font.DeleteObject();
    font.CreateFont(-height, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                    DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                    CLEARTYPE_QUALITY, DEFAULT_PITCH, name);
}
}

IMPLEMENT_DYNCREATE(EditorFrame, CFrameWnd)
IMPLEMENT_DYNCREATE(EditorView, CView)

BEGIN_MESSAGE_MAP(EditorFrame, CFrameWnd)
    ON_WM_GETMINMAXINFO()
    ON_MESSAGE(WM_DPICHANGED, &EditorFrame::OnDpiChanged)
END_MESSAGE_MAP()

BOOL EditorFrame::PreCreateWindow(CREATESTRUCT& cs)
{
    if (!CFrameWnd::PreCreateWindow(cs)) return FALSE;
    cs.dwExStyle &= ~static_cast<DWORD>(WS_EX_CLIENTEDGE);
    const int dpi = static_cast<int>(::GetDpiForSystem());
    cs.cx = MulDiv(880, dpi, 96);
    cs.cy = MulDiv(450, dpi, 96);
    CRect workArea;
    if (::SystemParametersInfo(SPI_GETWORKAREA, 0, &workArea, 0)) {
        cs.cx = (std::min)(cs.cx, workArea.Width());
        cs.cy = (std::min)(cs.cy, workArea.Height());
    }
    return TRUE;
}

void EditorFrame::OnGetMinMaxInfo(MINMAXINFO* info)
{
    CFrameWnd::OnGetMinMaxInfo(info);
    const int dpi = static_cast<int>(::GetDpiForWindow(m_hWnd));
    info->ptMinTrackSize = {MulDiv(720, dpi, 96), MulDiv(320, dpi, 96)};
}

LRESULT EditorFrame::OnDpiChanged(WPARAM, LPARAM rect)
{
    MoveWindow(reinterpret_cast<RECT*>(rect));
    return 0;
}

void EditorFrame::ActivateFrame(int show)
{
    // OLE can create a hidden frame before loading its document.
    if (show != SW_HIDE) {
        if (auto* view = DYNAMIC_DOWNCAST(EditorView, GetActiveView()))
            view->SyncFromDocument();
    }
    CFrameWnd::ActivateFrame(show);
    // A hidden STARTUPINFO (e.g. -server) can override the first ShowWindow.
    // At this point an EXE launch or an OLE verb explicitly requested the editor.
    if (show != SW_HIDE && !IsWindowVisible()) ShowWindow(SW_SHOWNORMAL);
}

BEGIN_MESSAGE_MAP(EditorView, CView)
    ON_WM_CREATE()
    ON_WM_SIZE()
    ON_WM_SETFOCUS()
    ON_WM_LBUTTONDOWN()
    ON_COMMAND_RANGE(ID_SCRIPT_UPPER, ID_SCRIPT_BOTH, &EditorView::OnScript)
    ON_COMMAND_RANGE(ID_MATRIX_ROW, ID_MATRIX_HELP, &EditorView::OnMatrix)
    ON_UPDATE_COMMAND_UI_RANGE(ID_MATRIX_CHANGE, ID_MATRIX_DELETE_COLUMN, &EditorView::OnUpdateMatrix)
    ON_CONTROL_RANGE(BN_CLICKED, paletteId, paletteId + paletteCount - 1, &EditorView::OnPalette)
    ON_COMMAND_RANGE(ID_EDIT_COPY, ID_EDIT_CUT, &EditorView::OnEdit)
    ON_COMMAND_RANGE(ID_EDIT_PASTE, ID_EDIT_PASTE, &EditorView::OnEdit)
    ON_COMMAND_RANGE(ID_EDIT_SELECT_ALL, ID_EDIT_UNDO, &EditorView::OnEdit)
    ON_UPDATE_COMMAND_UI_RANGE(ID_EDIT_COPY, ID_EDIT_CUT, &EditorView::OnUpdateEdit)
    ON_UPDATE_COMMAND_UI(ID_EDIT_PASTE, &EditorView::OnUpdateEdit)
    ON_COMMAND(ID_LATEX_INSERT, &EditorView::OnLatexInsert)
    ON_COMMAND(ID_LATEX_COPY, &EditorView::OnLatexCopy)
    ON_UPDATE_COMMAND_UI(ID_LATEX_COPY, &EditorView::OnUpdateEdit)
    ON_UPDATE_COMMAND_UI_RANGE(ID_EDIT_SELECT_ALL, ID_EDIT_UNDO, &EditorView::OnUpdateEdit)
    ON_COMMAND(ID_VIEW_ZOOM, &EditorView::OnZoom)
    ON_COMMAND(ID_VIEW_ZOOM_IN, &EditorView::OnZoomIn)
    ON_COMMAND(ID_VIEW_ZOOM_OUT, &EditorView::OnZoomOut)
    ON_COMMAND_RANGE(ID_FENCE_ALIGN, ID_FENCE_CYCLE, &EditorView::OnFenceAlign)
    ON_COMMAND_RANGE(ID_ALIGN_LEFT, ID_ALIGN_RIGHT, &EditorView::OnAlign)
    ON_UPDATE_COMMAND_UI_RANGE(ID_ALIGN_LEFT, ID_ALIGN_RIGHT, &EditorView::OnUpdateAlign)
    ON_COMMAND_RANGE(ID_STYLE_MATH, ID_STYLE_OTHER, &EditorView::OnStyle)
    ON_COMMAND_RANGE(ID_ONCE_VECTOR, ID_ONCE_GREEK, &EditorView::OnStyle)
    ON_COMMAND_RANGE(ID_SIZE_AUTO, ID_SIZE_SMALLER, &EditorView::OnSizeCommand)
    ON_UPDATE_COMMAND_UI_RANGE(ID_STYLE_MATH, ID_STYLE_OTHER, &EditorView::OnUpdateFormat)
    ON_UPDATE_COMMAND_UI_RANGE(ID_SIZE_AUTO, ID_SIZE_OTHER, &EditorView::OnUpdateFormat)
    ON_COMMAND(ID_STYLE_DEFINE, &EditorView::OnDefineStyles)
    ON_COMMAND(ID_SIZE_DEFINE, &EditorView::OnDefineSizes)
    ON_CONTROL(STN_DBLCLK, styleId, &EditorView::OnDefineStyles)
    ON_CONTROL(STN_DBLCLK, sizeId, &EditorView::OnDefineSizes)
    ON_CONTROL(STN_DBLCLK, zoomId, &EditorView::OnZoom)
    ON_CONTROL(EN_CHANGE, editId, &EditorView::UpdateStatus)
    ON_CONTROL(EN_KILLFOCUS, editId, &EditorView::CancelSequence)
END_MESSAGE_MAP()

int EditorView::OnCreate(LPCREATESTRUCT cs)
{
    if (CView::OnCreate(cs) == -1) return -1;
    ModifyStyle(0, WS_CLIPCHILDREN);
    const CRect empty(0, 0, 0, 0);
    constexpr DWORD child = WS_CHILD | WS_VISIBLE;
    if (!edit_.Create(this, editId, static_cast<FormulaDoc*>(GetDocument())->Draft())) return -1;
    constexpr DWORD pane = child | WS_CLIPSIBLINGS | SS_NOTIFY | SS_CENTERIMAGE | SS_SUNKEN | SS_ENDELLIPSIS | SS_NOPREFIX;
    if (!stylePane_.Create(L"", pane, empty, this, styleId) ||
        !sizePane_.Create(L"", pane, empty, this, sizeId) ||
        !zoomPane_.Create(L"", pane, empty, this, zoomId) ||
        !hintPane_.Create(L"", WS_CHILD | SS_CENTERIMAGE | SS_NOPREFIX | SS_ENDELLIPSIS,
                          empty, this, hintId)) return -1;
    for (int i = 0; i < paletteCount; ++i)
        if (!symbols_[i].CreateGroup(this, i, paletteId + i)) return -1;
    Layout();
    return 0;
}

void EditorView::SyncFromDocument()
{
    if (!GetDocument() || !edit_.GetSafeHwnd()) return;
    Layout();
    edit_.Refresh();
}

void EditorView::OnUpdate(CView*, LPARAM, CObject*)
{
    SyncFromDocument();
}

void EditorView::OnSetFocus(CWnd* oldWindow)
{
    CView::OnSetFocus(oldWindow);
    if (edit_.GetSafeHwnd()) edit_.SetFocus();
}

void EditorView::OnLButtonDown(UINT flags, CPoint point)
{
    CRect area;
    GetClientRect(area);
    if (point.y >= area.bottom - Px(statusHeight)) return;
    ClientToScreen(&point);
    edit_.ScreenToClient(&point);
    edit_.Place(point, (flags & MK_SHIFT) != 0);
}

void EditorView::OnEdit(UINT id)
{
    if (id == ID_EDIT_COPY || id == ID_EDIT_CUT) {
        auto* doc = static_cast<FormulaDoc*>(GetDocument());
        auto& model = doc->Draft();
        if (!model.Selected() && id == ID_EDIT_COPY) doc->Copy(model.Data());
        else if (model.Selected() && doc->Copy(model.Fragment()) && id == ID_EDIT_CUT) {
            model.Erase(false);
            edit_.Refresh();
        }
        return;
    }
    edit_.Edit(id);
}

void EditorView::OnLatexCopy()
{
    auto* doc = static_cast<FormulaDoc*>(GetDocument());
    const auto& formula = doc->Draft();
    if (!formula.Size()) return;
    auto data = formula.Selected() ? formula.Fragment() : formula.Data();
    const auto result = Latex::Write(data);
    if (!result.error.message.empty()) {
        auto message = result.error.message;
        if (result.error.length && result.error.offset < data.text.size()) {
            const auto name = Palette::Name(data.text[result.error.offset]);
            if (!name.empty()) message = L"Шаблон «" + name + L"» пока нельзя скопировать как LaTeX.";
        }
        message += L"\nВыделите поддерживаемую часть или скопируйте всю формулу как объект через Ctrl+Shift+C.";
        MessageBox(message.c_str(), L"Копировать как LaTeX", MB_ICONWARNING);
        return;
    }
    if (result.formatting &&
        MessageBox(L"В тексте LaTeX могут потеряться стили, шрифты, размеры или оформление матрицы. "
                   L"При обычной вставке в index оформление сохранится.\n\nСкопировать?",
                   L"Копировать как LaTeX", MB_OKCANCEL | MB_ICONWARNING) != IDOK) return;
    doc->Copy(std::move(data), result.text);
}

void EditorView::OnUpdateEdit(CCmdUI* ui)
{
    const auto& formula = static_cast<FormulaDoc*>(GetDocument())->Draft();
    switch (ui->m_nID) {
    case ID_EDIT_UNDO: ui->Enable(formula.CanUndo()); break;
    case ID_EDIT_PASTE: ui->Enable(CanPasteFormula()); break;
    case ID_EDIT_COPY:
    case ID_LATEX_COPY:
    case ID_EDIT_SELECT_ALL: ui->Enable(formula.Size() != 0); break;
    default: ui->Enable(formula.Selected()); break;
    }
}

void EditorView::OnScript(UINT id)
{
    edit_.SetFocus();
    edit_.Script(id == ID_SCRIPT_UPPER ? Formula::sup : Formula::sub, id == ID_SCRIPT_BOTH);
}

void EditorView::OnPalette(UINT id)
{
    CancelSequence();
    const auto i = id - paletteId;
    popup_.Open(i, symbols_[i], edit_, static_cast<FormulaDoc*>(GetDocument())->Draft(), hintPane_);
}

void EditorView::OnUpdateMatrix(CCmdUI* ui)
{
    const auto spec = static_cast<FormulaDoc*>(GetDocument())->Draft().CurrentMatrix();
    ui->Enable(spec && (ui->m_nID != ID_MATRIX_DELETE_ROW || spec->rows > 1) &&
                       (ui->m_nID != ID_MATRIX_DELETE_COLUMN || spec->cols > 1));
}

void EditorView::OnMatrix(UINT id)
{
    CancelSequence();
    auto& formula = static_cast<FormulaDoc*>(GetDocument())->Draft();
    if (id == ID_MATRIX_HELP) {
        ShowMatrixHelp(GetParentFrame());
    } else if (id <= ID_MATRIX_CHANGE) {
        const bool editing = id == ID_MATRIX_CHANGE;
        auto spec = editing ? formula.CurrentMatrix() : std::optional{lastMatrix_};
        if (!spec) {
            ::MessageBeep(MB_ICONWARNING);
            return;
        }
        if (id == ID_MATRIX_ROW) spec->Resize(1, spec->cols);
        if (id == ID_MATRIX_COLUMN) spec->Resize(spec->rows, 1);
        if (ShowMatrixDialog(GetParentFrame(), formula, *spec, editing))
            lastMatrix_ = *formula.CurrentMatrix();
    } else {
        constexpr MatrixAction actions[] = {MatrixAction::Above, MatrixAction::Below, MatrixAction::Left,
                                             MatrixAction::Right, MatrixAction::DeleteRow, MatrixAction::DeleteCol};
        if (!formula.EditMatrix(actions[id - ID_MATRIX_ABOVE])) ::MessageBeep(MB_ICONWARNING);
    }
    edit_.Refresh();
    edit_.SetFocus();
}

void EditorView::CancelSequence()
{
    if (!sequence_.Pending()) return;
    sequence_.Reset();
    Invalidate(FALSE);
}

void EditorView::UpdateStatus()
{
    CancelSequence();
    const auto& formula = static_cast<FormulaDoc*>(GetDocument())->Draft();
    const auto mark = formula.Current();
    CString style;
    style.Format(L"  Стиль: %s", StyleName(mark.style));
    if (formula.Pending() != Style::Math) style += L" ¹";
    stylePane_.SetWindowText(style);
    const auto kind = mark.size == SizeKind::Auto ? LevelSize(formula.Depth()) : mark.size;
    CString size;
    size.Format(L"  Размер: %s", SizeName(kind));
    if (kind != SizeKind::Mixed) {
        const auto points = formula.Data().profile.Points(mark, formula.Depth());
        size += L"  " + CString(Decimal(points).c_str()) + L" пт";
    }
    sizePane_.SetWindowText(size);
}

void EditorView::OnFenceAlign(UINT id)
{
    auto& formula = static_cast<FormulaDoc*>(GetDocument())->Draft();
    if (id == ID_FENCE_CYCLE) formula.AlignFences();
    else DefineFenceAlignment(edit_, formula);
    edit_.SetFocus();
    edit_.Refresh();
}

void EditorView::OnAlign(UINT id)
{
    auto& formula = static_cast<FormulaDoc*>(GetDocument())->Draft();
    formula.SetAlignment(static_cast<RowAlign>(id - ID_ALIGN_LEFT));
    edit_.SetFocus();
    edit_.Refresh();
}

void EditorView::OnUpdateAlign(CCmdUI* ui)
{
    const auto& formula = static_cast<FormulaDoc*>(GetDocument())->Draft();
    ui->SetCheck(ui->m_nID == ID_ALIGN_LEFT + static_cast<UINT>(formula.Alignment()));
}

void EditorView::OnStyle(UINT id)
{
    auto& formula = static_cast<FormulaDoc*>(GetDocument())->Draft();
    if (id >= ID_ONCE_VECTOR) formula.Once(singleStyles[id - ID_ONCE_VECTOR]);
    else {
        formula.Once(Style::Math);
        if (id == ID_STYLE_OTHER) OtherStyle(edit_, formula, false);
        else formula.SetStyle(menuStyles[id - ID_STYLE_MATH]);
        if (!formula.Selected()) SelectKeyboard(formula.TypingStyle() == Style::Text);
    }
    edit_.SetFocus();
    edit_.Refresh();
}

void EditorView::OnSizeCommand(UINT id)
{
    auto& formula = static_cast<FormulaDoc*>(GetDocument())->Draft();
    if (id == ID_SIZE_OTHER) OtherStyle(edit_, formula, true);
    else if (id == ID_SIZE_SMALLER || id == ID_SIZE_LARGER) formula.AdjustSize(id == ID_SIZE_LARGER ? 1 : -1);
    else formula.SetSize(static_cast<SizeKind>(id - ID_SIZE_AUTO));
    edit_.SetFocus();
    edit_.Refresh();
}

void EditorView::OnUpdateFormat(CCmdUI* ui)
{
    const auto mark = static_cast<FormulaDoc*>(GetDocument())->Draft().Current();
    if (ui->m_nID >= ID_SIZE_AUTO)
        ui->SetCheck(static_cast<SizeKind>(ui->m_nID - ID_SIZE_AUTO) == mark.size);
    else ui->SetCheck(menuStyles[ui->m_nID - ID_STYLE_MATH] == mark.style);
}

void EditorView::OnDefineStyles()
{
    DefineProfile(edit_, static_cast<FormulaDoc*>(GetDocument())->Draft(), false);
    edit_.SetFocus();
}

void EditorView::OnDefineSizes()
{
    DefineProfile(edit_, static_cast<FormulaDoc*>(GetDocument())->Draft(), true);
    edit_.SetFocus();
}

BOOL EditorView::PreTranslateMessage(MSG* message)
{
    if (message->hwnd != edit_.GetSafeHwnd() ||
        (message->message != WM_KEYDOWN && message->message != WM_SYSKEYDOWN))
        return CView::PreTranslateMessage(message);

    const auto key = static_cast<UINT>(message->wParam);
    if (key == VK_SHIFT || key == VK_CONTROL || key == VK_MENU) {
        if (sequence_.Pending()) return TRUE;
        return CView::PreTranslateMessage(message);
    }
    if (popup_.Key(key)) return TRUE;
    auto& formula = static_cast<FormulaDoc*>(GetDocument())->Draft();
    const int modifiers = (::GetKeyState(VK_CONTROL) < 0 ? Keys::ctrl : 0) |
                          (::GetKeyState(VK_SHIFT) < 0 ? Keys::shift : 0) |
                          (::GetKeyState(VK_MENU) < 0 ? Keys::alt : 0);
    // Match physical keys only for commands. Ordinary text (including the
    // letter after Ctrl+G) must go through TranslateMessage and WM_CHAR.
    if (sequence_.Pending() || (modifiers & Keys::ctrl) || (key == VK_SPACE && modifiers == Keys::shift)) {
        const auto scan = HIWORD(message->lParam) & 0x1ff;
        const auto pending = sequence_.Pending();
        wchar_t code{};
        UINT command{};
        const bool handled = sequence_.Press(Keys::PhysicalKey(key, scan, modifiers), code, command);
        if (pending != sequence_.Pending()) Invalidate(FALSE);
        if (handled) {
            if (command) OnCmdMsg(command, CN_COMMAND, nullptr, nullptr);
            else if (code) {
                const bool accent = (code >= Tpl::accent && code < Tpl::accent + Tpl::accents.size() &&
                    (code < Tpl::accent+11 || code > Tpl::accent+13)) ||
                    (code >= Tpl::under && code < Tpl::under + Tpl::unders.size()) ||
                    code == Tpl::extraAccent + 11 || (code >= Tpl::wideAccent && code <= Tpl::wideAccent + 2);
                if (!(accent ? formula.Accent(code) : Palette::Insert(formula, code))) ::MessageBeep(MB_ICONWARNING);
                edit_.Refresh();
            }
            return TRUE;
        }
    }
    const int chord = Keys::PhysicalKey(key, HIWORD(message->lParam) & 0x1ff, modifiers);
    if (chord == (Keys::ctrl|VK_TAB) || chord == (Keys::ctrl|VK_OEM_1)) {
        const wchar_t token = key == VK_TAB ? L'\t' : Formula::alignPoint;
        if (!formula.Insert({&token, 1})) ::MessageBeep(MB_ICONWARNING);
        edit_.Refresh();
        return TRUE;
    }
    if (chord == (Keys::ctrl|Keys::shift|'S')) {
        const int start = formula.FieldStart(), end = formula.FieldEnd();
        formula.Move(start);
        formula.Move(end, true);
        edit_.Refresh(false);
        return TRUE;
    }
    if (key == VK_RETURN && modifiers == Keys::ctrl) {
        auto* doc = static_cast<FormulaDoc*>(GetDocument());
        if (!doc->IsEmbedded()) doc->Copy(formula.Data());
        return TRUE;
    }
    if (key == VK_ESCAPE) {
        if (GetCapture() == &edit_) ReleaseCapture();
        if (formula.Pending() != Style::Math) {
            formula.Once(Style::Math);
            edit_.Refresh(false);
        }
        return TRUE;
    }
    return CView::PreTranslateMessage(message);
}

void EditorView::OnZoom()
{
    ZoomDialog dialog(GetParentFrame(), zoom_, customZoom_);
    if (dialog.DoModal() == IDOK) {
        zoom_ = dialog.zoom;
        customZoom_ = dialog.custom;
        Layout();
    }
    edit_.SetFocus();
}

void EditorView::OnZoomIn()
{
    zoom_ = (std::min)(maxZoom, zoom_ + 50);
    Layout();
}

void EditorView::OnZoomOut()
{
    zoom_ = (std::max)(minZoom, zoom_ - 50);
    Layout();
}

void EditorView::OnSize(UINT type, int width, int height)
{
    CView::OnSize(type, width, height);
    if (width > 0 && height > 0 && symbols_[paletteCount - 1].GetSafeHwnd()) Layout();
}

void EditorView::Layout()
{
    CRect area;
    GetClientRect(area);
    const int dpi = static_cast<int>(::GetDpiForWindow(m_hWnd));
    if (dpi_ != dpi || !uiFont_.GetSafeHandle()) {
        dpi_ = dpi;
        makeFont(uiFont_, L"Segoe UI", Px(13));
        stylePane_.SetFont(&uiFont_);
        sizePane_.SetFont(&uiFont_);
        zoomPane_.SetFont(&uiFont_);
        hintPane_.SetFont(&uiFont_);
    }
    popup_.Hide();
    const int step = (std::min)((area.Width() - Px(16)) / columns, Px(54));
    for (int i = 0; i < paletteCount; ++i)
        symbols_[i].MoveWindow(Px(7) + i%columns * step, Px(6 + i/columns * 33), step, Px(33));
    const int top = Px(toolbarHeight + rulerHeight + 1);
    edit_.MoveWindow(Px(12), top, (std::max)(1, area.Width() - Px(24)),
                     (std::max)(1, area.Height() - Px(statusHeight) - top));
    const auto bottom = area.bottom - Px(statusHeight - 2);
    stylePane_.MoveWindow(Px(2), bottom, Px(styleWidth - 3), Px(statusHeight - 4));
    sizePane_.MoveWindow(Px(styleWidth), bottom, Px(sizeWidth - 2), Px(statusHeight - 4));
    zoomPane_.MoveWindow(Px(styleWidth + sizeWidth), bottom, Px(zoomWidth - 2), Px(statusHeight - 4));
    CString zoom;
    zoom.Format(L"  Масштаб: %d%%", zoom_);
    zoomPane_.SetWindowText(zoom);
    hintPane_.MoveWindow(0, bottom, area.Width(), Px(statusHeight - 4));
    edit_.SetScale(dpi_ * zoom_);
    Invalidate(FALSE);
}

void EditorView::OnDraw(CDC* dc)
{
    CRect area;
    GetClientRect(area);
    const int y = Px(toolbarHeight);
    const int baseline = Px(toolbarHeight + rulerHeight);
    const int bottom = area.bottom - Px(statusHeight);
    const auto face = ::GetSysColor(COLOR_BTNFACE);
    const auto line = ::GetSysColor(COLOR_3DSHADOW);
    dc->FillSolidRect(area, ::GetSysColor(COLOR_WINDOW));
    dc->FillSolidRect(0, 0, area.Width(), y, face);
    dc->FillSolidRect(0, y, area.Width(), 1, line);
    dc->FillSolidRect(0, baseline, area.Width(), 1, line);
    dc->FillSolidRect(0, bottom, area.Width(), Px(statusHeight), face);
    dc->FillSolidRect(0, bottom, area.Width(), 1, line);
    CFont* saved = dc->SelectObject(&uiFont_);
    dc->SetBkMode(TRANSPARENT);
    dc->SetTextColor(::GetSysColor(COLOR_WINDOWTEXT));
    const int cmWidth = MulDiv(10, dpi_ * zoom_, 2540);
    const int labelWidth = dc->GetTextExtent(L"00").cx + Px(4);
    const int labelStep = cmWidth >= labelWidth ? 1 : cmWidth * 2 >= labelWidth ? 2 : 5;
    for (int mm = 0; ; ++mm) {
        const int x = Px(16) + MulDiv(mm, dpi_ * zoom_, 2540);
        if (x >= area.right) break;
        const int tick = Px(mm % 5 == 0 ? 6 : 3);
        dc->FillSolidRect(x, baseline - tick, 1, tick, line);
        if (mm % (10 * labelStep) == 0) {
            CString cm;
            cm.Format(L"%d", mm / 10);
            dc->TextOut(x - dc->GetTextExtent(cm).cx / 2, y + 1, cm);
        }
    }
    CString status;
    const auto& formula = static_cast<FormulaDoc*>(GetDocument())->Draft();
    const int start = formula.FieldStart();
    if (sequence_.Pending()) {
        status += Keys::Label(sequence_.Pending()).c_str();
        status += L", …     Esc — отменить";
    } else if (formula.Pending() == Style::Greek) status += L"Латинская буква     Esc — отменить";
    else if (formula.Pending() != Style::Math) status += L"На один знак     Esc — отменить";
    else if (formula.TypingStyle() == Style::Greek) status += L"A – Z,  Shift для заглавной";
    else if (const auto matrix = formula.CurrentMatrix()) {
        CString dimensions;
        dimensions.Format(L"Матрица %d × %d     Ctrl+M, C — изменить", matrix->rows, matrix->cols);
        status += dimensions;
    } else if (start) {
        status += formula.Text()[start - 1] == Formula::sup ? L"Верхний индекс" :
                  formula.Text()[start - 1] == Formula::sub ? L"Нижний индекс" : L"Поле шаблона";
        status += L"     Tab — дальше     → в конце — выйти";
    }
    dc->SetTextColor(::GetSysColor(COLOR_BTNTEXT));
    CRect lineRect(Px(styleWidth + sizeWidth + zoomWidth + 7), bottom, area.right - Px(10), area.bottom);
    dc->DrawText(status, lineRect, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS);
    dc->SelectObject(saved);
}
