#include "FormulaEdit.h"
#include "ole/Clipboard.h"
#include <algorithm>
#include <cmath>

namespace {
constexpr UINT_PTR blinkTimer = 1;

std::wstring readText()
{
    const auto data = ::GetClipboardData(CF_UNICODETEXT);
    if (!data) return {};
    const auto limit = (std::min)(::GlobalSize(data) / sizeof(wchar_t), size_t(Formula::maxUnits + 1));
    auto* ptr = static_cast<const wchar_t*>(::GlobalLock(data));
    if (!ptr) return {};
    const auto length = wcsnlen(ptr, limit);
    std::wstring result(ptr, length < limit ? length : 0);
    ::GlobalUnlock(data);
    return result;
}
}

BEGIN_MESSAGE_MAP(FormulaEdit, CWnd)
    ON_WM_PAINT()
    ON_MESSAGE(WM_PRINTCLIENT, &FormulaEdit::OnPrintClient)
    ON_WM_SETFOCUS()
    ON_WM_KILLFOCUS()
    ON_WM_TIMER()
    ON_WM_KEYDOWN()
    ON_WM_CHAR()
    ON_WM_LBUTTONDOWN()
    ON_WM_LBUTTONDBLCLK()
    ON_WM_LBUTTONUP()
    ON_WM_MOUSEMOVE()
    ON_WM_CAPTURECHANGED()
    ON_WM_CONTEXTMENU()
END_MESSAGE_MAP()

bool FormulaEdit::Create(CWnd* parent, UINT id, Formula& formula)
{
    formula_ = &formula;
    const auto name = AfxRegisterWndClass(CS_DBLCLKS, ::LoadCursor(nullptr, IDC_IBEAM));
    return CWnd::Create(name, L"", WS_CHILD | WS_VISIBLE, CRect(0, 0, 0, 0), parent, id) != FALSE;
}

void FormulaEdit::SetScale(int dpiZoom)
{
    scale_ = ViewTransform::PixelsPerPoint(dpiZoom);
    Refresh(layout_.Stops().empty());
}

void FormulaEdit::Refresh(bool rebuild)
{
    if (drag_ != Drag::None && GetCapture() == this) ReleaseCapture();
    if (!scale_) return;
    if (rebuild || layout_.Stops().empty()) {
        try {
            layout_ = Render::Layout(formula_->Data());
        } catch (const std::exception&) {
            // A stale set of stops must never be indexed with a new draft.
            layout_ = {};
            em_ = 0;
            ResetBlink(false);
            if (GetFocus() == this) ::DestroyCaret();
            Invalidate(FALSE);
            return;
        }
        SetWindowText(Formula::Linear(formula_->Data()).c_str());
    }
    CRect area;
    GetClientRect(area);
    em_ = std::lround(layout_.Em() * scale_);
    const ViewTransform local{scale_, {}};
    caret_ = Render::PixelCaret(layout_, *formula_, local, ::GetDpiForWindow(m_hWnd));
    const CRect cursor(caret_.stem);
    const auto initial = Render::PixelRect(layout_.Caret(0), local);
    const auto size = Render::PixelRect(layout_.Size(), local);
    const LONG margin = (std::max)(3, em_ / 8);
    const LONG left = (std::min)(margin, area.right - size.right - margin);
    origin_.x = (std::clamp)(origin_.x, left, margin);
    origin_.x = (std::min)(origin_.x, area.right - margin - cursor.right);
    origin_.x = (std::max)(origin_.x, margin - cursor.left);
    // Reserve room above the base line so the first superscript doesn't
    // push the whole formula down as the caret goes up.
    const LONG top = (std::max)(margin, em_ - initial.top);
    const LONG bottom = (std::min)(top, area.bottom - size.bottom - margin);
    origin_.y = (std::clamp)(origin_.y, bottom, top);
    if (cursor.top <= initial.top) origin_.y = top;
    origin_.y = (std::min)(origin_.y, area.bottom - margin - cursor.bottom);
    origin_.y = (std::max)(origin_.y, margin - cursor.top);
    ::OffsetRect(&caret_.stem, origin_.x, origin_.y);
    ::OffsetRect(&caret_.underline, origin_.x, origin_.y);
    if (GetFocus() == this) {
        // The system tracks the caret for IME and accessibility. Paint its
        // visible shape ourselves, including the horizontal field indicator.
        CreateSolidCaret(cursor.Width(), cursor.Height());
        SetCaretPos(cursor.TopLeft() + origin_);
        ResetBlink(!formula_->Selected());
    }
    Invalidate(FALSE);
    GetParent()->SendMessage(WM_COMMAND, MAKEWPARAM(GetDlgCtrlID(), EN_CHANGE), reinterpret_cast<LPARAM>(m_hWnd));
    GetParent()->Invalidate(FALSE);
}

void FormulaEdit::ResetBlink(bool visible)
{
    KillTimer(blinkTimer);
    caretVisible_ = visible;
    if (!visible) return;
    const auto period = ::GetCaretBlinkTime();
    if (period && period != INFINITE) SetTimer(blinkTimer, period, nullptr);
}

void FormulaEdit::OnTimer(UINT_PTR id)
{
    if (id != blinkTimer) return CWnd::OnTimer(id);
    if (!em_ || GetFocus() != this || formula_->Selected()) return;
    caretVisible_ = !caretVisible_;
    InvalidateRect(&caret_.stem, FALSE);
    InvalidateRect(&caret_.underline, FALSE);
}

void FormulaEdit::Paint(CDC& dc, CRect area)
{
    dc.FillSolidRect(area, ::GetSysColor(COLOR_WINDOW));
    if (!em_) {
        GetClientRect(area);
        if (scale_) dc.DrawText(L"Не удалось отобразить формулу. Черновик сохранён в окне.",
                                area, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
        return;
    }
    Render::DrawScreen(dc.GetSafeHdc(), area, layout_, View(), formula_, caretVisible_ ? &caret_ : nullptr);
    if (drop_ >= 0) {
        const auto [stem, line] = Render::DropCaret(layout_, drop_, View(), ::GetDpiForWindow(m_hWnd));
        const LONG width = stem.right - stem.left, dash = width * 2;
        const COLORREF ink = ::GetSysColor(COLOR_WINDOWTEXT);
        for (LONG y = stem.top; y < stem.bottom; y += 2 * dash)
            dc.FillSolidRect(stem.left, y, width, (std::min)(dash, stem.bottom - y), ink);
        for (LONG x = line.left; x < line.right; x += 2 * dash)
            dc.FillSolidRect(x, line.top, (std::min)(dash, line.right - x), width, ink);
    }
}

void FormulaEdit::OnPaint()
{
    CPaintDC dc(this);
    const CRect area(dc.m_ps.rcPaint);
    if (area.IsRectEmpty()) return;
    CDC buffer;
    CBitmap bitmap;
    if (!buffer.CreateCompatibleDC(&dc) || !bitmap.CreateCompatibleBitmap(&dc, area.right, area.bottom)) {
        Paint(dc, area);
        return;
    }
    auto* old = buffer.SelectObject(&bitmap);
    Paint(buffer, area);
    dc.BitBlt(area.left, area.top, area.Width(), area.Height(), &buffer, area.left, area.top, SRCCOPY);
    buffer.SelectObject(old);
}

LRESULT FormulaEdit::OnPrintClient(WPARAM dc, LPARAM)
{
    CRect area;
    GetClientRect(area);
    Paint(*CDC::FromHandle(reinterpret_cast<HDC>(dc)), area);
    return 0;
}

void FormulaEdit::OnSetFocus(CWnd* oldWindow)
{
    CWnd::OnSetFocus(oldWindow);
    Refresh(false);
}

void FormulaEdit::OnKillFocus(CWnd* newWindow)
{
    if (GetCapture() == this) ReleaseCapture();
    high_ = 0;
    ResetBlink(false);
    GetParent()->SendMessage(WM_COMMAND, MAKEWPARAM(GetDlgCtrlID(), EN_KILLFOCUS), reinterpret_cast<LPARAM>(m_hWnd));
    ::DestroyCaret();
    Invalidate(FALSE);
    CWnd::OnKillFocus(newWindow);
}

void FormulaEdit::Insert(std::wstring_view text)
{
    if (!formula_->Insert(text)) ::MessageBeep(MB_ICONWARNING);
    Refresh();
}

void FormulaEdit::Script(wchar_t kind, bool both)
{
    if (!formula_->Script(kind, both)) ::MessageBeep(MB_ICONWARNING);
    Refresh();
}

void FormulaEdit::OnChar(UINT ch, UINT, UINT)
{
    if (ch >= 0xd800 && ch <= 0xdbff) {
        high_ = static_cast<wchar_t>(ch);
        return;
    }
    const wchar_t pair[]{high_, static_cast<wchar_t>(ch)};
    high_ = 0;
    if (ch == L'\r' || ch == L'\n') {
        Insert(L"\n");
        return;
    }
    if (ch < 32 || ch == 127) return;
    if (pair[0] && ch >= 0xdc00 && ch <= 0xdfff) Insert({pair, 2});
    else Insert({pair + 1, 1});
}

void FormulaEdit::OnKeyDown(UINT key, UINT repeat, UINT flags)
{
    const bool shift = ::GetKeyState(VK_SHIFT) < 0;
    const bool ctrl = ::GetKeyState(VK_CONTROL) < 0;
    auto& formula = *formula_;
    if (!em_) {
        Refresh();
        if (!em_) return;
    }
    switch (key) {
    case VK_LEFT: case VK_RIGHT:
        formula.Step(key == VK_RIGHT, shift, ctrl);
        while (layout_.Stops()[formula.Caret()].continuation)
            formula.Step(key == VK_RIGHT, shift, ctrl);
        if (layout_.IsColumnJoin(formula.Caret())) formula.Step(key == VK_RIGHT, shift, true);
        break;
    case VK_UP: case VK_DOWN:
        formula.Move(layout_.Vertical(formula.Caret(), key == VK_DOWN), shift);
        break;
    case VK_HOME: formula.Move(ctrl ? 0 : formula.LineStart(), shift); break;
    case VK_END: formula.Move(ctrl ? formula.Size() : formula.LineEnd(), shift); break;
    case VK_TAB: formula.Tab(shift); break;
    case VK_INSERT:
        if (shift) Edit(ID_EDIT_PASTE);
        else if (ctrl) GetParentFrame()->SendMessage(WM_COMMAND, ID_EDIT_COPY);
        return;
    case VK_BACK: case VK_DELETE:
        if (shift && key == VK_DELETE && formula.Selected()) {
            GetParentFrame()->SendMessage(WM_COMMAND, ID_EDIT_CUT);
            return;
        }
        formula.Erase(key == VK_DELETE);
        Refresh();
        return;
    default: return CWnd::OnKeyDown(key, repeat, flags);
    }
    Refresh(false);
}

void FormulaEdit::Place(CPoint point, bool extend)
{
    SetFocus();
    if (!em_) return;
    formula_->Move(layout_.Hit(View().Logical({double(point.x), double(point.y)})), extend);
    Refresh(false);
}

void FormulaEdit::OnLButtonDown(UINT flags, CPoint point)
{
    SetFocus();
    if (em_ && !(flags & MK_SHIFT) && formula_->Selected()) {
        for (auto box : layout_.SelectionBoxes(*formula_)) {
            if (!CRect(Render::PixelRect(box, View())).PtInRect(point)) continue;
            press_ = point;
            drag_ = Drag::Pressed;
            SetCapture();
            return;
        }
    }
    Place(point, (flags & MK_SHIFT) != 0);
    SetCapture();
}

void FormulaEdit::OnLButtonDblClk(UINT, CPoint point)
{
    SetFocus();
    if (!em_) return;
    const auto pos = layout_.HitLine(View().Logical({double(point.x), double(point.y)}));
    formula_->SelectLine(pos);
    Refresh(false);
}

int FormulaEdit::DropTarget(CPoint point) const
{
    CRect client;
    GetClientRect(client);
    if (!em_ || !client.PtInRect(point)) return -1;
    const int pos = layout_.Hit(View().Logical({double(point.x), double(point.y)}));
    return formula_->CanMoveSelection(pos) ? pos : -1;
}

void FormulaEdit::OnMouseMove(UINT flags, CPoint point)
{
    if (!(flags & MK_LBUTTON) || GetCapture() != this) return;
    if (drag_ == Drag::None) return Place(point, true);
    if (drag_ == Drag::Pressed) {
        const auto dpi = ::GetDpiForWindow(m_hWnd);
        if (std::abs(point.x - press_.x) < ::GetSystemMetricsForDpi(SM_CXDRAG, dpi) &&
            std::abs(point.y - press_.y) < ::GetSystemMetricsForDpi(SM_CYDRAG, dpi)) return;
        drag_ = Drag::Moving;
    }
    const int pos = DropTarget(point);
    ::SetCursor(::LoadCursor(nullptr, pos < 0 ? IDC_NO : IDC_ARROW));
    if (pos == drop_) return;
    drop_ = pos;
    Invalidate(FALSE);
}

void FormulaEdit::OnLButtonUp(UINT, CPoint point)
{
    if (GetCapture() != this) return;
    const Drag action = drag_;
    ReleaseCapture();
    if (action == Drag::Pressed) Place(press_, false);
    if (action == Drag::Moving && formula_->MoveSelection(DropTarget(point))) Refresh();
}

void FormulaEdit::OnCaptureChanged(CWnd* window)
{
    drag_ = Drag::None;
    if (drop_ >= 0) {
        drop_ = -1;
        Invalidate(FALSE);
    }
    CWnd::OnCaptureChanged(window);
}

void FormulaEdit::OnContextMenu(CWnd*, CPoint point)
{
    SetFocus();
    if (point == CPoint(-1, -1)) {
        if (!em_) return;
        point = CRect(caret_.stem).BottomRight();
        ClientToScreen(&point);
    }
    if (auto* menu = GetParentFrame()->GetMenu()->GetSubMenu(1))
        menu->TrackPopupMenu(TPM_RIGHTBUTTON, point.x, point.y, GetParentFrame());
}

void FormulaEdit::Paste()
{
    if (!OpenClipboard()) return;
    FormulaData fragment;
    if (FragmentFormat() && ::IsClipboardFormatAvailable(FragmentFormat()) &&
        ReadFragment(::GetClipboardData(FragmentFormat()), fragment)) {
        ::CloseClipboard();
        if (!formula_->Paste(fragment)) ::MessageBeep(MB_ICONWARNING);
        return;
    }
    Mtef::Import mt;
    const bool object = ReadWordObject(mt);
    const auto text = object ? std::wstring{} : readText();
    ::CloseClipboard();
    if (object || ReadMathType(mt)) {
        if (mt.error.empty() && !formula_->Paste(mt.data))
            mt.error = L"При вставке будет превышена допустимая длина или глубина формулы.";
        if (!mt.error.empty()) MessageBox(mt.error.c_str(),L"Вставка формулы",MB_ICONWARNING);
        return;
    }
    std::wstring normalized;
    for (size_t i = 0; i < text.size(); ++i) {
        if (text[i] == L'\r') {
            normalized += L'\n';
            if (i + 1 < text.size() && text[i + 1] == L'\n') ++i;
        } else normalized += text[i];
    }
    if (normalized.empty() || !formula_->Insert(normalized)) ::MessageBeep(MB_ICONWARNING);
}

void FormulaEdit::Edit(UINT id)
{
    switch (id) {
    case ID_EDIT_UNDO: formula_->Undo(); break;
    case ID_EDIT_PASTE: Paste(); break;
    case ID_EDIT_SELECT_ALL: formula_->Move(0); formula_->Move(formula_->Size(), true); break;
    }
    Refresh();
}
