#include "Palette.h"
#include "res/resource.h"
#include <algorithm>

namespace
{
using namespace Tpl;
using namespace Palette;

void matrixIcon(CDC& dc, CRect box, wchar_t code)
{
    auto spec = MatrixPreset(code);
    const bool variable = code >= matrixRow;
    const int rows = variable && spec.rows > 1 ? 3 : spec.rows;
    const int cols = variable && spec.cols > 1 ? 3 : spec.cols;
    const int step = (std::min)({box.Width() / cols, box.Height() / rows,
                                 (std::min)(box.Height(), box.Width()) / 2});
    const int side = (std::max)(3, step * 2 / 3);
    const int stroke = (std::max)(1, side / 6);
    const auto ink = ::GetSysColor(COLOR_BTNTEXT);
    for (int r = 0; r < rows; ++r) {
        for (int c = 0; c < cols; ++c) {
            const int x = box.CenterPoint().x + (2 * c + 1 - cols) * step / 2;
            const int y = box.CenterPoint().y + (2 * r + 1 - rows) * step / 2;
            if (variable && (r == 1 || c == 1)) {
                for (int i = -1; i <= 1; ++i) {
                    dc.FillSolidRect(x + (c == 1 ? i * step / 3 : 0) - stroke / 2,
                                     y + (r == 1 ? i * step / 3 : 0) - stroke / 2, stroke, stroke, ink);
                }
            } else {
                CRect rect(x - side / 2, y - side / 2, x - side / 2 + side, y - side / 2 + side);
                for (int i = 0; i < stroke; ++i) {
                    dc.Draw3dRect(rect, ink, ink);
                    rect.DeflateRect(1, 1);
                }
            }
        }
    }
}

void preview(CDC& dc, CRect box, wchar_t code, bool scriptBase)
{
    if (MatrixCell(code)) return matrixIcon(dc, box, code);
    Formula f;
    if (scriptBase) f.Insert(L"x");
    Insert(f, code);
    if (code >= preSup && code <= preBoth)
    {
        f.Move(f.Size());
        f.Insert(L"x");
    }
    FormulaLayout layout;
    try {
        layout = Render::Layout(f.Data());
    } catch (const std::exception&) {
        return;
    }
    const auto size = layout.Size();
    const double scale = (std::min)({box.Height() * (code == smallFraction ? .4 : .6) / layout.Em(),
                                     box.Width() / size.Width(), box.Height() / size.Height()});
    const Point origin{box.left + (box.Width() - size.Width() * scale) / 2,
                       box.top + (box.Height() - size.Height() * scale) / 2};
    Render::DrawScreen(dc.GetSafeHdc(), box, layout, {scale, origin}, &f);
}

void label(CDC& dc, CRect box, const wchar_t* text, int em, bool ui = false)
{
    CFont font;
    font.CreateFont(-em, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE, DEFAULT_CHARSET, OUT_TT_ONLY_PRECIS,
                    CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY, DEFAULT_PITCH,
                    ui ? L"Segoe UI" : L"Cambria Math");
    auto* old = dc.SelectObject(&font);
    dc.SetBkMode(TRANSPARENT);
    dc.DrawText(text, box, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
    dc.SelectObject(old);
}
} // namespace

bool PaletteButton::CreateGroup(CWnd* view, int index, UINT id)
{
    group_ = index;
    return Create(groups[index].name, WS_CHILD | WS_VISIBLE | BS_OWNERDRAW, CRect(0, 0, 0, 0), view, id) != FALSE;
}

void PaletteButton::DrawItem(LPDRAWITEMSTRUCT item)
{
    auto& dc = *CDC::FromHandle(item->hDC);
    CRect box(item->rcItem);
    const bool down = (item->itemState & ODS_SELECTED) != 0;
    dc.FillSolidRect(box, ::GetSysColor(COLOR_BTNFACE));
    dc.DrawEdge(box, down ? EDGE_SUNKEN : EDGE_RAISED, BF_RECT);
    if (down) box.OffsetRect(1, 1);
    const auto& g = groups[group_];
    if (group_ < 10)
    {
        label(dc, box, g.label, (std::min)(box.Height() / 2, box.Width() * 31 / 100));
    }
    else
    {
        const int picks[][2] = {{0, 1}, {0, 6}, {2, 7}, {0, 2}, {0, 2}, {4, 8}, {0, 9}, {2, 17}, {3, 8}, {2, 4}};
        static_assert(std::size(picks) == paletteCount - 10);
        box.DeflateRect(box.Width() / 14, box.Height() / 7);
        const int mid = box.CenterPoint().x;
        for (int i = 0; i < 2; ++i)
        {
            CRect r(box);
            if (i)
                r.left = mid;
            else
                r.right = mid;
            preview(dc, r, g.cells[picks[group_ - 10][i]], group_ == 12 && !i);
        }
    }
}

BEGIN_MESSAGE_MAP(PalettePopup, CWnd)
ON_WM_PAINT()
ON_WM_MOUSEMOVE()
ON_WM_LBUTTONDOWN()
ON_WM_RBUTTONDOWN()
ON_WM_CAPTURECHANGED()
END_MESSAGE_MAP()

void PalettePopup::Open(int group, CWnd& button, FormulaEdit& edit, Formula& model, CStatic& hint)
{
    Hide();
    edit.SetFocus();
    group_ = group;
    edit_ = &edit;
    model_ = &model;
    hint_ = &hint;
    hot_ = -1;
    const auto& g = groups[group];
    const int dpi = ::GetDpiForWindow(button.m_hWnd);
    cell_ = MulDiv(group >= 10 || group == 2 ? 48 : 36, dpi, 96);
    const int rows = (static_cast<int>(g.cells.size()) + g.columns - 1) / g.columns;
    CRect r;
    button.GetWindowRect(r);
    MONITORINFO info{sizeof(info)};
    ::GetMonitorInfo(::MonitorFromRect(r, MONITOR_DEFAULTTONEAREST), &info);
    const CRect work(info.rcWork);
    cell_ = (std::min)(cell_, (work.Height() - 4) / rows);
    cell_ = (std::min)(cell_, (work.Width() - 4) / g.columns);
    if (cell_ < 1) return;
    const int w = cell_ * g.columns + 4, h = cell_ * rows + 4;
    int x = (std::clamp)(int(r.left), int(work.left), int(work.right) - w);
    int y = r.bottom + h <= work.bottom ? r.bottom : (std::max)(int(work.top), int(r.top) - h);
    if (!GetSafeHwnd())
    {
        auto cls = AfxRegisterWndClass(CS_DROPSHADOW, ::LoadCursor(nullptr, IDC_ARROW));
        if (!CreateEx(WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE, cls, L"Палитра", WS_POPUP, x, y, w, h,
                      button.GetTopLevelFrame()->m_hWnd, nullptr))
            return;
    }
    SetWindowText(g.name);
    // Tall grids may cross the status line. Keep the hint on the wider
    // unobscured side, temporarily covering the normal status panes.
    CRect strip, area;
    hint.GetWindowRect(strip);
    auto* view = hint.GetParent();
    view->GetClientRect(area);
    view->ClientToScreen(area);
    const bool alignRight = y < strip.bottom && y + h > strip.top &&
                            x - area.left < area.right - x - w;
    hint.ModifyStyle(SS_TYPEMASK, alignRight ? SS_RIGHT : SS_LEFT);
    hint.SetWindowPos(&wndTop, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    SetWindowPos(&wndTop, x, y, w, h, SWP_NOACTIVATE | SWP_SHOWWINDOW);
    Invalidate(FALSE);
    SetCapture();
}

void PalettePopup::Hide()
{
    if (!GetSafeHwnd()) return;
    Highlight(-1);
    if (GetCapture() == this) ::ReleaseCapture();
    ShowWindow(SW_HIDE);
}

void PalettePopup::OnCaptureChanged(CWnd*)
{
    Highlight(-1);
    ShowWindow(SW_HIDE);
}

int PalettePopup::Hit(CPoint p) const
{
    const auto& g = groups[group_];
    p.Offset(-2, -2);
    if (p.x < 0 || p.y < 0 || p.x >= cell_ * g.columns) return -1;
    const int n = (p.y / cell_) * g.columns + p.x / cell_;
    return n < static_cast<int>(g.cells.size()) && g.cells[n] ? n : -1;
}

void PalettePopup::OnMouseMove(UINT, CPoint point)
{
    Highlight(Hit(point));
}

void PalettePopup::Highlight(int cell)
{
    if (cell == hot_) return;
    if (hot_ >= 0) InvalidateRect(Cell(hot_), FALSE);
    hot_ = cell;
    if (cell >= 0) InvalidateRect(Cell(cell), FALSE);
    if (!hint_->GetSafeHwnd()) return;
    if (cell >= 0) hint_->SetWindowText((L"  " + Hint(group_, cell) + L"  ").c_str());
    hint_->ShowWindow(cell >= 0 ? SW_SHOWNA : SW_HIDE);
}

void PalettePopup::Choose(int index)
{
    Hide();
    if (index < 0 || !groups[group_].cells[index]) return;
    const auto code = groups[group_].cells[index];
    if (MatrixCell(code) && code >= matrixRow) {
        edit_->GetParent()->PostMessage(WM_COMMAND, ID_MATRIX_ROW + code - matrixRow);
        return;
    }
    if (!Insert(*model_, code)) ::MessageBeep(MB_ICONWARNING);
    edit_->SetFocus();
    edit_->Refresh();
}

void PalettePopup::OnLButtonDown(UINT, CPoint point)
{
    const int n = Hit(point);
    if (n >= 0) return Choose(n);
    // Capture sends clicks outside the grid here too. A click on a neighbour
    // should open it immediately, without forwarding events to other apps.
    ClientToScreen(&point);
    auto* view = edit_->GetParent();
    Hide();
    view->ScreenToClient(&point);
    if (auto* child = view->ChildWindowFromPoint(point))
    {
        const int group = child->GetDlgCtrlID() - static_cast<int>(paletteId);
        if (group >= 0 && group < paletteCount && group != group_) child->PostMessage(BM_CLICK);
    }
}

bool PalettePopup::Key(UINT key)
{
    if (!GetSafeHwnd() || !IsWindowVisible()) return false;
    const int cols = groups[group_].columns;
    const int count = static_cast<int>(groups[group_].cells.size());
    const int firstCell = static_cast<int>(groups[group_].cells.find_first_not_of(L'\0'));
    if (key == VK_ESCAPE)
        Hide();
    else if (key == VK_RETURN || key == VK_SPACE)
        Choose(hot_ < 0 ? firstCell : hot_);
    else if (key >= VK_LEFT && key <= VK_DOWN)
    {
        const int delta = key == VK_LEFT ? -1 : key == VK_RIGHT ? 1 : key == VK_UP ? -cols : cols;
        int next = hot_ < 0 ? firstCell : (hot_ + count + delta) % count;
        for (int step = 0; step < count && !groups[group_].cells[next]; ++step)
            next = (next + count + delta) % count;
        Highlight(groups[group_].cells[next] ? next : firstCell);
    }
    else
    {
        Hide();
        return false;
    }
    return true;
}

CRect PalettePopup::Cell(int index) const
{
    const int columns = groups[group_].columns;
    return CRect(CPoint(2 + cell_ * (index % columns), 2 + cell_ * (index / columns)),
                 CSize(cell_, cell_));
}

void PalettePopup::OnPaint()
{
    CPaintDC target(this);
    CRect bounds;
    GetClientRect(bounds);
    CDC dc;
    dc.CreateCompatibleDC(&target);
    CBitmap bitmap;
    bitmap.CreateCompatibleBitmap(&target, bounds.Width(), bounds.Height());
    auto* old = dc.SelectObject(&bitmap);
    const auto& g = groups[group_];
    dc.FillSolidRect(bounds, RGB(250, 250, 250));
    dc.DrawEdge(bounds, EDGE_RAISED, BF_RECT);
    constexpr const wchar_t* spaces[] = {L"", L"0", L"1/18", L"1/6", L"1/3", L"1 em"};
    for (int i = 0; i < static_cast<int>(g.cells.size()); ++i)
    {
        if (!g.cells[i]) continue;
        CRect box = Cell(i);
        if (!target.RectVisible(box)) continue;
        if (hot_ == i)
        {
            dc.FillSolidRect(box, RGB(213, 234, 255));
            dc.Draw3dRect(box, RGB(48, 117, 185), RGB(48, 117, 185));
        }
        box.DeflateRect(cell_ / 10, cell_ / 10);
        if (group_ == 1 && (i < 6 || i == 11))
            label(dc, box, i == 11 ? L"1/4" : spaces[i], cell_ / 4, true);
        else
            preview(dc, box, g.cells[i], group_ == 12 && i < 3);
    }
    target.BitBlt(0, 0, bounds.Width(), bounds.Height(), &dc, 0, 0, SRCCOPY);
    dc.SelectObject(old);
}
