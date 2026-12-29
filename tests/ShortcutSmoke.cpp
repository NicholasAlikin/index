// An isolated MFC frame. SetKeyboardState affects only this test thread.
// No system input, registration, clipboard access or interaction with Word.
#include "ole/FormulaDoc.h"
#include "ole/Clipboard.h"
#include "core/Latex.h"
#include "ui/Editor.h"
#include "res/resource.h"
#include <cstdio>
#include <set>

namespace {
#define CHECK(condition) do { if (!(condition)) { \
    std::fprintf(stderr, "ShortcutSmoke %d: %s\n", __LINE__, #condition); return false; } } while (false)

class ShortcutSmoke final : public CWinApp {
    int result_ = 1;
    HWND edit_{};

    bool Key(int key, unsigned scan = 0)
    {
        BYTE state[256]{};
        if (key & Keys::ctrl) state[VK_CONTROL] = 128;
        if (key & Keys::shift) state[VK_SHIFT] = 128;
        if (key & Keys::alt) state[VK_MENU] = 128;
        if (!SetKeyboardState(state)) return false;
        MSG msg{edit_, UINT(state[VK_MENU] ? WM_SYSKEYDOWN : WM_KEYDOWN), WPARAM(key & 255), LPARAM(1 | scan << 16)};
        return PreTranslateMessage(&msg) != FALSE;
    }

    // Exercise both representations of the same selection in memory. The
    // system clipboard may contain unrelated data throughout this test.
    bool TestLatex()
    {
        Formula f;
        const auto integral = Latex::Parse(LR"(\int_0^1 \frac{x^2}{\sqrt{1-x^2}}\,dx)");
        CHECK(integral.error.message.empty());
        f.Load(L"q+");
        CHECK(f.Paste(integral.data));
        const int end = f.Size();
        CHECK(f.Insert(L"+z"));
        f.Move(2);
        f.Move(end, true);
        f.SetSize(SizeKind::Other, 1650);
        f.SetStyle(Style::Vector);
        const auto selection = f.Fragment();
        const auto latex = Latex::Write(selection);
        CHECK(latex.error.message.empty() && latex.formatting);
        CHECK(latex.text == LR"(\int\nolimits_{0}^{1}{\frac{x^{2}}{\sqrt{1-x^{2}}}\,dx})");

        COleDataSource source;
        CacheFragment(source, selection, latex.text);
        auto* object = static_cast<IDataObject*>(source.GetInterface(&IID_IDataObject));
        CHECK(object);
        FORMATETC format{CF_UNICODETEXT, nullptr, DVASPECT_CONTENT, -1, TYMED_HGLOBAL};
        STGMEDIUM medium{};
        CHECK(object->GetData(&format, &medium) == S_OK);
        auto* text = static_cast<const wchar_t*>(::GlobalLock(medium.hGlobal));
        CHECK(text && latex.text == text && Latex::Parse(text).data == integral.data);
        ::GlobalUnlock(medium.hGlobal);
        ::ReleaseStgMedium(&medium);
        format.cfFormat = FragmentFormat();
        CHECK(object->GetData(&format, &medium) == S_OK);
        FormulaData native;
        const bool ok = ReadFragment(medium.hGlobal, native);
        ::ReleaseStgMedium(&medium);
        CHECK(ok && native == selection);
        Formula receiver;
        CHECK(receiver.Paste(native) && receiver.Data() == selection);
        CHECK(f.Fragment() == selection);
        format.cfFormat = MathTypeFormat();
        CHECK(object->QueryGetData(&format) != S_OK);
        const auto ef = Mtef::Write(selection);
        CHECK(ef.error.empty());
        CacheMathType(source,ef.bytes);
        medium = {};
        CHECK(object->GetData(&format, &medium) == S_OK);
        const auto* payload = static_cast<const uint8_t*>(::GlobalLock(medium.hGlobal));
        CHECK(payload);
        const auto import = Mtef::Read({payload,::GlobalSize(medium.hGlobal)});
        ::GlobalUnlock(medium.hGlobal);
        ::ReleaseStgMedium(&medium);
        CHECK(import.error.empty() && import.data.text == selection.text);
        return true;
    }

    // Only inspect dialogs on this isolated frame's thread. Leave the user's
    // preference for new fences untouched.
    static void CALLBACK ChooseFence(HWND, UINT, UINT_PTR timer, DWORD)
    {
        ::KillTimer(nullptr, timer);
        ::EnumThreadWindows(::GetCurrentThreadId(), [](HWND dlg, LPARAM) -> BOOL {
            if (!::GetDlgItem(dlg, IDC_FENCE_SAMPLE)) return TRUE;
            const int first = IDC_FENCE_SELECTED;
            const bool enabled = ::IsWindowEnabled(::GetDlgItem(dlg, first));
            const bool fit = ::IsDlgButtonChecked(dlg, first+1) == BST_CHECKED;
            ::SendDlgItemMessage(dlg, first + (fit ? 2 : 1), BM_CLICK, 0, 0);
            ::PostMessage(dlg, WM_COMMAND, enabled && !fit ? IDOK : IDCANCEL, 0);
            return FALSE;
        }, 0);
    }

    bool TestFenceDialog(Formula& f)
    {
        f.Load({Tpl::fence, L'a', Formula::close, Tpl::halfFence, L'b', Formula::close});
        f.Move(0, true);
        for (int pass = 0; pass < 2; ++pass) {
            CHECK(::SetTimer(nullptr, 0, 80, ChooseFence));
            m_pMainWnd->SendMessage(WM_COMMAND, ID_FENCE_ALIGN);
            CHECK(f.Data().marks[0].fenceAlign == FenceAlign::Fit);
            CHECK(f.Data().marks[3].fenceAlign == FenceAlign::Fit && f.Selected());
        }
        f.Undo();
        CHECK(!f.CanUndo() && f.Data().marks[0].fenceAlign == FenceAlign::Symmetric);
        return true;
    }

    bool Test(Formula& f)
    {
        using namespace Keys;
        std::set<wchar_t> codes;
        int cells = 0, labelled = 0;
        for (int i = 0; i < Palette::paletteCount; ++i) {
            const auto& group = Palette::groups[i];
            for (int j = 0; j < int(group.cells.size()); ++j) {
                const auto code = group.cells[j];
                const auto hint = Palette::Hint(i, j);
                if (!code) { CHECK(hint.empty()); continue; }
                CHECK(!hint.empty() && hint.front() != ' ');
                ++cells;
                codes.insert(code);
                const auto binding = Shortcut(code, i == 15);
                if (!binding.empty()) {
                    CHECK(hint.ends_with(L" (" + binding + L")"));
                    ++labelled;
                }
            }
        }
        CHECK(cells == 514 && labelled == 187);
        CHECK(Palette::Hint(18, 5) == L"Матрица 3 × 3 (Ctrl+M, 3)");
        CHECK(Palette::Hint(18, 11) == L"Матрица произвольного размера… (Ctrl+M, N)");
        CHECK(Palette::Hint(10, 0) == L"Круглые скобки (Ctrl+9)");
        CHECK(Palette::Hint(8, 0) == L"Строчная альфа (Ctrl+G, A)");
        CHECK(Palette::Hint(0, 0) == L"Меньше или равно (Ctrl+K, запятая)");
        CHECK(Shortcut(L'≈', false) == L"Ctrl+K, ~");
        CHECK(Shortcut(L'∮', false).empty());
        CHECK(Shortcut(Tpl::accent, false) == L"Ctrl+-");
        f.Load(L"abc\nx");
        CHECK(Key(ctrl|shift|'J') && f.Alignment() == RowAlign::Center);
        CHECK(Key(ctrl|shift|'Q', 0x13) && f.Alignment() == RowAlign::Right);
        CHECK(Key(ctrl|shift|'Q', 0x26) && f.Alignment() == RowAlign::Left);
        CHECK(Key(ctrl|shift|'Q', 0x24) && f.Alignment() == RowAlign::Center);
        f.Undo();
        CHECK(f.Alignment() == RowAlign::Left);
        Sequence zoom;
        wchar_t zoomCode{};
        unsigned zoomCommand{};
        CHECK(!zoom.Press(ctrl|shift|VK_OEM_MINUS, zoomCode, zoomCommand));
        CHECK(Shortcut(Tpl::accent, true) == L"Ctrl+^, -");
        for (int letter = 'A'; letter <= 'Z'; ++letter) {
            for (int upper : {0, shift}) {
                f.Load(L"");
                CHECK(Key(ctrl|'G') && !Key(letter|upper));
                const wchar_t c = wchar_t(upper ? letter : letter + 32);
                ::SendMessage(edit_, WM_CHAR, c, 1);
                CHECK(f.Text() == std::wstring(1, GreekLetter(c)));
                CHECK(codes.contains(f.Text()[0]));
                CHECK(Shortcut(f.Text()[0], false) == L"Ctrl+G, " + Label(letter|upper));
            }
        }
        std::set<std::pair<int,int>> used;
        for (auto b : Bindings()) {
            CHECK(codes.contains(b.code) || b.command);
            CHECK(used.emplace(b.first, b.second).second);
            if (b.command) continue; // Matrix actions need a cell or open a modal window.
            Formula expected;
            CHECK(Palette::Insert(expected, b.code));
            f.Load(L"");
            CHECK(Key(b.first));
            if (b.second) {
                CHECK(f.Text().empty());
                CHECK(Key(b.second));
            }
            CHECK(f.Data() == expected.Data() && f.Caret() == expected.Caret());
            f.Undo();
            CHECK(f.Text().empty());
        }
        CHECK(used.size() == 144);
        f.Load(L"");
        CHECK(Key(ctrl|VK_TAB) && Key(ctrl|VK_OEM_1) && f.Text() == L"\t\5");
        f.Load(L"ab");
        f.Move(2);
        CHECK(Key(ctrl|VK_OEM_3) && f.Text() == std::wstring({L'a', Tpl::accent+7, L'b', Formula::close}));
        CHECK(f.Caret() == 4);
        f.Undo();
        CHECK(f.Text() == L"ab" && !f.Selected());
        CHECK(Key(ctrl|'6') && Key('1') && f.Text()[1] == Tpl::accent+8);
        CHECK(Key(ctrl|shift|'S') && f.Selection().first == 0 && f.Selection().second == f.Size());
        f.Load(L"");
        CHECK(Shortcut(Tpl::fence + 4, false) == L"Ctrl+T, |");
        CHECK(Key(ctrl|'T') && !Key(VK_OEM_5) && f.Text().empty());
        CHECK(Key(VK_ESCAPE) && IsWindow(edit_));
        CHECK(Key(ctrl|VK_RETURN) && f.Text().empty() && IsWindow(edit_));
        CHECK(Key(ctrl|'K') && Key(VK_ESCAPE) && f.Text().empty());
        CHECK(Key(ctrl|'K') && !Key('Z'));
        CHECK(Key(ctrl|'M') && Key(VK_ESCAPE) && f.Text().empty());
        CHECK(Key(ctrl|'M') && Key('2') && f.CurrentMatrix() == MatrixSpec{});
        CHECK(f.Insert(L"x"));
        for (auto action : {'A', 'B', 'L', 'R'}) {
            CHECK(Key(ctrl|'M') && Key(action));
            const bool row = action == 'A' || action == 'B';
            const auto spec = f.CurrentMatrix();
            CHECK(spec && spec->rows == 2 + row && spec->cols == 3 - row);
            if (action == 'B' || action == 'R') {
                CHECK(f.Text()[f.Caret()-1] == L'x');
                f.Tab(false);
                if (action == 'B') f.Tab(false);
            }
            CHECK(f.FieldStart() == f.FieldEnd());
            CHECK(Key(ctrl|'M') && Key(row ? 'D' : shift|'D'));
            CHECK(f.CurrentMatrix() == MatrixSpec{} && f.Text()[1] == L'x');
            f.Undo();
            f.Undo();
        }
        for (auto [key, id] : {std::pair{'N', ID_MATRIX_NEW}, std::pair{'C', ID_MATRIX_CHANGE}}) {
            Sequence seq;
            wchar_t code{};
            unsigned command{};
            CHECK(seq.Press(ctrl|'M', code, command) && seq.Press(key, code, command));
            CHECK(command == unsigned(id));
        }
        f.Load(L"");
        CHECK(Key(ctrl|'K') && Key(VK_RIGHT, 0x14d) && f.Text() == L"→");
        f.Load(L"ab");
        f.Move(0, true);
        CHECK(Key(ctrl|'F') && Formula::Linear(f.Text()) == L"frac{ab}{}");
        f.Undo();
        CHECK(f.Text() == L"ab" && f.Selected());
        // Deliberately use a different virtual key at the same physical position.
        f.Load(L"");
        CHECK(Key(ctrl|'Q', 0x13) && f.Text()[0] == Tpl::root);
        CHECK(Key(ctrl|'A', 0x26) && f.Text()[1] == Formula::sub);
        f.Load(L"");
        CHECK(Key(ctrl|'K') && Key(VK_OEM_2, 0x34) && f.Text() == L"⩾");
        CHECK(Key(ctrl|shift|'K') && Key(shift|'8') && f.Text() == L"⩾∗");
        CHECK(Key(ctrl|VK_SPACE) && f.Text().back() == 0x2009);
        CHECK(Key(ctrl|'T') && Key(alt|'L') && f.Text()[3] == Tpl::below);

        HKL layouts[32]{};
        const int count = GetKeyboardLayoutList(32, layouts);
        int checked = 0;
        for (int i = 0; i < count; ++i) {
            const HKL layout = layouts[i];
            const auto lang = LOWORD(reinterpret_cast<UINT_PTR>(layout));
            if (lang != 0x409 && lang != 0x419) continue;
            f.Load(L"");
            auto vk = [layout](UINT scan) { return MapVirtualKeyExW(scan, MAPVK_VSC_TO_VK, layout); };
            f.Load({Tpl::fence, L'x', Formula::close});
            f.Move(1);
            for (auto mode : {FenceAlign::Fit, FenceAlign::Center, FenceAlign::Symmetric}) {
                CHECK(Key(ctrl|shift|vk(0x1e), 0x1e) && f.Data().marks[0].fenceAlign == mode);
                CHECK(f.Caret() == 1 && !f.Selected());
            }
            f.Load(L"123\n4");
            CHECK(Key(ctrl|shift|vk(0x24), 0x24) && f.Alignment() == RowAlign::Center);
            CHECK(Key(ctrl|shift|vk(0x13), 0x13) && f.Alignment() == RowAlign::Right);
            CHECK(Key(ctrl|shift|vk(0x26), 0x26) && f.Alignment() == RowAlign::Left);
            f.Load(L"");
            CHECK(Key(ctrl|vk(0x32), 0x32) && Key(vk(0x4), 0x4) && f.CurrentMatrix()->rows == 3);
            CHECK(Key(ctrl|vk(0x32), 0x32) && Key(shift|vk(0x20), 0x20) && f.CurrentMatrix()->cols == 2);
            f.Load(L"");
            CHECK(Key(ctrl|vk(0x25), 0x25) && Key(vk(0x33), 0x33) && f.Text() == L"⩽");
            CHECK(Key(ctrl|vk(0x35), 0x35) && f.Text()[1] == Tpl::slash);
            CHECK(Key(ctrl|vk(0x23), 0x23) && f.Text()[2] == Formula::sup);
            // The same scan code generates 'a' or 'ф'. Greek conversion
            // must happen only after TranslateMessage resolves the letter.
            f.Load(L"");
            CHECK(Key(ctrl|'G', 0x22) && f.Pending() == Style::Greek);
            CHECK(!Key(vk(0x1e), 0x1e));
            BYTE plain[256]{};
            wchar_t letter[4]{};
            CHECK(ToUnicodeEx(vk(0x1e), 0x1e, plain, letter, 4, 4, layout) == 1);
            ::SendMessage(edit_, WM_CHAR, letter[0], 1);
            CHECK(f.Text() == (lang == 0x409 ? L"α" : L"ф") && f.Pending() == Style::Math);
            ++checked;
            std::printf("PASS: layout %04x, physical keys, Greek by character\n", lang);
        }
        std::printf("PASS: %d cells, %d shortcut hints, %zu bindings, %d EN/RU layouts\n",
                    cells, labelled, used.size(), checked);
        return true;
    }

    BOOL InitInstance() override
    {
        if (!CWinApp::InitInstance() || !AfxOleInit()) return FALSE;
        auto docs = new CMultiDocTemplate(IDR_FORMULA, RUNTIME_CLASS(FormulaDoc),
            RUNTIME_CLASS(EditorFrame), RUNTIME_CLASS(EditorView));
        AddDocTemplate(docs);
        docs->SetServerInfo(IDR_FORMULA);
        auto doc = static_cast<FormulaDoc*>(docs->OpenDocumentFile(nullptr, FALSE, FALSE));
        if (!doc) return FALSE;
        auto pos = doc->GetFirstViewPosition();
        auto view = static_cast<EditorView*>(doc->GetNextView(pos));
        m_pMainWnd = view->GetParentFrame();
        edit_ = view->GetDlgItem(1001)->GetSafeHwnd();
        view->SyncFromDocument();
        BYTE original[256]{};
        if (GetKeyboardState(original)) {
            result_ = Test(doc->Draft()) && TestFenceDialog(doc->Draft()) && TestLatex() ? 0 : 1;
            SetKeyboardState(original);
        }
        m_pMainWnd = nullptr;
        doc->OnCloseDocument();
        return FALSE;
    }

    int ExitInstance() override
    {
        CWinApp::ExitInstance();
        return result_;
    }
} app;
}
