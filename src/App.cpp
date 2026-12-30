#include "ole/FormulaDoc.h"
#include "ui/Editor.h"
#include "ole/Registration.h"
#include "ole/Exchange.h"
#include "ole/Clipboard.h"
#include "res/resource.h"
#include <shellapi.h>

namespace {
constexpr auto brokerClass = L"index.Background.68d31a42-66ac-4090-8b07-bed7b74924c3";
constexpr auto instanceName = L"Local\\index.68d31a42-66ac-4090-8b07-bed7b74924c3";
constexpr UINT newFormula = WM_APP + 1;
constexpr UINT trayEvent = WM_APP + 2;
UINT taskbarCreated = RegisterWindowMessage(L"TaskbarCreated");

class BackgroundWindow final : public CWnd {
public:
    bool Start(CMultiDocTemplate* documents)
    {
        documents_ = documents;
        WNDCLASS wc{};
        wc.lpfnWndProc = ::DefWindowProc;
        wc.hInstance = AfxGetInstanceHandle();
        wc.lpszClassName = brokerClass;
        if (!AfxRegisterClass(&wc) || !CreateEx(WS_EX_TOOLWINDOW, brokerClass, L"index",
                WS_POPUP, 0, 0, 0, 0, nullptr, nullptr)) return false;
        AddClipboardFormatListener(m_hWnd);
        icon_.cbSize = sizeof(icon_);
        icon_.hWnd = m_hWnd;
        icon_.uID = 1;
        icon_.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP;
        icon_.uCallbackMessage = trayEvent;
        icon_.hIcon = AfxGetApp()->LoadIcon(IDR_FORMULA);
        wcscpy_s(icon_.szTip, L"index — редактор формул");
        AddIcon(0, 0);
        return true;
    }

private:
    CMultiDocTemplate* documents_ = nullptr;
    NOTIFYICONDATA icon_{};

    afx_msg LRESULT AddIcon(WPARAM, LPARAM)
    {
        Shell_NotifyIcon(NIM_ADD, &icon_);
        return 0;
    }
    afx_msg LRESULT NewFormula(WPARAM, LPARAM)
    {
        if (auto* doc = documents_->OpenDocumentFile(nullptr, FALSE, TRUE)) {
            auto pos = doc->GetFirstViewPosition();
            if (pos) doc->GetNextView(pos)->GetParentFrame()->SetForegroundWindow();
        }
        return 0;
    }
    afx_msg LRESULT TrayEvent(WPARAM, LPARAM action)
    {
        if (action == WM_LBUTTONDBLCLK) return NewFormula(0, 0);
        if (action != WM_RBUTTONUP) return 0;
        CMenu menu;
        menu.CreatePopupMenu();
        menu.AppendMenu(MF_STRING, 1, L"&Новая формула");
        menu.SetDefaultItem(1);
        menu.AppendMenu(MF_STRING, 2, L"&Выход из index");
        POINT where;
        GetCursorPos(&where);
        SetForegroundWindow();
        const auto choice = menu.TrackPopupMenu(TPM_RETURNCMD | TPM_RIGHTBUTTON,
            where.x, where.y, this);
        if (choice == 1) PostMessage(newFormula);
        else if (choice == 2) PostMessage(WM_CLOSE);
        else PostMessage(WM_NULL);
        return 0;
    }
    afx_msg void OnClose()
    {
        COleDataSource::FlushClipboard();
        if (!AfxOleCanExitApp() || documents_->GetFirstDocPosition()) {
            MessageBox(L"Закройте окна формул и завершите редактирование в Word.",
                       L"index", MB_ICONINFORMATION);
            return;
        }
        COleObjectFactory::RevokeAll();
        DestroyWindow();
    }
    unsigned clipboardRetries_ = 0;
    afx_msg LRESULT ClipboardUpdate(WPARAM, LPARAM)
    {
        // Let Word finish publishing its delayed formats before requesting storage.
        clipboardRetries_ = 5;
        SetTimer(1,40,nullptr);
        return 0;
    }
    afx_msg void OnTimer(UINT_PTR id)
    {
        KillTimer(id);
        try {
            if (!SupplyMathType() && clipboardRetries_) {
                --clipboardRetries_;
                SetTimer(1,40,nullptr);
            }
        } catch (const std::bad_alloc&) {
            // Optional format only. The original clipboard is still intact.
        }
    }
    afx_msg void OnDestroy()
    {
        RemoveClipboardFormatListener(m_hWnd);
        Shell_NotifyIcon(NIM_DELETE, &icon_);
        CWnd::OnDestroy();
        PostQuitMessage(0);
    }
    DECLARE_MESSAGE_MAP()
};

BEGIN_MESSAGE_MAP(BackgroundWindow, CWnd)
    ON_MESSAGE(WM_CLIPBOARDUPDATE, &BackgroundWindow::ClipboardUpdate)
    ON_WM_TIMER()
    ON_MESSAGE(newFormula, &BackgroundWindow::NewFormula)
    ON_MESSAGE(trayEvent, &BackgroundWindow::TrayEvent)
    ON_REGISTERED_MESSAGE(taskbarCreated, &BackgroundWindow::AddIcon)
    ON_WM_CLOSE()
    ON_WM_DESTROY()
END_MESSAGE_MAP()

class FormulaApp final : public CWinApp {
public:
    FormulaApp() : CWinApp(L"index") {}
    BOOL InitInstance() override
    {
        if (!CWinApp::InitInstance()) return FALSE;
        CString arg(m_lpCmdLine);
        arg.Trim().MakeLower();
        if (!arg.IsEmpty() && arg[0] == L'/') arg.SetAt(0, L'-');
        if (arg.Left(12) == L"-batch-size:") {
            const int size = _wtoi(arg.Mid(12));
            status_ = size > 0 && size <= 288 && AfxOleInit()
                ? Exchange::Convert(true, true, size) : ERROR_INVALID_PARAMETER;
            return FALSE;
        }
        if (arg == L"-to-index" || arg == L"-to-mathtype" || arg == L"-batch-to-index" || arg == L"-batch-to-mathtype") {
            status_ = AfxOleInit() ? Exchange::Convert(arg.Right(6) == L"-index", arg.Left(7) == L"-batch-") : ERROR_DLL_INIT_FAILED;
            return FALSE;
        }
        if (arg == L"-preferences") {
            if (!Profile::EnsurePreferences(Profile::PreferencesPath())) status_ = ERROR_WRITE_FAULT;
            return FALSE;
        }
        if (arg == L"-regserver" || arg == L"-unregserver") {
            status_ = RegisterFormula(arg == L"-unregserver");
            return FALSE;
        }
        const bool interactive = arg.IsEmpty();
        if (!interactive && arg != L"-embedding" && arg != L"-server" && arg != L"-quit") {
            status_ = ERROR_INVALID_PARAMETER;
            return FALSE;
        }
        // A read-only installation can still use the embedded profile.
        if (arg != L"-quit") Profile::EnsurePreferences(Profile::PreferencesPath());
        instance_ = CreateMutex(nullptr, TRUE, instanceName);
        if (!instance_) { status_ = GetLastError(); return FALSE; }
        if (GetLastError() == ERROR_ALREADY_EXISTS) {
            if (!interactive && arg != L"-quit") return FALSE;
            // A concurrent cold launch can own the mutex before its HWND exists.
            for (int attempt = 0; attempt < 150; ++attempt) {
                if (HWND hwnd = ::FindWindow(brokerClass, nullptr)) {
                    DWORD pid;
                    GetWindowThreadProcessId(hwnd, &pid);
                    AllowSetForegroundWindow(pid);
                    ::PostMessage(hwnd, interactive ? newFormula : WM_CLOSE, 0, 0);
                    return FALSE;
                }
                Sleep(20);
            }
            status_ = ERROR_TIMEOUT;
            return FALSE;
        }
        if (arg == L"-quit") return FALSE;
        if (arg != L"-embedding" && (status_ = RegisterFormula(false)) != ERROR_SUCCESS) {
            if (interactive) AfxMessageBox(L"Не удалось зарегистрировать объект index для Word.");
            return FALSE;
        }
        if (!AfxOleInit()) { status_ = ERROR_DLL_INIT_FAILED; return FALSE; }
        auto* documents = new CMultiDocTemplate(IDR_FORMULA, RUNTIME_CLASS(FormulaDoc),
            RUNTIME_CLASS(EditorFrame), RUNTIME_CLASS(EditorView));
        AddDocTemplate(documents);
        documents->SetServerInfo(IDR_FORMULA);
        // FALSE selects REGCLS_MULTIPLEUSE. All objects share this one STA.
        factory_.ConnectTemplate(formulaClass, documents, FALSE);
        if (!background_.Start(documents)) { status_ = ERROR_INVALID_WINDOW_HANDLE; return FALSE; }
        m_pMainWnd = &background_;
        AfxOleSetUserCtrl(TRUE);  // Keep the process after the last Word object is released.
        if (!factory_.Register()) {
            status_ = ERROR_APP_INIT_FAILURE;
            background_.DestroyWindow();
            return FALSE;
        }
        if (interactive) background_.PostMessage(newFormula);
        return TRUE;
    }

    int ExitInstance() override
    {
        if (instance_) CloseHandle(instance_);
        const int result = CWinApp::ExitInstance();
        return status_ ? status_ : result;
    }
private:
    HANDLE instance_ = nullptr;
    LSTATUS status_ = ERROR_SUCCESS;
    BackgroundWindow background_;
    COleTemplateServer factory_;
};

FormulaApp application;
}
