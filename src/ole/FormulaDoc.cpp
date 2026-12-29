#include "FormulaDoc.h"
#include "res/resource.h"
#include <algorithm>
#include <afxdlgs.h>
#include <wrl/client.h>

IMPLEMENT_DYNCREATE(FormulaDoc, COleServerDoc)
BEGIN_MESSAGE_MAP(FormulaDoc, COleServerDoc)
    ON_COMMAND(ID_FILE_OPEN, &FormulaDoc::OpenFileWindow)
    ON_COMMAND(ID_FILE_SAVE_AS, &FormulaDoc::SaveAsFile)
    ON_COMMAND(ID_FORMULA_SAVE, &FormulaDoc::SaveToWord)
    ON_COMMAND(ID_FORMULA_CANCEL, &FormulaDoc::Cancel)
    ON_UPDATE_COMMAND_UI(ID_FORMULA_SAVE, &FormulaDoc::UpdateFileCommand)
    ON_UPDATE_COMMAND_UI(ID_FORMULA_CANCEL, &FormulaDoc::UpdateFileCommand)
    ON_COMMAND(ID_FORMULA_COPY_OBJECT, &FormulaDoc::CopyObject)
    ON_COMMAND(ID_FORMULA_HELP, &FormulaDoc::Help)
END_MESSAGE_MAP()

BOOL FormulaDoc::OnNewDocument()
{
    filePath_.Empty();
    saved_ = {};
    saved_.profile = Profile::ForNew();
    draft_.LoadData(saved_);
    return COleServerDoc::OnNewDocument();
}

void FormulaDoc::Serialize(CArchive& ar)
{
    if (ar.IsStoring()) {
        const auto contents = saved_.Contents();
        ar.Write(contents.data(), static_cast<UINT>(contents.size() * sizeof(wchar_t)));
        return;
    }

    const auto bytes = ar.GetFile()->GetLength();
    if (bytes % sizeof(wchar_t) || bytes > FormulaData::maxContents * sizeof(wchar_t))
        AfxThrowArchiveException(CArchiveException::badSchema);
    std::wstring contents(static_cast<size_t>(bytes / sizeof(wchar_t)), 0);
    if (ar.Read(contents.data(), static_cast<UINT>(bytes)) != bytes)
        AfxThrowArchiveException(CArchiveException::endOfFile);
    auto data = FormulaData::ReadContents(contents);
    if (!data) AfxThrowArchiveException(CArchiveException::badSchema);
    saved_ = *data;
    draft_.LoadData(std::move(*data));
}

bool FormulaDoc::Commit()
{
    if (busy_ || !IsEmbedded()) return false;
    if (!m_lpClientSite) {
        GetFirstFrame()->MessageBox(L"Нет связи с Word. Скопируйте формулу через Ctrl+Shift+C.",
                                    L"index", MB_ICONWARNING);
        return false;
    }
    if (std::none_of(draft_.Text().begin(), draft_.Text().end(), [](wchar_t c) { return c > L' '; })) {
        GetFirstFrame()->MessageBox(L"Введите формулу.", L"index", MB_ICONINFORMATION);
        return false;
    }
    busy_ = true;
    bool ok = false;
    const auto previous = saved_;
    saved_ = draft_.Data();
    try {
        SetModifiedFlag(TRUE);
        UpdateAllItems(nullptr);
        ok = OnUpdateDocument() != FALSE;
    } catch (CException* e) {
        e->Delete();
        GetFirstFrame()->MessageBox(L"Не удалось передать формулу. Повторите попытку.",
                                    L"index", MB_ICONERROR);
    }
    if (!ok) {
        saved_ = previous;
        SetModifiedFlag(FALSE);
        UpdateAllItems(nullptr);
    }
    busy_ = false;
    return ok;
}

namespace {
constexpr wchar_t fileFilter[] = L"Формула index (*.index)|*.index||";
}

void FormulaDoc::OpenFileWindow()
{
    CFileDialog dialog(TRUE, L"index", nullptr, OFN_FILEMUSTEXIST | OFN_NOCHANGEDIR, fileFilter, GetFirstFrame());
    if (busy_ || dialog.DoModal() != IDOK) return;
    try {
        CFile file(dialog.GetPathName(), CFile::modeRead | CFile::shareDenyWrite);
        auto length = file.GetLength();
        if (length % 2 || length > FormulaData::maxContents * 2)
            AfxThrowArchiveException(CArchiveException::badSchema);
        std::wstring bytes(size_t(length / 2), 0);
        auto data = file.Read(bytes.data(), UINT(length)) == length ? FormulaData::ReadContents(bytes) : std::nullopt;
        if (!data) AfxThrowArchiveException(CArchiveException::badSchema);
        auto* doc = static_cast<FormulaDoc*>(GetDocTemplate()->OpenDocumentFile(nullptr, FALSE, TRUE));
        if (!doc) return;
        doc->filePath_ = dialog.GetPathName();
        doc->SetTitle(dialog.GetFileName());
        doc->saved_ = *data;
        doc->draft_.LoadData(std::move(*data));
        doc->UpdateAllViews(nullptr);
    } catch (CException* e) {
        e->Delete();
        GetFirstFrame()->MessageBox(L"Не удалось прочитать файл формулы index.", L"index", MB_ICONWARNING);
    }
}

void FormulaDoc::SaveAsFile() { WriteFileCopy(true); }

void FormulaDoc::WriteFileCopy(bool choose)
{
    if (busy_) return;
    CString path = filePath_;
    if (path.IsEmpty() || choose) {
        CFileDialog dialog(FALSE, L"index", path, OFN_OVERWRITEPROMPT | OFN_NOCHANGEDIR, fileFilter, GetFirstFrame());
        if (dialog.DoModal() != IDOK) return;
        path = dialog.GetPathName();
    }
    wchar_t temp[MAX_PATH]{};
    try {
        CString folder = path.Left(path.ReverseFind(L'\\') + 1);
        if (!GetTempFileNameW(folder, L"idx", 0, temp)) AfxThrowFileException(CFileException::accessDenied);
        CFile file(temp, CFile::modeWrite | CFile::shareExclusive);
        const auto contents = draft_.Data().Contents();
        file.Write(contents.data(), UINT(contents.size() * sizeof(wchar_t)));
        file.Close();
        if (!MoveFileExW(temp, path, MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH))
            AfxThrowFileException(CFileException::accessDenied);
        if (!IsEmbedded()) {
            filePath_ = path;
            SetTitle(path.Mid(path.ReverseFind(L'\\') + 1));
            saved_ = draft_.Data();
        }
    } catch (CException* e) {
        e->Delete();
        if (*temp) DeleteFileW(temp);
        GetFirstFrame()->MessageBox(L"Не удалось сохранить формулу. Проверьте путь и права записи.", L"index", MB_ICONERROR);
    }
}

void FormulaDoc::SaveToWord()
{
    if (busy_) return;
    if (!IsEmbedded()) { WriteFileCopy(false); return; }
    // MFC skips IOleClientSite::SaveObject during a cross-thread SendMessage.
    if (InSendMessage()) {
        GetFirstFrame()->PostMessage(WM_COMMAND, ID_FORMULA_SAVE);
        return;
    }
    Commit();
}

void FormulaDoc::UpdateFileCommand(CCmdUI* ui)
{
    if (ui->m_nID == ID_FORMULA_SAVE) {
        ui->SetText(IsEmbedded() ? L"&Обновить в Word\tCtrl+S" : L"&Сохранить\tCtrl+S");
        ui->Enable(!busy_);
    }
    else ui->SetText(IsEmbedded() ? L"&Закрыть без изменений" : L"&Закрыть\tAlt+F4");
}

namespace {
constexpr wchar_t tagPopupName[] = L"index.TagPopup.68D31A42";

HWND WordFrame(IOleClientSite* site)
{
    Microsoft::WRL::ComPtr<IOleWindow> window;
    HWND child = nullptr;
    if (!site || FAILED(site->QueryInterface(IID_PPV_ARGS(&window))) ||
        FAILED(window->GetWindow(&child)) || !child) return nullptr;
    const HWND frame = ::GetAncestor(child, GA_ROOT);
    wchar_t name[32]{};
    return ::GetClassName(frame, name, 32) && wcscmp(name, L"OpusApp") == 0 ? frame : nullptr;
}

// Word can restore a background container to its pre-snap rectangle on
// OLE close. Hand focus back before MFC sends the close notifications.
void ActivateWord(HWND frame, HWND editor)
{
    if (!::IsWindowVisible(frame) || !::IsWindowEnabled(frame) || ::IsIconic(frame) ||
        ::GetForegroundWindow() != editor ||
        !::SetForegroundWindow(frame)) return;

    // Activation crosses UI threads. A successful SetForegroundWindow can
    // precede the actual switch. Bound the wait if Word is busy.
    const auto start = ::GetTickCount64();
    do {
        if (!::SendMessageTimeout(frame, WM_NULL, 0, 0, SMTO_ABORTIFHUNG, 50, nullptr)) break;
        if (::GetForegroundWindow() == frame) break;
        ::Sleep(5);
    } while (::GetTickCount64() - start < 200);
}
}

void FormulaDoc::TrackTagPopup()
{
    // The add-in sets this property solely around the new object's DoVerb.
    // Do not infer the target from an editor's name, process or lifetime.
    const HWND frame = WordFrame(m_lpClientSite);
    if (frame) tagPopup_ = static_cast<HWND>(::GetPropW(frame, tagPopupName));
}

void FormulaDoc::OnCloseDocument()
{
    HWND popup = nullptr;
    bool active = false;
    if (m_bCntrVisible && m_lpClientSite && IsEmbedded()) {
        const auto* first = GetFirstFrame();
        const HWND editor = first ? first->GetSafeHwnd() : nullptr;
        active = editor && editor == ::GetForegroundWindow();
        const HWND frame = (active || tagPopup_) ? WordFrame(m_lpClientSite) : nullptr;
        if (frame && tagPopup_ && ::GetWindow(tagPopup_, GW_OWNER) == frame &&
            ::IsWindowVisible(tagPopup_)) popup = tagPopup_;
        if (frame && active && (popup || ::IsWindowArranged(frame))) ActivateWord(frame, editor);
    }
    COleServerDoc::OnCloseDocument();
    // MFC has released the document. Use only captured values from here on.
    if (popup) ::PostMessageW(popup, ::RegisterWindowMessageW(tagPopupName), active, 0);
}

void FormulaDoc::Cancel()
{
    if (busy_) return;
    if (!IsEmbedded()) {
        GetFirstFrame()->PostMessage(WM_CLOSE);
        return;
    }
    SetModifiedFlag(FALSE);
    OnCloseDocument();
}

BOOL FormulaDoc::SaveModified()
{
    if (busy_) return FALSE;
    if (!IsEmbedded()) {
        return GetFirstFrame()->MessageBox(draft_.Data() == saved_ ? L"Закрыть окно формулы?" :
                                          L"Закрыть формулу без сохранения изменений?", L"index",
                                          MB_YESNO | MB_ICONQUESTION | MB_DEFBUTTON2) == IDYES;
    }
    if (draft_.Data() == saved_) return TRUE;
    if (InSendMessage()) {
        GetFirstFrame()->PostMessage(WM_CLOSE);
        return FALSE;
    }
    return Commit();
}

void FormulaDoc::CopyObject()
{
    Copy(draft_.Data());
}

void FormulaDoc::Help()
{
    GetFirstFrame()->MessageBox(
        L"Выберите палитру и знак или шаблон. Выделение попадёт в первое поле шаблона.\n"
        L"Дважды щёлкните по стилю, размеру или масштабу внизу окна для настройки.\n"
        L"Двойной щелчок по тексту выделяет строку внутри текущего поля.\n"
        L"Перетащите выделение в другое поле или на строку. Esc отменяет перенос.\n"
        L"Стиль и размер действуют на выделение или на последующий ввод.\n"
        L"Наведите на ячейку, чтобы увидеть название и сочетание клавиш внизу окна.\n"
        L"Ctrl++ — математика. Ctrl+Shift++ / Ctrl+Shift+− — масштаб. Ctrl+Пробел — тонкий пробел.\n"
        L"Ctrl+B, Ctrl+U, Ctrl+Alt+U — стиль на один знак.\n"
        L"Ctrl+G, затем латинская буква — греческий символ.\n"
        L"Ctrl+F — дробь. Ctrl+R — корень. Ctrl+I — интеграл. Ctrl+9 — скобки.\n"
        L"Ctrl+M, N — создать матрицу. Ctrl+M, C — изменить её. Остальные команды в меню «Матрица».\n"
        L"Ctrl+K, затем → — стрелка. Ctrl+T, затем S — сумма. Esc отменяет ожидание.\n"
        L"Ctrl+H / Ctrl+L — открыть верхний / нижний индекс или поместить туда выделение.\n"
        L"Ctrl+J — оба индекса. Tab / Shift+Tab — следующее / предыдущее поле.\n"
        L"В конце индекса → возвращает на строку. Щёлкните по индексу для правки.\n"
        L"Backspace после шаблона или в начале поля выделяет шаблон, повторное нажатие удаляет.\n"
        L"В начале одного из двух индексов выделяется только этот индекс.\n\n"
        L"Enter — новая строка. Home / End — начало / конец текущей строки.\n\n"
        L"Ctrl+Alt+V — ввести LaTeX с предпросмотром. Ctrl+Enter — вставить.\n"
        L"Ctrl+Alt+C — скопировать выделение или всю формулу как LaTeX.\n\n"
        L"Ctrl+C копирует выделение или всю формулу для index, Word и MathType.\n"
        L"Ctrl+V вставляет фрагмент из index или MathType.\n"
        L"Ctrl+Shift+C копирует всё. В отдельном окне Ctrl+Enter тоже копирует всё.\n"
        L"В Word выберите «Вставка → Объект → index — формула» или дважды щёлкните по формуле.\n"
        L"Ctrl+S обновляет формулу в Word и оставляет окно открытым.\n"
        L"При закрытии окна правки передаются в Word автоматически.\n\n"
        L"После закрытия окон редактор остаётся в области уведомлений.",
        L"index", MB_OK | MB_ICONINFORMATION);
}
