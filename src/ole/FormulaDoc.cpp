#include "FormulaDoc.h"
#include "res/resource.h"
#include <algorithm>

IMPLEMENT_DYNCREATE(FormulaDoc, COleServerDoc)
BEGIN_MESSAGE_MAP(FormulaDoc, COleServerDoc)
    ON_COMMAND(ID_FORMULA_SAVE, &FormulaDoc::SaveToWord)
    ON_COMMAND(ID_FORMULA_CANCEL, &FormulaDoc::Cancel)
    ON_UPDATE_COMMAND_UI(ID_FORMULA_SAVE, &FormulaDoc::UpdateFileCommand)
    ON_UPDATE_COMMAND_UI(ID_FORMULA_CANCEL, &FormulaDoc::UpdateFileCommand)
    ON_COMMAND(ID_FORMULA_COPY_OBJECT, &FormulaDoc::CopyObject)
    ON_COMMAND(ID_FORMULA_HELP, &FormulaDoc::Help)
END_MESSAGE_MAP()

BOOL FormulaDoc::OnNewDocument()
{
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

void FormulaDoc::SaveToWord()
{
    if (!IsEmbedded() || busy_) return;
    // MFC skips IOleClientSite::SaveObject during a cross-thread SendMessage.
    if (InSendMessage()) {
        GetFirstFrame()->PostMessage(WM_COMMAND, ID_FORMULA_SAVE);
        return;
    }
    Commit();
}

void FormulaDoc::UpdateFileCommand(CCmdUI* ui)
{
    if (ui->m_nID == ID_FORMULA_SAVE) ui->Enable(IsEmbedded() && !busy_);
    else ui->SetText(IsEmbedded() ? L"&Закрыть без изменений" : L"&Закрыть\tAlt+F4");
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
        return GetFirstFrame()->MessageBox(L"Закрыть окно создания формулы?", L"index",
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
        L"Выделите фрагмент, нажмите Ctrl+C и вставьте в Word через Ctrl+V.\n"
        L"Ctrl+Shift+C копирует всё. В отдельном окне Ctrl+Enter тоже копирует всё.\n"
        L"В Word выберите «Вставка → Объект → index — формула» или дважды щёлкните по формуле.\n"
        L"Ctrl+S обновляет формулу в Word и оставляет окно открытым.\n"
        L"При закрытии окна правки передаются в Word автоматически.\n\n"
        L"После закрытия окон редактор остаётся в области уведомлений.",
        L"index", MB_OK | MB_ICONINFORMATION);
}
