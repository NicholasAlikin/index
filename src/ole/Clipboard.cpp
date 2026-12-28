#include "FormulaDoc.h"
#include "Clipboard.h"
#include <memory>

CLIPFORMAT FragmentFormat()
{
    static const auto format = CLIPFORMAT(::RegisterClipboardFormat(L"index.Fragment.1"));
    return format;
}

namespace {
void CacheText(COleDataSource& source, CLIPFORMAT format, const std::wstring& text)
{
    if (!format) AfxThrowResourceException();
    const auto bytes = (text.size() + 1) * sizeof(wchar_t);
    auto memory = ::GlobalAlloc(GMEM_MOVEABLE, bytes);
    if (!memory) AfxThrowMemoryException();
    try {
        auto ptr = ::GlobalLock(memory);
        if (!ptr) AfxThrowMemoryException();
        memcpy(ptr, text.c_str(), bytes);
        ::GlobalUnlock(memory);
        source.CacheGlobalData(format, memory);
    } catch (...) {
        ::GlobalFree(memory);
        throw;
    }
}

// COleServerItem reads Saved() while serializing the object and drawing
// its preview. Always put back the original, even on a failed allocation.
struct Snapshot {
    FormulaData& saved;
    FormulaData& copy;
    Snapshot(FormulaData& original, FormulaData& data) : saved(original), copy(data) { std::swap(saved, copy); }
    ~Snapshot() { std::swap(saved, copy); }
};
}

void CacheFragment(COleDataSource& source, const FormulaData& data, const std::wstring& latex)
{
    const auto meta = data.Metadata();
    std::wstring block{wchar_t(data.text.size()), wchar_t(meta.size())};
    CacheText(source, FragmentFormat(), block + data.text + meta);
    if (!latex.empty()) return CacheText(source, CF_UNICODETEXT, latex);

    std::wstring plain;
    for (const auto c : Formula::Linear(data)) {
        if (c == L'\n') plain += L'\r';
        plain += c;
    }
    CacheText(source, CF_UNICODETEXT, plain);
}

bool ReadFragment(HGLOBAL block, FormulaData& data)
{
    if (!block) return false;
    const auto units = ::GlobalSize(block) / sizeof(wchar_t);
    auto* p = static_cast<const wchar_t*>(::GlobalLock(block));
    if (!p) return false;
    bool ok = false;
    if (units >= 2 && p[0] && p[0] <= Formula::maxUnits && p[1] <= FormulaData::maxMetadata &&
        2u + p[0] + p[1] <= units) {
        data.text.assign(p + 2, p[0]);
        ok = data.ReadMetadata({p + 2 + p[0], p[1]});
    }
    ::GlobalUnlock(block);
    return ok;
}

bool FormulaDoc::Copy(FormulaData data, const std::wstring& latex)
{
    if (busy_ || data.text.empty()) return false;
    busy_ = true;
    bool ok = false;
    try {
        auto source = std::make_unique<COleDataSource>();
        // For LaTeX, external applications should paste text, even in Word.
        if (latex.empty()) {
            Snapshot snapshot(saved_, data);
            GetEmbeddedItem()->GetClipboardData(source.get(), FALSE);
        }
        CacheFragment(*source, data, latex);
        source->SetClipboard();
        source.release(); // SetClipboard transfers ownership to OLE.
        if (latex.empty() && !IsEmbedded() && data == draft_.Data()) saved_ = std::move(data);
        ok = true;
    } catch (CException* e) {
        e->Delete();
    } catch (const std::bad_alloc&) {
        ok = false;
    }
    busy_ = false;
    if (!ok) GetFirstFrame()->MessageBox(L"Не удалось скопировать формулу. Повторите попытку.",
                                        L"index", MB_ICONWARNING);
    return ok;
}
