#include "FormulaDoc.h"
#include "Clipboard.h"
#include "Exchange.h"
#include "Registration.h"
#include <memory>

CLIPFORMAT FragmentFormat()
{
    static const auto format = CLIPFORMAT(::RegisterClipboardFormat(L"index.Fragment.1"));
    return format;
}

CLIPFORMAT MathTypeFormat()
{
    static const auto format = CLIPFORMAT(::RegisterClipboardFormat(L"MathType EF"));
    return format;
}

namespace {
CLIPFORMAT WordObjectFormat()
{
    static const auto format = CLIPFORMAT(::RegisterClipboardFormat(L"Embedded Object"));
    return format;
}

CLIPFORMAT EmbeddedFormat()
{
    static const auto format = CLIPFORMAT(::RegisterClipboardFormat(L"Embed Source"));
    return format;
}

// MathType 7 also embeds a complete MTEF payload in its WMF when the
// clipboard exposes only the drawing. Inspect records without playing them.
bool ReadDrawing(HGLOBAL handle, Mtef::Import& result)
{
    const auto* picture = static_cast<const METAFILEPICT*>(::GlobalLock(handle));
    if (!picture) return false;
    const auto image = picture->hMF;
    ::GlobalUnlock(handle);
    const auto size = ::GetMetaFileBitsEx(image,0,nullptr);
    if (size < 18 || size > 4*Mtef::maxBytes) return false;
    Mtef::Bytes bytes(size);
    if (::GetMetaFileBitsEx(image,size,bytes.data()) != size) return false;
    auto word = [&](size_t i) { return unsigned(bytes[i]) | (unsigned(bytes[i+1]) << 8); };
    auto dword = [&](size_t i) { return word(i) | (word(i+2) << 16); };
    for (size_t p = 18; p+6 <= size;) {
        const auto words = dword(p);
        if (words < 3 || words > (size-p)/2) return false;
        const size_t next = p+2*words;
        if (word(p+4) == META_ESCAPE && next-p >= 49 && word(p+6) == MFCOMMENT &&
            !memcmp(bytes.data()+p+10,"AppsMFCC",8) && word(p+18) == 1 &&
            !memcmp(bytes.data()+p+28,"Design Science, Inc.",21)) {
            const auto length = dword(p+20);
            if (length != dword(p+24) || length > next-p-49 || length+39 > word(p+8))
                result.error = L"В метафайле нет полной формулы MathType.";
            else result = Mtef::Read(std::span(bytes).subspan(p+49,length));
            return true;
        }
        p = next;
    }
    return false;
}

void Cache(COleDataSource& source, CLIPFORMAT format, const void* value, size_t bytes)
{
    if (!format) AfxThrowResourceException();
    auto memory = ::GlobalAlloc(GMEM_MOVEABLE, bytes);
    if (!memory) AfxThrowMemoryException();
    try {
        auto ptr = ::GlobalLock(memory);
        if (!ptr) AfxThrowMemoryException();
        memcpy(ptr, value, bytes);
        ::GlobalUnlock(memory);
        source.CacheGlobalData(format, memory);
    } catch (...) {
        ::GlobalFree(memory);
        throw;
    }
}

void CacheText(COleDataSource& source, CLIPFORMAT format, const std::wstring& text)
{
    Cache(source,format,text.c_str(),(text.size()+1)*sizeof(wchar_t));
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

void CacheMathType(COleDataSource& source, const Mtef::Bytes& bytes)
{
    if (!bytes.empty()) Cache(source,MathTypeFormat(),bytes.data(),bytes.size());
}

bool ReadWordObject(Mtef::Import& result)
{
    return IsClipboardFormatAvailable(WordObjectFormat()) &&
           Exchange::ReadObject(GetClipboardData(WordObjectFormat()),result);
}

// Keep Word's delayed formats and ownership, including the original OLE object.
bool SupplyMathType()
{
    if (!IsClipboardFormatAvailable(WordObjectFormat()) || IsClipboardFormatAvailable(MathTypeFormat())) return true;
    if (!OpenClipboard(nullptr)) return false;
    struct Close { ~Close() { CloseClipboard(); } } close;
    if (IsClipboardFormatAvailable(MathTypeFormat()) || !IsClipboardFormatAvailable(WordObjectFormat())) return true;
    const auto descriptor = GetClipboardData(RegisterClipboardFormat(L"Object Descriptor"));
    if (!descriptor || GlobalSize(descriptor) < sizeof(OBJECTDESCRIPTOR)) return true;
    auto info = static_cast<const OBJECTDESCRIPTOR*>(GlobalLock(descriptor));
    if (!info) return true;
    const bool index = info->clsid == formulaClass;
    GlobalUnlock(descriptor);
    if (!index) return true;
    Mtef::Import object;
    if (!Exchange::ReadObject(GetClipboardData(WordObjectFormat()),object,true) || !object.error.empty()) return true;
    const auto ef = Mtef::Write(object.data);
    if (ef.bytes.empty()) return true;
    auto memory = GlobalAlloc(GMEM_MOVEABLE,ef.bytes.size());
    if (!memory) return true;
    if (auto ptr = GlobalLock(memory)) {
        memcpy(ptr,ef.bytes.data(),ef.bytes.size());
        GlobalUnlock(memory);
        if (SetClipboardData(MathTypeFormat(),memory)) return true;
    }
    GlobalFree(memory);
    return true;
}

bool CanPasteFormula()
{
    return ::IsClipboardFormatAvailable(WordObjectFormat()) || ::IsClipboardFormatAvailable(CF_UNICODETEXT) ||
           ::IsClipboardFormatAvailable(FragmentFormat()) ||
           ::IsClipboardFormatAvailable(MathTypeFormat()) || ::IsClipboardFormatAvailable(EmbeddedFormat()) ||
           ::IsClipboardFormatAvailable(CF_METAFILEPICT);
}

bool ReadMathType(Mtef::Import& result)
{
    COleDataObject source;
    if (!source.AttachClipboard()) return false;
    STGMEDIUM data{};
    if (::IsClipboardFormatAvailable(MathTypeFormat())) {
        FORMATETC ef{MathTypeFormat(),nullptr,DVASPECT_CONTENT,-1,TYMED_HGLOBAL};
        if (source.GetData(ef.cfFormat,&data,&ef)) {
            const auto ptr = static_cast<const uint8_t*>(::GlobalLock(data.hGlobal));
            if (ptr) {
                result = Mtef::Read({ptr,::GlobalSize(data.hGlobal)});
                ::GlobalUnlock(data.hGlobal);
            } else result.error = L"Не удалось прочитать формулу MathType.";
            ::ReleaseStgMedium(&data);
            return true;
        }
    }
    FORMATETC storage{EmbeddedFormat(),nullptr,DVASPECT_CONTENT,-1,TYMED_ISTORAGE};
    if (::IsClipboardFormatAvailable(EmbeddedFormat()) && source.GetData(storage.cfFormat,&data,&storage)) {
        const bool found = Exchange::ReadNative(data.pstg,result);
        ::ReleaseStgMedium(&data);
        if (found) return true;
    }
    FORMATETC view{CF_METAFILEPICT,nullptr,DVASPECT_CONTENT,-1,TYMED_MFPICT};
    if (!::IsClipboardFormatAvailable(CF_METAFILEPICT) || !source.GetData(view.cfFormat,&data,&view)) return false;
    const bool found = ReadDrawing(data.hMetaFilePict,result);
    ::ReleaseStgMedium(&data);
    return found;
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
            const auto mt = Mtef::Write(data);
            if (!mt.error.empty()) {
                const auto message = mt.error + L"\n\nСкопировать только для index, Word и текстовых приложений?";
                if (GetFirstFrame()->MessageBox(message.c_str(),L"index — MathType",
                    MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2) != IDYES) {
                    busy_ = false;
                    return false;
                }
            }
            Snapshot snapshot(saved_, data);
            GetEmbeddedItem()->GetClipboardData(source.get(), FALSE);
            CacheMathType(*source,mt.bytes);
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
