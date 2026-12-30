#include "Registration.h"
#include "Exchange.h"
#include "render/Output.h"
#include <afxole.h>
#include <atlbase.h>
#include <algorithm>

namespace Exchange {
namespace {
using Mtef::Bytes;
using std::wstring;
constexpr CLSID mathType = {0x0002ce03,0,0,{0xc0,0,0,0,0,0,0,0x46}};
constexpr size_t limit = 4*1024*1024;

Bytes stream(IStorage* storage, const wchar_t* name)
{
    CComPtr<IStream> input;
    STATSTG stat{};
    if (FAILED(storage->OpenStream(name,nullptr,STGM_READ|STGM_SHARE_EXCLUSIVE,0,&input)) ||
        FAILED(input->Stat(&stat,STATFLAG_NONAME)) || stat.cbSize.QuadPart > limit) return {};
    Bytes data(stat.cbSize.LowPart);
    ULONG read = 0;
    if (input->Read(data.data(),stat.cbSize.LowPart,&read) != S_OK || read != data.size()) return {};
    return data;
}

void check(bool success, const wchar_t* message = L"Ошибка обмена объектами OLE.")
{
    if (!success) throw wstring(message);
}

struct Preview {
    SIZE size{};
    Bytes wmf;
    void read(HMETAFILE picture)
    {
        const auto count = GetMetaFileBitsEx(picture,0,nullptr);
        if (!count || count > limit) return;
        wmf.resize(count);
        if (GetMetaFileBitsEx(picture,count,wmf.data()) != count) wmf.clear();
    }
};

Preview makeIndex(IStorage* output, const FormulaData& formula)
{
    auto contents = formula.Contents();
    CComPtr<IStream> target;
    check(SUCCEEDED(WriteClassStg(output,formulaClass)) &&
          SUCCEEDED(WriteFmtUserTypeStg(output,0,const_cast<wchar_t*>(L"index — формула"))) &&
          SUCCEEDED(output->CreateStream(L"Contents",STGM_WRITE|STGM_SHARE_EXCLUSIVE,0,0,&target)));
    ULONG written = 0;
    const auto length = ULONG(contents.size()*sizeof(wchar_t));
    check(SUCCEEDED(target->Write(contents.data(),length,&written)) && written == length);
    const auto layout = Render::Layout(formula);
    Preview result;
    result.size = Render::Extent(layout);
    auto dc = CreateMetaFileW(nullptr);
    check(dc != nullptr);
    const bool drawn = Render::DrawWmf(dc,layout);
    const auto image = CloseMetaFile(dc);
    if (image) {
        if (drawn) result.read(image);
        DeleteMetaFile(image);
    }
    return result;
}

std::optional<FormulaData> readIndex(IStorage* input)
{
    CLSID cls{};
    if (FAILED(ReadClassStg(input,&cls)) || cls != formulaClass) return {};
    const auto raw = stream(input,L"Contents");
    if (raw.empty() || raw.size()%2 || raw.size() > FormulaData::maxContents*2) return {};
    wstring contents(raw.size()/2,L'\0');
    memcpy(contents.data(),raw.data(),raw.size());
    return FormulaData::ReadContents(contents);
}

Preview makeMathType(IStorage* input, IStorage* output)
{
    const auto formula = readIndex(input);
    check(formula.has_value(),L"Не удалось прочитать формулу index.");
    const auto ef = Mtef::Write(*formula);
    if (!ef.error.empty()) throw ef.error;

    // Never activate a class supplied by an input file. Only a fresh
    // Equation.DSMT4 receives our own validated MTEF.
    CComPtr<IPersistStorage> persist;
    check(SUCCEEDED(persist.CoCreateInstance(mathType,nullptr,CLSCTX_LOCAL_SERVER)),
          L"Для экспорта установите настольный MathType.");
    CComQIPtr<IDataObject> object(persist);
    CComQIPtr<IOleObject> ole(persist);
    check(ole && object && SUCCEEDED(persist->InitNew(output)));
    FORMATETC efFormat{CLIPFORMAT(RegisterClipboardFormatW(L"MathType EF")),nullptr,DVASPECT_CONTENT,-1,TYMED_HGLOBAL};
    STGMEDIUM packet{};
    packet.tymed = TYMED_HGLOBAL;
    packet.hGlobal = GlobalAlloc(GMEM_MOVEABLE,ef.bytes.size());
    auto ptr = GlobalLock(packet.hGlobal);
    if (ptr) {
        memcpy(ptr,ef.bytes.data(),ef.bytes.size());
        GlobalUnlock(packet.hGlobal);
    }
    const auto hr = ptr ? object->SetData(&efFormat,&packet,FALSE) : E_OUTOFMEMORY;
    ReleaseStgMedium(&packet);
    check(SUCCEEDED(hr),L"MathType не принял формулу.");
    check(SUCCEEDED(OleSave(persist,output,TRUE)) && SUCCEEDED(persist->SaveCompleted(nullptr)));
    FORMATETC view{CF_METAFILEPICT,nullptr,DVASPECT_CONTENT,-1,TYMED_MFPICT};
    STGMEDIUM data{};
    check(SUCCEEDED(object->GetData(&view,&data)));
    Preview result;
    if (const auto p = static_cast<METAFILEPICT*>(GlobalLock(data.hMetaFilePict))) {
        result.size = {p->xExt,p->yExt};
        result.read(p->hMF);
        GlobalUnlock(data.hMetaFilePict);
    }
    ReleaseStgMedium(&data);
    ole->Close(OLECLOSE_NOSAVE);
    // Fail before Word replaces the old object if this installation
    // substituted a character or changed a template while saving.
    persist.Release();
    object.Release();
    ole.Release();
    Mtef::Import stored;
    check(ReadNative(output,stored),L"MathType не сохранил встроенную формулу.");
    if (!stored.error.empty()) throw stored.error;
    const auto expected = Mtef::Read(ef.bytes);
    if (!expected.error.empty() || stored.data.text != expected.data.text)
        throw wstring(L"MathType изменил содержимое формулы. Исходная формула оставлена без изменений.\n") +
            Formula::Linear(*formula).substr(0,200) + L"\n→ " + Formula::Linear(stored.data).substr(0,200);
    return result;
}

void send(DWORD handle, const void* data, DWORD size)
{
    DWORD sent = 0;
    check(WriteFile(GetStdHandle(handle),data,size,&sent,nullptr) && sent == size);
}

// In batch mode each storage is prefixed by its byte count. EOF is only
// valid between requests. The ordinary one-object mode still reads to EOF.
bool transfer(bool toIndex, bool batch, int halfPoints)
{
    HANDLE input = GetStdHandle(STD_INPUT_HANDLE);
    DWORD remaining = MAXDWORD;
    if (batch) {
        DWORD received = 0;
        while (received < sizeof(remaining)) {
            DWORD n = 0;
            if (!ReadFile(input,reinterpret_cast<BYTE*>(&remaining)+received,
                          DWORD(sizeof(remaining))-received,&n,nullptr) || !n) {
                if (!received) return false;
                throw wstring(L"Неполный заголовок объекта OLE.");
            }
            received += n;
        }
        check(remaining && remaining <= limit);
    }
    CComPtr<ILockBytes> src, dst;
    CComPtr<IStorage> source, output;
    check(SUCCEEDED(CreateILockBytesOnHGlobal(nullptr,TRUE,&src)) &&
          SUCCEEDED(CreateILockBytesOnHGlobal(nullptr,TRUE,&dst)));
    ULARGE_INTEGER pos{};
    DWORD count = 0;
    BYTE block[8192];
    while (remaining && ReadFile(input,block,(std::min)(remaining,DWORD(sizeof(block))),&count,nullptr) && count) {
        ULONG written = 0;
        check(pos.QuadPart+count <= limit && SUCCEEDED(src->WriteAt(pos,block,count,&written)) && written == count);
        pos.QuadPart += count;
        remaining -= count;
    }
    check(!batch || !remaining);
    check(SUCCEEDED(StgOpenStorageOnILockBytes(src,nullptr,STGM_READ|STGM_SHARE_EXCLUSIVE,nullptr,0,&source)) &&
          SUCCEEDED(StgCreateDocfileOnILockBytes(dst,STGM_CREATE|STGM_READWRITE|STGM_SHARE_EXCLUSIVE,0,&output)));
    Preview preview;
    if (halfPoints) {
        auto formula = readIndex(source);
        check(formula.has_value(), L"Не удалось прочитать формулу index.");
        formula->profile.sizes[0] = {halfPoints / 2.0, Unit::Pt};
        check(formula->profile.ValidSizes(), L"Размер выходит за пределы профиля формулы index.");
        preview = makeIndex(output,*formula);
    } else if (toIndex) {
        Mtef::Import mt;
        check(ReadNative(source,mt),L"Выберите встроенную формулу MathType.");
        if (!mt.error.empty()) throw mt.error;
        preview = makeIndex(output,mt.data);
    } else {
        preview = makeMathType(source,output);
    }
    check(!preview.wmf.empty() && preview.size.cx > 0 && preview.size.cy > 0,
          L"Не удалось получить изображение формулы.");
    check(SUCCEEDED(output->Commit(STGC_DEFAULT)));
    output.Release();
    STATSTG stat{};
    check(SUCCEEDED(dst->Stat(&stat,STATFLAG_NONAME)) && stat.cbSize.QuadPart <= limit);
    Bytes binary(stat.cbSize.LowPart);
    ULONG read = 0;
    check(SUCCEEDED(dst->ReadAt({},binary.data(),DWORD(binary.size()),&read)) && read == binary.size());
    // Four little-endian 32-bit words, then the compound file and WMF.
    const DWORD header[]{DWORD(preview.size.cx), DWORD(preview.size.cy),read,DWORD(preview.wmf.size())};
    send(STD_OUTPUT_HANDLE,header,sizeof(header));
    send(STD_OUTPUT_HANDLE,binary.data(),read);
    send(STD_OUTPUT_HANDLE,preview.wmf.data(),DWORD(preview.wmf.size()));
    return true;
}
}

bool ReadObject(HGLOBAL block, Mtef::Import& result, bool indexOnly)
{
    if (!block || !GlobalSize(block) || GlobalSize(block) > limit) return false;
    CComPtr<ILockBytes> bytes;
    CComPtr<IStorage> storage;
    CLSID cls{};
    if (FAILED(CreateILockBytesOnHGlobal(block,FALSE,&bytes)) ||
        FAILED(StgOpenStorageOnILockBytes(bytes,nullptr,STGM_READ|STGM_SHARE_EXCLUSIVE,nullptr,0,&storage)) ||
        FAILED(ReadClassStg(storage,&cls))) return false;
    if (cls != formulaClass) return !indexOnly && ReadNative(storage,result);
    if (auto data = readIndex(storage)) result.data = std::move(*data);
    else result.error = L"Не удалось прочитать формулу index.";
    return true;
}

bool ReadNative(IStorage* storage, Mtef::Import& result)
{
    CLSID cls{};
    if (!storage || FAILED(ReadClassStg(storage,&cls)) || cls != mathType) return false;
    const auto bytes = stream(storage,L"Equation Native");
    result.error = L"Поврежден поток Equation Native объекта MathType.";
    if (bytes.size() >= 28) {
        WORD header = 0;
        DWORD length = 0;
        memcpy(&header,bytes.data(),2);
        memcpy(&length,bytes.data()+8,4);
        if (header == 28 && length && length <= bytes.size()-header)
            result = Mtef::Read(std::span(bytes).subspan(header,length));
    }
    return true;
}

int Convert(bool toIndex, bool batch, int halfPoints)
{
    wstring error = L"Не удалось преобразовать формулу.";
    try {
        while (transfer(toIndex,batch,halfPoints) && batch) {}
        return 0;
    } catch (const wstring& why) { error = why; }
      catch (CException* e) { e->Delete(); }
      catch (const std::exception&) {}
    DWORD sent = 0;
    WriteFile(GetStdHandle(STD_ERROR_HANDLE),error.data(),DWORD(error.size()*sizeof(wchar_t)),&sent,nullptr);
    return ERROR_INVALID_DATA;
}
}
