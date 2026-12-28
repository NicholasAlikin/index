#include <windows.h>
#include <ole2.h>
#include <atlbase.h>
#include <cstdio>
#include <string>
#include <vector>

// Exercise the same OLE data object as CopyToClipboard without touching the
// user's clipboard. WordSmoke supplies a storage from its own new DOCX.
#define CHECK(expr) do { if (!(expr)) { std::fprintf(stderr, "%d: %s\n", __LINE__, #expr); return 1; } } while (0)

static std::string contents(IStorage* storage)
{
    CComPtr<IStream> stream;
    STATSTG stat{};
    if (FAILED(storage->OpenStream(L"Contents", nullptr, STGM_READ | STGM_SHARE_EXCLUSIVE, 0, &stream)) ||
        FAILED(stream->Stat(&stat, STATFLAG_NONAME)) || stat.cbSize.QuadPart > 256 * 1024) return {};
    std::string bytes(stat.cbSize.LowPart, 0);
    ULONG count = 0;
    if (stream->Read(bytes.data(), stat.cbSize.LowPart, &count) != S_OK || count != bytes.size()) return {};
    return bytes;
}

static int verify(const wchar_t* path, const wchar_t* expected)
{
    CLSID cls{}, actual{};
    CHECK(CLSIDFromString(expected, &cls) == S_OK);
    CComPtr<IStorage> source;
    CHECK(StgOpenStorage(path, nullptr, STGM_READ | STGM_SHARE_DENY_WRITE, nullptr, 0, &source) == S_OK);
    CHECK(ReadClassStg(source, &actual) == S_OK && actual == cls);
    const auto original = contents(source);
    CHECK(original.starts_with(std::string_view("INDX\x01\x00", 6)));

    CComPtr<IPersistStorage> persist;
    CHECK(persist.CoCreateInstance(cls, nullptr, CLSCTX_LOCAL_SERVER) == S_OK);
    CHECK(persist->Load(source) == S_OK);
    CComQIPtr<IOleObject> object(persist);
    CComHeapPtr<wchar_t> title;
    CHECK(object && object->GetUserType(USERCLASSTYPE_FULL, &title) == S_OK);
    CHECK(title && wcscmp(title, L"index — формула") == 0);
    SIZEL extent{};
    CHECK(object->GetExtent(DVASPECT_CONTENT, &extent) == S_OK);
    CComPtr<IDataObject> data;
    CHECK(object->GetClipboardData(0, &data) == S_OK);
    CHECK(object->Close(OLECLOSE_NOSAVE) == S_OK);
    object.Release();
    persist.Release();

    FORMATETC preview{CF_METAFILEPICT, nullptr, DVASPECT_CONTENT, -1, TYMED_MFPICT};
    STGMEDIUM medium{};
    CHECK(data->GetData(&preview, &medium) == S_OK);
    const bool metafile = medium.tymed == TYMED_MFPICT && medium.hMetaFilePict;
    CHECK(metafile);
    auto* picture = static_cast<METAFILEPICT*>(GlobalLock(medium.hMetaFilePict));
    CHECK(picture && picture->xExt == extent.cx && picture->yExt == extent.cy);
    std::vector<BYTE> wmf(GetMetaFileBitsEx(picture->hMF, 0, nullptr));
    CHECK(wmf.size() >= 62 && GetMetaFileBitsEx(picture->hMF, UINT(wmf.size()), wmf.data()) == wmf.size());
    // Two 22-byte META_ESCAPE records following the 18-byte WMF header.
    CHECK(!memcmp(wmf.data()+28, "MathType\0\0", 10) && !memcmp(wmf.data()+50, "indexBL1", 8));
    WORD delta{};
    DWORD fraction{};
    memcpy(&delta, wmf.data()+38, sizeof(delta));
    memcpy(&fraction, wmf.data()+58, sizeof(fraction));
    CHECK(fraction <= 1000000 && delta == 8 * long(0.5 + 2. * fraction / 1e6 * extent.cy * 72 / 2540));
    GlobalUnlock(medium.hMetaFilePict);
    ReleaseStgMedium(&medium);
    wchar_t flag[2]{};
    if (GetEnvironmentVariableW(L"INDEX_EXPERIMENT_EMF", flag, 2) == 1 && flag[0] == L'1') {
        FORMATETC enhanced{CF_ENHMETAFILE, nullptr, DVASPECT_CONTENT, -1, TYMED_ENHMF};
        medium = {};
        CHECK(data->GetData(&enhanced, &medium) == S_OK && medium.tymed == TYMED_ENHMF);
        const auto emf = medium.hEnhMetaFile;
        std::vector<BYTE> bytes(GetEnhMetaFileBits(emf, 0, nullptr));
        CHECK(!bytes.empty() && GetEnhMetaFileBits(emf, DWORD(bytes.size()), bytes.data()) == bytes.size());
        int curves = 0;
        for (size_t p = 0; p + 8 <= bytes.size();) {
            const auto* record = reinterpret_cast<const EMR*>(bytes.data() + p);
            CHECK(record->nSize >= 8 && record->nSize <= bytes.size() - p);
            if (record->iType == EMR_POLYBEZIERTO16 || record->iType == EMR_POLYBEZIERTO) ++curves;
            p += record->nSize;
        }
        ReleaseStgMedium(&medium);
        CHECK(curves > 0);
        std::printf("EMF via IDataObject: %zu bytes, %d Bezier records\n", bytes.size(), curves);
    }
    CComPtr<ILockBytes> bytes;
    CHECK(CreateILockBytesOnHGlobal(nullptr, TRUE, &bytes) == S_OK);
    CComPtr<IStorage> copy;
    CHECK(StgCreateDocfileOnILockBytes(bytes, STGM_READWRITE | STGM_CREATE | STGM_SHARE_EXCLUSIVE,
                                      0, &copy) == S_OK);
    CComPtr<IOleObject> pasted;
    CHECK(OleCreateFromData(data, IID_IOleObject, OLERENDER_DRAW, nullptr, nullptr, copy,
                            reinterpret_cast<void**>(&pasted)) == S_OK);
    CHECK(pasted->GetUserClassID(&actual) == S_OK && actual == cls);
    CHECK(pasted->Close(OLECLOSE_NOSAVE) == S_OK);
    CHECK(contents(copy) == original);
    std::printf("PASS: CLSID, display name, metafile, IDataObject copy, %zu identical INDX bytes\n", original.size());
    return 0;
}

int wmain(int argc, wchar_t** argv)
{
    if (argc != 3 || FAILED(OleInitialize(nullptr))) return 1;
    const int result = verify(argv[1], argv[2]);
    OleUninitialize();
    return result;
}
