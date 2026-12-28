#include "Registration.h"
#include <atlbase.h>

namespace {
// Word looks for the Equation. prefix before reading a WMF baseline.
// Both names refer to our own CLSID and the same INDX storage.
constexpr auto progId = L"Equation.index.1";
constexpr auto legacyId = L"index.Equation.1";
constexpr auto displayName = L"index — формула";

bool matches(HKEY root, const CString& path, const CString& expected)
{
    wchar_t current[1024]{};
    DWORD length = sizeof(current);
    return RegGetValue(root, path, nullptr, RRF_RT_REG_SZ, nullptr, current, &length)
        == ERROR_SUCCESS && expected.CompareNoCase(current) == 0;
}
}

LSTATUS RegisterFormula(bool remove)
{
    wchar_t exe[MAX_PATH];
    const DWORD length = GetModuleFileName(nullptr, exe, MAX_PATH);
    if (!length || length >= MAX_PATH) return ERROR_BAD_PATHNAME;
    const CString command = L"\"" + CString(exe) + L"\"";
    wchar_t guid[40];
    StringFromGUID2(formulaClass, guid, _countof(guid));
    const CString cls = CString(L"CLSID\\") + guid;
    const CString prog(progId);
    const CString legacy(legacyId);
    ATL::CRegKey root;
    LSTATUS result = root.Open(HKEY_CURRENT_USER, L"Software\\Classes", KEY_READ | KEY_WRITE);
    if (result != ERROR_SUCCESS) return result;

    if (remove) {
        // A newer build may have moved the registration to another executable.
        if (!matches(root, cls + L"\\LocalServer32", command) ||
            !matches(root, prog + L"\\CLSID", guid)) return ERROR_NOT_OWNER;
        if (matches(root, legacy + L"\\CLSID", guid)) {
            result = root.RecurseDeleteKey(legacyId);
            if (result != ERROR_SUCCESS) return result;
        }
        result = root.RecurseDeleteKey(prog);
        return result == ERROR_SUCCESS ? root.RecurseDeleteKey(cls) : result;
    }

    const struct { CString path, value; } entries[] = {
        {cls, displayName},
        {cls + L"\\ProgID", prog},
        {cls + L"\\LocalServer32", command},
        {cls + L"\\InprocHandler32", L"ole32.dll"},
        {cls + L"\\DefaultIcon", command + L",0"},
        {cls + L"\\Verb\\0", L"&Изменить,0,2"},
        {cls + L"\\AuxUserType\\2", L"Формула"},
        {cls + L"\\AuxUserType\\3", L"index"},
        {cls + L"\\MiscStatus", L"32"},
        {cls + L"\\Insertable", L""},
        {legacyId, displayName},
        {legacy + L"\\CLSID", guid},
        {prog, displayName},
        {prog + L"\\CLSID", guid},
        {prog + L"\\Insertable", L""},
    };
    for (const auto& entry : entries) {
        if (matches(root, entry.path, entry.value)) continue;
        ATL::CRegKey key;
        result = key.Create(root, entry.path, nullptr, REG_OPTION_NON_VOLATILE, KEY_WRITE);
        if (result == ERROR_SUCCESS) result = key.SetStringValue(nullptr, entry.value);
        if (result != ERROR_SUCCESS) return result;
    }
    // Keep only one entry in Insert Object after an upgrade.
    if (matches(root, legacy + L"\\Insertable", L""))
        return root.DeleteSubKey(legacy + L"\\Insertable");
    return ERROR_SUCCESS;
}
