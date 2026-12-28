#include "Styles.h"
#include "res/resource.h"
#include <algorithm>
#include <charconv>
#include <cmath>
#include <filesystem>
#include <fstream>
#include <windows.h>
#include <shlobj.h>

namespace {
using namespace std::literals;
constexpr std::wstring_view fontKeys[] = {L"Text", L"Function", L"Variable", L"LCGreek", L"UCGreek",
    L"Symbol", L"Vector", L"Number", L"MTExtra", L"User1", L"User2"};
constexpr std::wstring_view sizeKeys[] = {L"Full", L"Script", L"ScriptScript", L"Symbol",
    L"SubSymbol", L"User1", L"User2", L"SmallLargeIncr"};
constexpr auto greekLower = L"αβχδεφγηιϕκλμνοπθρστυϖωξψζ"sv;
constexpr auto greekUpper = L"ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ"sv;

std::wstring_view trim(std::wstring_view s)
{
    const auto start = s.find_first_not_of(L" \t\r");
    return start == s.npos ? std::wstring_view{} : s.substr(start, s.find_last_not_of(L" \t\r") - start + 1);
}

bool equal(std::wstring_view a, std::wstring_view b)
{
    return a.size() == b.size() && !_wcsnicmp(a.data(), b.data(), a.size());
}

bool parseFont(std::wstring_view value, FontStyle& font)
{
    auto pos = value.find(L',');
    font.name = trim(value.substr(0, pos));
    while (pos != value.npos) {
        value.remove_prefix(pos + 1);
        pos = value.find(L',');
        const auto token = trim(value.substr(0, pos));
        if (equal(token, L"B")) font.bold = true;
        else if (equal(token, L"I")) font.italic = true;
        else return false;
    }
    return font.Valid();
}

bool parseSize(std::wstring_view value, SizeValue& result)
{
    const auto pos = value.find_first_not_of(L"0123456789.,");
    if (pos == value.npos) return false;
    const auto number = ParseDecimal(value.substr(0, pos));
    if (!number) return false;
    for (int i = 0; i <= static_cast<int>(Unit::Inch); ++i) {
        const auto unit = static_cast<Unit>(i);
        if (equal(trim(value.substr(pos)), UnitName(unit))) {
            result = {*number, unit};
            return true;
        }
    }
    return false;
}

std::wstring decode(std::string_view bytes, UINT page)
{
    const auto length = static_cast<int>(bytes.size());
    const int n = MultiByteToWideChar(page, MB_ERR_INVALID_CHARS, bytes.data(), length, nullptr, 0);
    std::wstring result(n, 0);
    if (n) MultiByteToWideChar(page, MB_ERR_INVALID_CHARS, bytes.data(), length, result.data(), n);
    return result;
}

std::string encode(const std::wstring& s, UINT page)
{
    const int length = static_cast<int>(s.size());
    const int n = WideCharToMultiByte(page, 0, s.data(), length, nullptr, 0, nullptr, nullptr);
    std::string result(n, 0);
    if (n) WideCharToMultiByte(page, 0, s.data(), length, result.data(), n, nullptr, nullptr);
    return result;
}
}

const wchar_t* StyleName(Style style)
{
    static constexpr const wchar_t* names[] = {L"Математика", L"Текст", L"Функция", L"Переменная",
        L"Греческий", L"Прописной греческий", L"Символ", L"Вектор-матрица", L"Число", L"Спецсимвол",
        L"Пользователя 1", L"Пользователя 2", L"Другой", L"Смешанный"};
    return names[static_cast<int>(style)];
}

const wchar_t* SizeName(SizeKind size)
{
    static constexpr const wchar_t* names[] = {L"Авто", L"Обычный", L"Индекс", L"Малый индекс",
        L"Символ", L"Малый символ", L"Пользователя 1", L"Пользователя 2", L"Другой", L"Смешанный"};
    return names[static_cast<int>(size)];
}

const wchar_t* UnitName(Unit unit)
{
    static constexpr const wchar_t* names[] = {L"pt", L"%", L"mm", L"cm", L"in"};
    return names[static_cast<int>(unit)];
}

std::wstring Decimal(double value)
{
    char buffer[48];
    auto end = std::to_chars(buffer, buffer + sizeof(buffer), value, std::chars_format::fixed, 4).ptr;
    while (end > buffer && end[-1] == '0') --end;
    if (end > buffer && end[-1] == '.') --end;
    return {buffer, end};
}

std::optional<double> ParseDecimal(std::wstring_view value)
{
    value = trim(value);
    if (value.empty() || value.size() > 16 || value.find_first_not_of(L"0123456789.,") != value.npos) return {};
    std::string s;
    for (const auto c : value) s += c == ',' ? '.' : static_cast<char>(c);
    double result = 0;
    const auto end = s.data() + s.size();
    const auto parsed = std::from_chars(s.data(), end, result);
    if (parsed.ec != std::errc{} || parsed.ptr != end || result > 10000) return {};
    return std::round(result * 10000) / 10000;
}

bool FontStyle::Valid() const
{
    return !name.empty() && name.size() < LF_FACESIZE && trim(name) == name &&
        name.find_first_of(L",;=") == name.npos &&
        std::none_of(name.begin(), name.end(), [](wchar_t c) { return c < L' ' || (c >= 0xd800 && c <= 0xdfff); });
}

double SizeValue::Points(double full) const
{
    switch (unit) {
    case Unit::Percent: return full * value / 100;
    case Unit::Mm: return value * 72 / 25.4;
    case Unit::Cm: return value * 72 / 2.54;
    case Unit::Inch: return value * 72;
    default: return value;
    }
}

SizeKind LevelSize(int depth)
{
    return !depth ? SizeKind::Full : depth == 1 ? SizeKind::Script : SizeKind::ScriptScript;
}

double Profile::Points(const Mark& mark, int depth) const
{
    const auto size = mark.size == SizeKind::Auto ? LevelSize(depth) : mark.size;
    if (size == SizeKind::Other) return mark.hundredths / 100.;
    return sizes[static_cast<int>(size) - 1].Points(Full());
}

bool Profile::ValidSizes() const
{
    if (sizes[0].unit == Unit::Percent) return false;
    for (int i = 0; i < sizeCount; ++i) {
        const auto points = sizes[i].Points(Full());
        if (!(points >= (i == sizeCount - 1 ? .01 : 1.) && points <= 144.)) return false;
    }
    return true;
}

const Profile& Profile::Factory()
{
    static const Profile profile = [] {
        auto module = GetModuleHandle(nullptr);
        auto resource = FindResource(module, MAKEINTRESOURCE(IDR_TENSOR14), RT_RCDATA);
        auto data = static_cast<const char*>(LockResource(LoadResource(module, resource)));
        return Parse(decode({data, SizeofResource(module, resource)}, CP_UTF8)).value();
    }();
    return profile;
}

std::optional<Profile> Profile::Parse(std::wstring_view eqp)
{
    if (eqp.empty() || eqp.size() > maxLength || eqp.find(L'\0') != eqp.npos) return {};
    Profile result;
    std::wstring_view section;
    bool spacing = false;
    while (!eqp.empty()) {
        const auto end = eqp.find(L'\n');
        const auto line = trim(eqp.substr(0, end));
        eqp.remove_prefix(end == eqp.npos ? eqp.size() : end + 1);
        if (line.empty() || line.front() == L';') continue;
        if (line.front() == L'[') {
            if (line.back() != L']') return {};
            section = trim(line.substr(1, line.size() - 2));
            if (equal(section, L"Styles") || equal(section, L"Sizes")) continue;
            spacing |= equal(section, L"Spacing");
            result.rest.append(line).append(L"\r\n");
            continue;
        }
        const auto sep = line.find('=');
        if (section.empty() || sep == line.npos) return {};
        const auto key = trim(line.substr(0, sep));
        const auto raw = line.substr(sep + 1);
        const auto value = trim(raw.substr(0, raw.find(L';')));
        if (equal(section, L"Styles")) {
            int i = 0;
            while (i < fontCount && !equal(key, fontKeys[i])) ++i;
            if (i == fontCount) result.extraStyles.append(line).append(L"\r\n");
            else if (!result.fonts[i].name.empty() || !parseFont(value, result.fonts[i])) return {};
        } else if (equal(section, L"Sizes")) {
            int i = 0;
            while (i < sizeCount && !equal(key, sizeKeys[i])) ++i;
            if (i == sizeCount) result.extraSizes.append(line).append(L"\r\n");
            else if (result.sizes[i].value || !parseSize(value, result.sizes[i]) || !result.sizes[i].value) return {};
        } else {
            if (equal(section, L"Spacing")) {
                auto* field = equal(key, L"SuperscriptHeight") ? &result.upper :
                    equal(key, L"SubscriptDepth") ? &result.lower : equal(key, L"SubSupGap") ? &result.gap :
                    equal(key, L"LineSpacing") ? &result.lineSpacing :
                    equal(key, L"OperSpacing") ? &result.operatorSpacing : nullptr;
                SizeValue n;
                if (field && parseSize(value, n) && n.unit == Unit::Percent && n.value <= 200) *field = n.value;
                auto* matrix = equal(key, L"MatrixRowSpacing") ? &result.matrixRowSpacing :
                    equal(key, L"MatrixColSpacing") ? &result.matrixColSpacing :
                    equal(key, L"MatrixLineThick") ? &result.matrixLineThick : nullptr;
                if (matrix && parseSize(value, n) &&
                    (n.unit == Unit::Percent ? n.value <= 1000 : n.Points(0) <= 144)) *matrix = n;
            }
            result.rest.append(line).append(L"\r\n");
        }
    }
    for (auto& font : result.fonts) if (font.name.empty()) return {};
    if (!result.ValidSizes()) return {};
    if (!spacing) result.rest.append(Factory().rest);
    if (result.rest.size() + result.extraStyles.size() + result.extraSizes.size() > maxLength - 1024) return {};
    return result;
}

std::wstring Profile::Eqp() const
{
    std::wstring result = L"; MathType INI v1: Equation Preferences\r\n\r\n[Styles]\r\n";
    // Preserve the order used in the installed MathType EQP profiles.
    for (const int i : {0, 1, 2, 3, 4, 5, 6, 7, 9, 10, 8}) {
        const auto& f = fonts[i];
        result.append(fontKeys[i]).append(L"=").append(f.name);
        if (f.bold) result += L",B";
        if (f.italic) result += L",I";
        result += L"\r\n";
    }
    result += extraStyles;
    result += L"\r\n[Sizes]\r\n";
    for (int i = 0; i < sizeCount; ++i) {
        result.append(sizeKeys[i]).append(L"=").append(Decimal(sizes[i].value)).append(L" ")
              .append(UnitName(sizes[i].unit)).append(L"\r\n");
    }
    return result + extraSizes + L"\r\n" + rest;
}

std::optional<Profile> Profile::Read(const std::wstring& path)
{
    std::ifstream input(std::filesystem::path(path), std::ios::binary | std::ios::ate);
    const std::streamoff n = input.tellg();
    if (n <= 0 || n > maxLength * 4) return {};
    std::string data(static_cast<size_t>(n), 0);
    if (!input.seekg(0).read(data.data(), n)) return {};
    if (data.starts_with("\xff\xfe")) {
        if (n % 2) return {};
        std::wstring wide((data.size() - 2) / 2, 0);
        memcpy(wide.data(), data.data() + 2, data.size() - 2);
        return Parse(wide);
    }
    if (data.starts_with("\xef\xbb\xbf")) return Parse(decode(data.substr(3), CP_UTF8));
    auto wide = decode(data, CP_UTF8);
    return Parse(wide.empty() ? decode(data, CP_ACP) : wide);
}

bool Profile::Write(const std::wstring& path, bool replace) const
{
    if (path.empty()) return false;
    const auto wide = Eqp();
    auto bytes = encode(wide, CP_ACP);
    if (decode(bytes, CP_ACP) != wide) bytes = "\xef\xbb\xbf" + encode(wide, CP_UTF8);
    const auto temp = path + L"." + std::to_wstring(GetCurrentProcessId()) + L".tmp";
    HANDLE file = CreateFile(temp.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (file == INVALID_HANDLE_VALUE) return false;
    DWORD written = 0;
    const bool success = WriteFile(file, bytes.data(), static_cast<DWORD>(bytes.size()), &written, nullptr)
        && written == bytes.size();
    CloseHandle(file);
    const DWORD flags = MOVEFILE_WRITE_THROUGH | (replace ? MOVEFILE_REPLACE_EXISTING : 0);
    if (success && MoveFileEx(temp.c_str(), path.c_str(), flags)) return true;
    DeleteFile(temp.c_str());
    return false;
}

std::wstring Profile::PreferencesPath()
{
    wchar_t exe[MAX_PATH];
    const auto length = GetModuleFileName(nullptr, exe, MAX_PATH);
    if (!length || length >= MAX_PATH) return {};
    return (std::filesystem::path(exe).parent_path() / L"Preferences").wstring();
}

bool Profile::EnsurePreferences(const std::wstring& directory)
{
    namespace fs = std::filesystem;
    if (directory.empty()) return false;
    std::error_code error;
    fs::create_directories(directory, error);
    if (error) return false;
    bool complete = true;
    for (int size : {10, 12, 14}) {
        const auto file = fs::path(directory) / (L"Times+Symbol+Tensor " + std::to_wstring(size) + L".eqp");
        if (fs::is_regular_file(file, error)) continue;
        auto profile = Factory();
        profile.sizes[0] = {double(size)};
        // A concurrent first launch or user edit must never be overwritten.
        if (!profile.Write(file.wstring(), false) && !fs::is_regular_file(file, error)) complete = false;
    }
    return complete;
}

std::wstring Profile::DefaultPath()
{
    wchar_t path[MAX_PATH];
    if (FAILED(SHGetFolderPath(nullptr, CSIDL_APPDATA, nullptr, SHGFP_TYPE_CURRENT, path))) return {};
    return std::wstring(path) + L"\\index\\Default.eqp";
}

Profile Profile::ForNew()
{
    return Read(DefaultPath()).value_or(Factory());
}

wchar_t GreekLetter(wchar_t c)
{
    if (c >= 'A' && c <= 'Z') return greekUpper[c - 'A'];
    if (c >= 'a' && c <= 'z') return greekLower[c - 'a'];
    return c;
}

// Symbol and MT Extra encode their glyphs in the Windows symbol range.
// Translate only after resolving an actual symbol face.
wchar_t SymbolCode(wchar_t c, bool extra)
{
    if (c >= 0xf020 && c <= 0xf0ff) return c;
    if (extra) {
        constexpr auto chars = L"≪≫≜∐℧⋯⋮⋰⋱∥∵∡∢△□▭▱↗↙↘↖↦○⊙ℏℓ∓∘ℝℤℂℚℕ"
                               L"≺≻⊲⊳≃≙≐ƛ⋂⋃⤢⤡↕⇕⇄⥂⥄⇌⟦⟧"sv;
        constexpr auto codes = L"=?@CJLMNOPQRSVWXYZ[]^adehlmo\xa1\xa2\xa3\xa4\xa5"
                               L"pf<>;ABDIU\\_bc\x80\x81\x82\x83\xa7\xa8"sv;
        static_assert(chars.size() == codes.size());
        const auto i = chars.find(c);
        if (i != chars.npos) return 0xf000 + codes[i];
    } else {
        // Symbol's f is the straight phi, j the open phi. Keyboard order is independent.
        if (c == L'φ') return 0xf06a;
        if (c == L'ϕ') return 0xf066;
        if (c == L'∆') return 0xf044;
        if (c == L'Ω') return 0xf057;
        if (c == L'∋') return 0xf027;
        if (c == L'↵') return 0xf0bf;
        const auto lo = greekLower.find(c), up = greekUpper.find(c);
        if (lo != greekLower.npos) return static_cast<wchar_t>(0xf061 + lo);
        if (up != greekUpper.npos) return static_cast<wchar_t>(0xf041 + up);
        constexpr auto chars = L"∀∃∗−≅∴⊥∼ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…"
                               L"ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇∏√⋅¬∧∨⇔⇐⇑⇒⇓◊⟨∑⟩∫·"sv;
        constexpr auto codes = L"\x22\x24\x2a\x2d\x40\x5c\x5e\x7e\xa1\xa2\xa3\xa4\xa5\xa6\xa7\xa8\xa9\xaa\xab\xac\xad\xae\xaf"
                               L"\xb0\xb1\xb2\xb3\xb4\xb5\xb6\xb7\xb8\xb9\xba\xbb\xbc"
                               L"\xc0\xc1\xc2\xc3\xc4\xc5\xc6\xc7\xc8\xc9\xca\xcb\xcc\xcd\xce\xcf"
                               L"\xd0\xd1\xd5\xd6\xd7\xd8\xd9\xda\xdb\xdc\xdd\xde\xdf\xe0\xe1\xe5\xf1\xf2\xd7"sv;
        static_assert(chars.size() == codes.size());
        const auto i = chars.find(c);
        if (i != chars.npos) return 0xf000 + codes[i];
    }
    return c >= 32 && c <= 126 ? 0xf000 + c : 0;
}

std::vector<Style> ResolveStyles(std::wstring_view text, const std::vector<Mark>& marks)
{
    constexpr auto functions = L" sin cos tan cot tg ctg sec csc arcsin arccos arctan arctg arccot "
        L"sinh cosh tanh coth sh ch th ln lg log exp lim min max mod det dim gcd sup inf arg ker deg Pr Re Im "sv;
    std::vector<Style> result(text.size());
    auto latin = [](wchar_t c) { return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z'); };
    for (size_t i = 0; i < text.size(); ++i) {
        const auto c = text[i];
        auto style = marks[i].style;
        if (style == Style::Math && latin(c)) {
            const size_t start = i;
            while (i + 1 < text.size() && marks[i + 1].style == Style::Math && latin(text[i + 1])) ++i;
            const auto word = L" " + std::wstring(text.substr(start, i - start + 1)) + L" ";
            std::fill(result.begin() + start, result.begin() + i + 1,
                      functions.find(word) != functions.npos ? Style::Function : Style::Variable);
            continue;
        }
        if (style == Style::Greek || (style == Style::Math && c >= 0x370 && c <= 0x3ff)) {
            const auto g = GreekLetter(c);
            style = IsCharUpperW(g) ? Style::UpperGreek : Style::Greek;
        } else if (style == Style::Math) {
            if (c >= '0' && c <= '9') style = Style::Number;
            else if (c > 127 && SymbolCode(c, true)) style = Style::Extra;
            else if (c > 127 && (SymbolCode(c, false) || L"ℙÅℇℯ"sv.find(c) != std::wstring_view::npos))
                style = Style::Symbol;
            else if (c == L'†') style = Style::Function;
            else if (c >= 0xd800 && c <= 0xdfff) style = Style::Text;
            else if (IsCharAlphaW(c)) style = Style::Variable;
            else if (c == L' ' || c == L'.' || c == L',' || c == L'"' || c == L'\'') style = Style::Text;
            else style = Style::Symbol;
        }
        result[i] = style;
    }
    return result;
}
