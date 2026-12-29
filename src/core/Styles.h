#pragma once

#include "Matrix.h"
#include <array>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

// The numeric values are also used in INDX 1.
enum class Style { Math, Text, Function, Variable, Greek, UpperGreek, Symbol, Vector,
                   Number, Extra, User1, User2, Other, Mixed };
enum class SizeKind { Auto, Full, Script, ScriptScript, Symbol, SubSymbol, User1, User2, Other, Mixed };
enum class Unit { Pt, Percent, Mm, Cm, Inch };

struct FontStyle {
    std::wstring name;
    bool bold = false, italic = false;
    auto operator<=>(const FontStyle&) const = default;
    bool Valid() const;
};

struct SizeValue {
    double value = 0;
    Unit unit = Unit::Pt;
    double Points(double full) const;
    bool operator==(const SizeValue&) const = default;
};

enum class FenceAlign { Symmetric, Fit, Center };
enum class RowAlign { Left, Center, Right };

struct Mark {
    Style style = Style::Math;
    FontStyle custom;
    SizeKind size = SizeKind::Auto;
    int hundredths = 0; // explicit point size for SizeKind::Other
    MatrixMark matrix; // only on Tpl::matrix
    FenceAlign fenceAlign = FenceAlign::Symmetric; // opening fence token
    RowAlign alignment = RowAlign::Left; // ending separator or close of a field
    bool operator==(const Mark&) const = default;
};

struct Profile {
    static constexpr int fontCount = 11, sizeCount = 8, maxLength = 16384;
    std::array<FontStyle, fontCount> fonts;
    std::array<SizeValue, sizeCount> sizes{};
    double upper = 45, lower = 25, gap = 8;
    double lineSpacing = 150, operatorSpacing = 100;
    SizeValue matrixRowSpacing{150, Unit::Percent}, matrixColSpacing{100, Unit::Percent},
              matrixLineThick{5, Unit::Percent};
    std::wstring rest; // spacing and unedited EQP settings
    std::wstring extraStyles, extraSizes;

    const FontStyle& Font(Style style) const { return fonts[static_cast<int>(style) - 1]; }
    double Full() const { return sizes[0].Points(0); }
    double Points(const Mark& mark, int depth) const;
    bool ValidSizes() const;
    bool operator==(const Profile&) const = default;

    static const Profile& Factory();
    static std::optional<Profile> Parse(std::wstring_view eqp);
    std::wstring Eqp() const;
    static std::optional<Profile> Read(const std::wstring& path);
    bool Write(const std::wstring& path, bool replace = true) const;
    static std::wstring PreferencesPath();
    static bool EnsurePreferences(const std::wstring& directory);
    static std::wstring DefaultPath();
    static Profile ForNew();
};

const wchar_t* StyleName(Style style);
const wchar_t* SizeName(SizeKind size);
const wchar_t* UnitName(Unit unit);
std::wstring Decimal(double value);
std::optional<double> ParseDecimal(std::wstring_view value);
SizeKind LevelSize(int depth);
wchar_t GreekLetter(wchar_t c);
wchar_t SymbolCode(wchar_t c, bool extra);
std::vector<Style> ResolveStyles(std::wstring_view text, const std::vector<Mark>& marks);
