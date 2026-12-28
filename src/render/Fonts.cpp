#include "Fonts.h"
#include "MathTable.h"
#include <stdexcept>

namespace Render {
using Microsoft::WRL::ComPtr;
namespace {
void Check(HRESULT hr)
{
    if (FAILED(hr)) throw std::runtime_error("DirectWrite failure");
}

struct FontTable {
    IDWriteFontFace* face;
    void* context = nullptr;
    BOOL exists = FALSE;
    ~FontTable() { if (exists) face->ReleaseFontTable(context); }
};

class DirectFace final : public Typeface {
public:
    DirectFace(IDWriteFont& font, IDWriteTextAnalyzer* analyzer, const FontStyle& requested)
        : analyzer_(analyzer)
    {
        style = requested;
        Check(font.CreateFontFace(&font_));
        DWRITE_FONT_METRICS metrics{};
        font_->GetMetrics(&metrics);
        units = metrics.designUnitsPerEm;
        if (!units) throw std::runtime_error("Invalid unitsPerEm");
        FontTable table{font_.Get()};
        const void* data = nullptr;
        UINT32 length = 0;
        const auto hr = font_->TryGetFontTable(DWRITE_MAKE_OPENTYPE_TAG('M','A','T','H'),
                                               &data, &length, &table.context, &table.exists);
        if (SUCCEEDED(hr) && table.exists && data)
            math = ReadMathTable({static_cast<const uint8_t*>(data), length}, font_->GetGlyphCount());
        if (!math && (table.exists || requested.name == L"Cambria Math"))
            OutputDebugStringW(L"index: MATH unavailable, using base glyphs and default spacing.\n");
    }
    GlyphId Index(char32_t scalar) const override
    {
        const UINT32 code = scalar;
        GlyphId id = 0;
        return SUCCEEDED(font_->GetGlyphIndices(&code, 1, &id)) ? id : 0;
    }
    GlyphMetrics Metrics(GlyphId glyph, double em) const override
    {
        DWRITE_GLYPH_METRICS m{};
        Check(font_->GetDesignGlyphMetrics(&glyph, 1, &m));
        const double k = em / units;
        return {k * m.advanceWidth, {k * m.leftSideBearing, k * (m.topSideBearing - m.verticalOriginY),
            k * (double(m.advanceWidth) - m.rightSideBearing),
            k * (double(m.advanceHeight) - m.bottomSideBearing - m.verticalOriginY)}};
    }
    Glyphs Shape(std::wstring_view text, double em) const override
    {
        const UINT32 length = static_cast<UINT32>(text.size()), capacity = 3 * length + 16;
        Glyphs g;
        g.ids.resize(capacity);
        g.clusters.resize(length);
        std::vector<DWRITE_SHAPING_TEXT_PROPERTIES> chars(length);
        std::vector<DWRITE_SHAPING_GLYPH_PROPERTIES> props(capacity);
        DWRITE_SCRIPT_ANALYSIS script{}; // LTR mathematical runs
        UINT32 count = 0;
        Check(analyzer_->GetGlyphs(text.data(), length, font_.Get(), FALSE, FALSE, &script, L"en-us",
              nullptr, nullptr, nullptr, 0, capacity, g.clusters.data(), chars.data(), g.ids.data(),
              props.data(), &count));
        g.ids.resize(count);
        g.advances.resize(count);
        std::vector<DWRITE_GLYPH_OFFSET> offsets(count);
        Check(analyzer_->GetGlyphPlacements(text.data(), g.clusters.data(), chars.data(), length,
              g.ids.data(), props.data(), count, font_.Get(), static_cast<float>(em), FALSE, FALSE,
              &script, L"en-us", nullptr, nullptr, 0, g.advances.data(), offsets.data()));
        for (auto v : offsets) g.offsets.push_back({v.advanceOffset, -v.ascenderOffset});
        return g;
    }
    ComPtr<IDWriteFontFace> font_;
private:
    ComPtr<IDWriteTextAnalyzer> analyzer_;
};
}

IDWriteFontFace* Native(const Face& face)
{
    return static_cast<const DirectFace&>(*face).font_.Get();
}

Fonts::Fonts()
{
    Check(DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory),
                               reinterpret_cast<IUnknown**>(factory_.GetAddressOf())));
    Check(factory_->GetSystemFontCollection(&collection_));
    Check(factory_->CreateTextAnalyzer(&analyzer_));
}

Face Fonts::Find(const FontStyle& style)
{
    if (auto i = cache_.find(style); i != cache_.end()) return i->second;
    UINT32 index = 0;
    BOOL exists = FALSE;
    Check(collection_->FindFamilyName(style.name.c_str(), &index, &exists));
    Face result;
    if (exists) {
        ComPtr<IDWriteFontFamily> family;
        ComPtr<IDWriteFont> font;
        Check(collection_->GetFontFamily(index, &family));
        Check(family->GetFirstMatchingFont(style.bold ? DWRITE_FONT_WEIGHT_BOLD : DWRITE_FONT_WEIGHT_NORMAL,
            DWRITE_FONT_STRETCH_NORMAL, style.italic ? DWRITE_FONT_STYLE_ITALIC : DWRITE_FONT_STYLE_NORMAL, &font));
        result = std::make_shared<DirectFace>(*font.Get(), analyzer_.Get(), style);
    }
    if (cache_.size() >= 256) cache_.clear();
    cache_.emplace(style, result);
    return result;
}

Face Fonts::Resolve(const FontStyle& style, char32_t& scalar)
{
    if (auto font = Find(style)) {
        auto code = scalar;
        if (Native(font)->IsSymbolFont() && code <= 0xffff &&
            (!_wcsicmp(style.name.c_str(), L"Symbol") || !_wcsicmp(style.name.c_str(), L"MT Extra")))
            code = SymbolCode(static_cast<wchar_t>(scalar), !_wcsicmp(style.name.c_str(), L"MT Extra"));
        if (code && font->Index(code)) {
            scalar = code;
            return font;
        }
    }
    if (style.name == L"Cambria Math")
        OutputDebugStringW(L"index: Cambria Math glyph unavailable, substituting a Unicode face.\n");
    // MT Extra encodes unequal-length harpoon pairs in the Windows symbol
    // range. Preserve the direction of both barbs if the face is unavailable.
    if (scalar == 0xf084 || scalar == 0xf085) scalar = U'⇌';
    const bool math = scalar >= 0x2000;
    for (auto family : {math ? L"Cambria Math" : L"Cambria", L"Segoe UI Symbol",
                        L"Cambria Math", L"Segoe UI Emoji", L"Arial", L"Microsoft YaHei"}) {
        auto font = Find({family, style.bold, style.italic});
        if (font && font->Index(scalar)) return font;
    }
    OutputDebugStringW(L"index: glyph unavailable, using replacement character.\n");
    scalar = 0xfffd;
    if (auto font = Find({L"Segoe UI"})) return font;
    throw std::runtime_error("No usable font");
}

Fonts& SystemFonts()
{
    static Fonts fonts;
    return fonts;
}
}
