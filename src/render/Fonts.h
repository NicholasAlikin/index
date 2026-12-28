#pragma once
#include "layout/Metrics.h"
#include <dwrite.h>
#include <wrl/client.h>

namespace Render {
class Fonts final : public FontSource {
public:
    Fonts();
    Face Resolve(const FontStyle& style, char32_t& scalar) override;
    Face Find(const FontStyle& style);
private:
    Microsoft::WRL::ComPtr<IDWriteFactory> factory_;
    Microsoft::WRL::ComPtr<IDWriteFontCollection> collection_;
    Microsoft::WRL::ComPtr<IDWriteTextAnalyzer> analyzer_;
    std::map<FontStyle, Face> cache_;
};
Fonts& SystemFonts();
IDWriteFontFace* Native(const Face& face);
}
