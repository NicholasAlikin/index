#include "FormulaDoc.h"
#include "render/Output.h"

namespace {
class FormulaItem final : public COleServerItem {
public:
    explicit FormulaItem(FormulaDoc* doc) : COleServerItem(doc, TRUE)
    {
        // Opt-in comparison with Word's default WMF negotiation.
        wchar_t value[2]{};
        if (GetEnvironmentVariableW(L"INDEX_EXPERIMENT_EMF", value, 2) == 1 && value[0] == L'1') {
            FORMATETC format{CF_ENHMETAFILE, nullptr, DVASPECT_CONTENT, -1, TYMED_ENHMF};
            GetDataSource()->DelayRenderData(CF_ENHMETAFILE, &format);
        }
    }
    void Serialize(CArchive& ar) override { GetDocument()->Serialize(ar); }
    void OnShow() override
    {
        static_cast<FormulaDoc*>(GetDocument())->TrackTagPopup();
        OnOpen();
    }
    BOOL OnGetExtent(DVASPECT aspect, CSize& size) override
    {
        if (aspect != DVASPECT_CONTENT) return FALSE;
        size = Render::Extent(Presentation());
        return TRUE;
    }
    BOOL OnDraw(CDC* dc, CSize& size) override
    {
        const auto& layout = Presentation();
        size = Render::Extent(layout);
        return Render::DrawWmf(dc->GetSafeHdc(), layout);
    }
    BOOL OnRenderData(LPFORMATETC format, LPSTGMEDIUM medium) override
    {
        if (format->cfFormat != CF_ENHMETAFILE)
            return COleServerItem::OnRenderData(format, medium);
        if (format->dwAspect != DVASPECT_CONTENT || format->lindex != -1 ||
            !(format->tymed & TYMED_ENHMF) || medium->tymed != TYMED_NULL) return FALSE;
        auto emf = Render::EnhancedPreview(Presentation());
        if (!emf) return FALSE;
        medium->tymed = TYMED_ENHMF;
        medium->hEnhMetaFile = emf;
        medium->pUnkForRelease = nullptr;
        return TRUE;
    }
private:
    const FormulaLayout& Presentation()
    {
        const auto& value = static_cast<FormulaDoc*>(GetDocument())->Saved();
        if (!snapshot_ || *snapshot_ != value) {
            try {
                auto data = value;
                if (data.text.empty()) {
                    data.text = L"□";
                    data.marks.resize(1);
                    data.marks[0].style = Style::Text;
                }
                layout_ = Render::Layout(data);
                snapshot_ = value;
            } catch (const std::exception&) {
                AfxThrowResourceException();
            }
        }
        return layout_;
    }
    std::optional<FormulaData> snapshot_;
    FormulaLayout layout_;
};
}

COleServerItem* FormulaDoc::OnGetEmbeddedItem()
{
    return new FormulaItem(this);
}
