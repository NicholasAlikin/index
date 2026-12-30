#include "render/Fonts.h"
#include "core/Mtef.h"
#include "render/MathTable.h"
#include "render/Output.h"
#include <algorithm>
#include <cmath>
#include <iostream>

#define CHECK(expr) do { if (!(expr)) { std::cerr << "LayoutTests " << __LINE__ << ": " #expr "\n"; return 1; } } while (0)

namespace {
bool Near(double a, double b) { return std::abs(a-b) < .00001; }

struct Fixed final : Typeface {
    Fixed() {
        units = 1000;
        math.emplace();
        math->axis = 300;
        math->rule = 50;
        math->numeratorGap = math->denominatorGap = 100;
    }
    GlyphId Index(char32_t c) const override { return GlyphId(c); }
    GlyphMetrics Metrics(GlyphId, double size) const override {
        return {.5*size, {-.1*size, -.8*size, .6*size, .2*size}};
    }
    Glyphs Shape(std::wstring_view text, double em) const override {
        Glyphs g;
        for (auto c : text) {
            g.clusters.push_back(GlyphId(g.ids.size()));
            g.ids.push_back(c);
            g.advances.push_back(float(em/2));
            g.offsets.push_back({});
        }
        return g;
    }
};
struct Fixture final : FontSource {
    Face face = std::make_shared<Fixed>();
    Face Resolve(const FontStyle&, char32_t&) override { return face; }
};

int Geometry()
{
    Fixture fonts;
    {
        std::wstring nested = L"x";
        for (int i = 0; i < Formula::maxDepth; ++i)
            nested = std::wstring(1, Formula::sup) + L"a\n" + nested + Formula::close;
        Formula deep;
        deep.Load(nested);
        const auto back = Mtef::Read(Mtef::Write(deep.Data()).bytes);
        CHECK(back.error.empty() && back.data.text == nested);
        FormulaLayout layout(back.data, fonts);
        CHECK(layout.Stops().size() == nested.size() + 1);
    }
    {
        Formula f;
        CHECK(f.Insert(L"a\5x\nbbb\5y\tz"));
        FormulaLayout layout(f.Data(), fonts);
        CHECK(Near(layout.Stops()[2].x, layout.Stops()[8].x));
        CHECK(layout.Stops()[10].x > layout.Stops()[9].x);
    }
    Formula f;
    f.Load(L"123\n4");
    f.SetAlignment(RowAlign::Center);
    const FormulaLayout centeredRows(f.Data(), fonts);
    CHECK(Near(centeredRows.Stops()[4].x, centeredRows.Stops()[1].x));
    f.SetAlignment(RowAlign::Right);
    const FormulaLayout rightRows(f.Data(), fonts);
    CHECK(Near(rightRows.Stops()[5].x, rightRows.Stops()[3].x));
    f.Move(0, true);
    CHECK(f.Wrap(Tpl::fence));
    f.Move(2);
    f.SetAlignment(RowAlign::Center);
    CHECK(FormulaData::ReadContents(f.Data().Contents()) == f.Data());
    const FormulaLayout nestedRows(f.Data(), fonts);
    CHECK(Near(nestedRows.Stops()[5].x, nestedRows.Stops()[2].x));
    CHECK(nestedRows.Hit(nestedRows.Caret(5).Center()) == 5);
    f.Move(f.Size());
    CHECK(f.Insert(L"\n1"));
    const auto exported = Mtef::Write(f.Data());
    CHECK(Mtef::Read(exported.bytes).data == f.Data());
    f.Undo();
    f.Undo();
    CHECK(f.Alignment() == RowAlign::Right);
    for (wchar_t kind = Tpl::first; kind < Tpl::end; ++kind) {
        if (Tpl::FenceIndex(kind) < 0) continue;
        f.Load({kind, Tpl::fraction, Formula::separator, Tpl::fraction,
                Formula::separator, Formula::close, Formula::close, Formula::close});
        f.Move(2);
        const auto symmetric = Render::Layout(f.Data());
        f.AlignFences();
        const auto fit = Render::Layout(f.Data());
        CHECK(Near(symmetric.Stops()[1].baseline, symmetric.Baseline()));
        CHECK(Near(fit.Stops()[1].baseline, fit.Baseline()));
        CHECK(symmetric.Size().Height() > fit.Size().Height());
        f.AlignFences();
        const auto block = Render::Layout(f.Data());
        CHECK(Near(block.Size().Height(), fit.Size().Height()));
        CHECK(Near((block.Cell(2).top + block.Cell(5).bottom) / 2, block.Axis()));
    }
    // Compare the actual glyph placement after import and fragment paste.
    for (auto text : {L"fλx+λf−y=−2", L"f\1i\3\2n\3+λ\1j+1\3=π", L"a≤b≈c⋅d", L"(−f)±λ"}) {
        f.Load(text);
        CHECK(f.Text() == text);
        const auto ef = Mtef::Write(f.Data());
        CHECK(ef.error.empty());
        const auto imported = Mtef::Read(ef.bytes);
        Formula pasted;
        CHECK(imported.error.empty() && pasted.Paste(imported.data));
        CHECK(pasted.Data() == f.Data());
        const auto typed = Render::Layout(f.Data()), actual = Render::Layout(pasted.Data());
        CHECK(typed.Runs().size() == actual.Runs().size());
        for (size_t i = 0; i < typed.Runs().size(); ++i) {
            const auto& a = typed.Runs()[i];
            const auto& b = actual.Runs()[i];
            CHECK(Near(a.origin.x, b.origin.x) && Near(a.origin.y, b.origin.y) && Near(a.em, b.em));
            CHECK(a.glyphs.ids == b.glyphs.ids && a.glyphs.advances == b.glyphs.advances);
            for (size_t j = 0; j < a.glyphs.offsets.size(); ++j)
                CHECK(Near(a.glyphs.offsets[j].x, b.glyphs.offsets[j].x) &&
                      Near(a.glyphs.offsets[j].y, b.glyphs.offsets[j].y));
        }
    }
    for (auto sample : {L"aαa", L"aβa", L"aλa", L"xπx", L"xΩx"}) {
        f.Load(sample);
        const auto mixed = Render::Layout(f.Data());
        double width = 0;
        for (const auto& run : mixed.Runs())
            for (float step : run.glyphs.advances) width += step;
        CHECK(Near(mixed.Advance(), width));
    }
    for (wchar_t sign : std::wstring_view(L"+-−±×÷⋅")) {
        f.Load(std::wstring(L"x") + sign);
        const auto partial = Render::Layout(f.Data());
        CHECK(partial.Runs().back().origin.x > partial.Stops()[1].x);
        CHECK(f.Insert(L"y"));
        const auto full = Render::Layout(f.Data());
        CHECK(Near(partial.Runs().back().origin.x, full.Runs()[1].origin.x));
        f.Load(std::wstring(L"(") + sign + L"x");
        const auto unary = Render::Layout(f.Data());
        for (const auto& run : unary.Runs()) CHECK(Near(run.origin.x, unary.Stops()[run.first].x));
    }
    f.Load(L"f");
    const FormulaLayout single(f.Data(), fonts);
    CHECK(Near(single.Advance(), 7) && Near(single.Ink().Width(), 9.8));
    CHECK(Near(single.Size().Width(), 9.8) && Near(single.Stops()[0].x, 1.4));
    f.Load(L"\ue118x\004a\003");
    const FormulaLayout fraction(f.Data(), fonts);
    CHECK(fraction.Shapes().size() == 1);
    const auto& rule = fraction.Shapes().front().path;
    CHECK(Near(fraction.Axis(), fraction.Baseline() - 4.2));
    CHECK(Near((rule[0].y + rule[2].y)/2, fraction.Axis()));
    CHECK(Near(rule[2].y - rule[0].y, .7));
    CHECK(fraction.Stops()[1].baseline + 14*.2 <= rule[0].y - 1.3999);
    CHECK(fraction.Stops()[3].baseline - 14*.8 >= rule[2].y + 1.3999);
    CHECK(fraction.Vertical(1, true) == 3 && fraction.Vertical(3, false) == 1);
    f.Load(f.Text() + L"\n" + f.Text());
    const FormulaLayout tallRows(f.Data(), fonts);
    const auto top = tallRows.SelectedLine(0,5), bottom = tallRows.SelectedLine(6,11);
    CHECK(top && bottom && Near(bottom->top - top->bottom, 7));
    f.Load(L"a\nb");
    const FormulaLayout simple(f.Data(), fonts);
    CHECK(Near(simple.Stops()[2].baseline - simple.Stops()[0].baseline, 21));
    for (wchar_t kind : {Tpl::fence, wchar_t(Tpl::fence + 10), Tpl::halfFence, Tpl::op,
                         wchar_t(Tpl::op + 5), wchar_t(Tpl::op + 50), Tpl::root, Tpl::accent, Tpl::frame}) {
        for (int lines : {2, 3}) {
            f.Load(kind + std::wstring(lines - 1, L'\n') + Formula::close);
            const auto block = Render::Layout(f.Data());
            CHECK(Near((block.Cell(1).top + block.Cell(lines).bottom) / 2, block.Axis()));
            for (int i = 1; i <= lines; ++i)
                CHECK(block.Hit(block.Cell(i).Center()) == i);
        }
    }
    f.Load({Tpl::braKet, L'a', L'\n', L'b', Formula::separator, L'c', Formula::close});
    const FormulaLayout braKet(f.Data(), fonts);
    CHECK(Near((braKet.Stops()[1].baseline + braKet.Stops()[3].baseline) / 2, braKet.Stops()[5].baseline));
    f.Load({L'x', Formula::sub, L'a', Formula::close});
    const FormulaLayout sub(f.Data(), fonts);
    f.Load({L'x', Formula::sub, L'a', L'\n', L'b', Formula::close});
    const FormulaLayout multiSub(f.Data(), fonts);
    CHECK(Near(multiSub.Stops()[2].baseline - multiSub.Baseline(), sub.Stops()[2].baseline - sub.Baseline()));
    CHECK(multiSub.Stops()[4].baseline > multiSub.Stops()[2].baseline);
    f.Load(L"\ue118\004\003\n");
    const FormulaLayout blank(f.Data(), fonts);
    for (int i : {1,2,4}) {
        CHECK(blank.Stops()[i].blank && blank.Hit(blank.Cell(i).Center()) == i);
    }
    CHECK(blank.Size().Height() > fraction.Size().Height());
    CHECK(Near(12 * ViewTransform::PixelsPerPoint(144 * 200), 48));
    for (double size : {10., 12., 14.}) {
        for (auto style : {Style::Math, Style::Text}) for (auto kind : {Formula::sub, Formula::sup}) {
            for (bool both : {false, true}) {
                f.Load(L"");
                auto profile = f.Data().profile;
                profile.sizes[0] = {size};
                f.SetProfile(profile);
                f.SetStyle(style);
                f.Once(Style::Greek);
                CHECK(f.Insert(L"l"));
                const double x = Render::Layout(f.Data()).Caret(1).left;
                CHECK(f.Script(kind, both));
                const auto indexed = Render::Layout(f.Data());
                CHECK(Near(indexed.Caret(1).left, x));
                CHECK(indexed.Caret(1).left < indexed.Cell(2).left);
                CHECK(indexed.Hit({x, indexed.Caret(1).Center().y}) == 1);
            }
        }
        for (auto sample : {L"a\001" L"1\003f", L"a\001" L"1\003\002n\003f", L"a\002n\003\001" L"1\003f"}) {
            f.Load(sample);
            auto profile = f.Data().profile;
            profile.sizes[0] = {size};
            f.SetProfile(profile);
            const auto layout = Render::Layout(f.Data());
            const auto& last = layout.Runs().back();
            const auto ink = last.face->Metrics(last.glyphs.ids.front(), last.em).ink.Moved(last.origin);
            for (const auto& r : layout.Runs()) if (r.em < size) {
                const auto script = r.face->Metrics(r.glyphs.ids.front(), r.em).ink.Moved(r.origin);
                CHECK(ink.left - script.right >= size / 24 - .0001);
            }
            CHECK(Near(last.origin.x, layout.Stops()[last.first].x));
        }
        for (auto sample : {L"λ\001" L"0\003\002n\003", L"λ\002n\003\001" L"0\003"}) {
            f.Load(sample);
            auto profile = f.Data().profile;
            profile.sizes[0] = {size};
            f.SetProfile(profile);
            const auto layout = Render::Layout(f.Data());
            const int lower = sample[1] == Formula::sub ? 2 : 5;
            const auto& base = layout.Runs().front();
            const double advance = base.glyphs.advances.front();
            CHECK(layout.Stops()[lower].x <= base.origin.x + advance + size / 16);
            CHECK(Near(layout.Stops()[lower].x, layout.Stops()[7-lower].x));
            f.Move(lower);
            f.Erase(false);
            auto selected = layout.SelectionBoxes(f);
            CHECK(selected.size() == 1 && selected.front().top > layout.Stops()[7-lower].baseline);
            CHECK(selected.front().Width() > 0);
            f.Move(f.Size());
            f.Erase(false);
            const auto pair = layout.SelectionBoxes(f);
            CHECK(pair.size() == 1 && pair.front().top < layout.Stops()[7-lower].baseline);
            CHECK(pair.front().bottom >= selected.front().bottom);
        }
    }

    auto testFace = std::make_shared<Fixed>();
    fonts.face = testFace;
    testFace->math->accent[L'x'] = 450;
    testFace->math->accent[0x0307] = 170;
    f.Load({wchar_t(Tpl::accent + 8), L'x', Formula::close});
    const FormulaLayout dot(f.Data(), fonts);
    CHECK(dot.Runs().size() == 2);
    CHECK(Near(dot.Runs()[0].origin.x + 14 * .45, dot.Runs()[1].origin.x + 14 * .17));
    testFace->math.reset();
    const FormulaLayout centered(f.Data(), fonts);
    CHECK(Near(centered.Runs()[0].origin.x, centered.Runs()[1].origin.x));
    f.Load({Tpl::root, L'a', L'\n', L'b', Formula::close});
    const FormulaLayout basicRoot(f.Data(), fonts);
    CHECK(basicRoot.Runs().back().em > 14 && basicRoot.Shapes().size() == 1);
    CHECK(basicRoot.Shapes()[0].path[2].y < basicRoot.Caret(1).top);
    f.Load({Tpl::arrow, L'a', L'b', L'c', Formula::close});
    const FormulaLayout basicArrow(f.Data(), fonts);
    CHECK(Near(basicArrow.Runs().back().em, 14) && !basicArrow.Shapes().empty());
    f.Load({wchar_t(Tpl::arrow + 15), L'a', L'b', L'c', Formula::close});
    const FormulaLayout twoHeads(f.Data(), fonts);
    CHECK(twoHeads.Shapes().size() == 4);
    CHECK(twoHeads.Shapes()[0].path[0].y < twoHeads.Axis() && twoHeads.Shapes()[1].path[0].y > twoHeads.Axis());

    f.Load(L"\ue100\ue118x+1\004a\003\003=\ue172x\001i\003\004i=1\004n\003 f(z)");
    CHECK(Formula::Valid(f.Text(), true));
    const auto a = Render::Layout(f.Data()), b = Render::Layout(f.Data());
    CHECK(a.Size() == b.Size() && a.Ink() == b.Ink() && a.Stops() == b.Stops());
    const auto extent = Render::Extent(a);
    CHECK(extent.cx == Render::Extent(b).cx && extent.cy == Render::Extent(b).cy);
    for (int dpi : {96, 144, 192}) for (int zoom : {100, 150, 200, 400}) {
        const ViewTransform view{ViewTransform::PixelsPerPoint(dpi*zoom), {-63, 23}};
        for (int i = 0; i <= f.Size(); ++i) {
            const auto& s = a.Stops()[i];
            if (s.continuation || s.join) continue;
            Point p{s.x, a.Caret(i).Center().y};
            const auto inverse = view.Logical(view.Screen(p));
            CHECK(Near(p.x, inverse.x) && Near(p.y, inverse.y));
            CHECK(a.Hit(inverse) == i);
            auto screen = view.Screen(p);
            CHECK(a.Hit(view.Logical({std::round(screen.x), std::round(screen.y)})) == i);
        }
    }
    const auto& stops = a.Stops();
    const auto op = int(f.Text().find(Tpl::op+2));
    const auto lower = int(f.Text().find(L"i=1"));
    const auto upper = int(f.Text().find(L'n'));
    CHECK(Near(stops[lower].em, 8.12));
    CHECK(stops[upper].baseline < a.Axis() && stops[lower].baseline > a.Axis());
    int signs = 0;
    for (const auto& r : a.Runs()) {
        if (r.first != op && r.first != 0) continue;
        ++signs;
        const auto ink = r.face->Metrics(r.glyphs.ids.front(), r.em).ink.Moved(r.origin);
        CHECK(Near(ink.Center().y, a.Axis()));
        if (r.first == op) {
            CHECK(Near(r.em, 14) && ink.Height() >= 21);
            CHECK(Near(ink.Center().x, (stops[lower].x + stops[lower+3].x)/2));
            CHECK(Near(ink.Center().x, (stops[upper].x + stops[upper+1].x)/2));
        } else {
            CHECK(ink.top < a.Stops()[2].baseline && ink.bottom > a.Stops()[6].baseline);
        }
    }
    CHECK(signs == 3);
    f.Move(1);
    f.Erase(false);
    const auto fence = a.SelectionBoxes(f);
    CHECK(fence.size() == 1 && fence[0].right >= stops[7].x && fence[0].left <= stops[0].x);
    f.Move(upper);
    f.Erase(false);
    const auto sum = a.SelectionBoxes(f);
    CHECK(sum.size() == 1 && sum[0].top < stops[upper].baseline && sum[0].bottom >= stops[lower].baseline);
    CHECK(sum[0].left <= stops[op].x && sum[0].right >= stops[op+1].x);
    f.Load(L"𝑥x\u0302\001i\003\002n\003");
    const auto complex = Render::Layout(f.Data());
    CHECK(complex.Stops()[1].continuation && complex.Stops()[3].continuation);
    CHECK(complex.IsColumnJoin(7) && Near(complex.Stops()[5].x, complex.Stops()[8].x));
    CHECK(complex.Vertical(5, false) == 8);
    CHECK(complex.Hit(complex.Caret(4).Center()) == 4);
    std::cout << "PASS: point layout, axis, gaps, scripts, clusters, mouse, zoom and DPI\n";
    return 0;
}

int Matrices()
{
    using Horizontal = MatrixSpec::Horizontal;
    using Vertical = MatrixSpec::Vertical;
    Fixture fonts;
    Formula f;
    MatrixSpec spec;
    spec.Resize(2, 2);
    CHECK(f.InsertMatrix(spec));
    const FormulaLayout blank(f.Data(), fonts);
    const auto& b = blank.Stops();
    CHECK(Near(b[2].x - b[1].x, 14 * 1.45));
    CHECK(Near(b[3].baseline - b[1].baseline, 14 * 1.5));
    CHECK(Near(blank.Axis(), blank.Size().Center().y));
    for (int i = 1; i <= 4; ++i) {
        CHECK(blank.Hit(blank.Cell(i).Center()) == i);
        CHECK(blank.Vertical(i, i <= 2) == (i <= 2 ? i + 2 : i - 2));
    }

    auto grid = f.Data();
    auto eqp = grid.profile.Eqp();
    const auto spacing = eqp.find(L"[Spacing]");
    CHECK(spacing != eqp.npos);
    eqp.erase(spacing);
    eqp += L"[Spacing]\r\nMatrixRowSpacing=175 %\r\nMatrixColSpacing=4 pt\r\nMatrixLineThick=0.8 pt\r\n";
    const auto parsed = Profile::Parse(eqp);
    CHECK(parsed && Profile::Parse(parsed->Eqp()) == parsed);
    grid.profile = *parsed;
    spec.colLines[1] = spec.rowLines[1] = MatrixLine::Solid;
    grid.marks[0].matrix = spec;
    const FormulaLayout ruled(grid, fonts);
    CHECK(ruled.Shapes().size() == 2);
    CHECK(Near(ruled.Stops()[3].baseline - ruled.Stops()[1].baseline, 14 * 1.75));
    CHECK(Near(ruled.Shapes()[0].path[2].y - ruled.Shapes()[0].path[0].y, .8));
    CHECK(Near(ruled.Shapes()[1].path[2].x - ruled.Shapes()[1].path[0].x, .8));
    spec.colLines[0] = MatrixLine::Dotted;
    spec.rowLines[2] = MatrixLine::Dashed;
    grid.marks[0].matrix = spec;
    const FormulaLayout borders(grid, fonts);
    CHECK(borders.Shapes().size() > ruled.Shapes().size() + 3);
    CHECK(borders.Ink().left >= 0 && borders.Ink().bottom <= borders.Size().bottom + .00001);

    spec = {};
    for (auto value : {L"1=2", L"1,23", L"123456=4", L"123.4"}) {
        CHECK(f.Insert(value));
        f.Tab(false);
    }
    const int first = 1, second = 5, third = 10, fourth = 19;
    auto arrange = [&](Horizontal align) {
        auto data = f.Data();
        spec.horizontal = align;
        data.marks[0].matrix = spec;
        return FormulaLayout(data, fonts);
    };
    const auto left = arrange(Horizontal::Left);
    CHECK(Near(left.Stops()[first].x, left.Stops()[third].x));
    CHECK(left.Hit({left.Stops()[third + 8].x - 1, left.Caret(first).Center().y}) == first + 3);
    const auto right = arrange(Horizontal::Right);
    CHECK(Near(right.Stops()[first + 3].x, right.Stops()[third + 8].x));
    const auto center = arrange(Horizontal::Center);
    CHECK(Near(center.Stops()[first].x + center.Stops()[first + 3].x,
               center.Stops()[third].x + center.Stops()[third + 8].x));
    const auto equals = arrange(Horizontal::Equals);
    CHECK(Near(equals.Stops()[first + 1].x, equals.Stops()[third + 6].x));
    const auto decimal = arrange(Horizontal::Decimal);
    CHECK(Near(decimal.Stops()[second + 1].x, decimal.Stops()[fourth + 3].x));
    CHECK(Near(decimal.Stops()[second + 2].x, decimal.Stops()[fourth + 4].x));

    f.Load(L"");
    spec.Resize(3, 3);
    spec.horizontal = Horizontal::Left;
    spec.equalCols = spec.equalRows = true;
    CHECK(f.InsertMatrix(spec));
    CHECK(f.Insert(L"1234567\n8"));
    const FormulaLayout uniform(f.Data(), fonts);
    const auto& s = uniform.Stops();
    const int next = f.Caret() + 1;
    // Compare the three blank stops in row two. The first glyph in row
    // one has a negative bearing, so its caret lies inside the column.
    CHECK(Near(s[next + 3].x - s[next + 2].x, s[next + 4].x - s[next + 3].x));
    CHECK(Near(s[next + 2].baseline - s[1].baseline, s[next + 5].baseline - s[next + 2].baseline));
    CHECK(uniform.Vertical(1, true) == 9 && uniform.Vertical(9, true) == next + 2);

    f.Load(L"");
    spec = {};
    CHECK(f.InsertMatrix(spec));
    f.SetSize(SizeKind::Other, 4200);
    CHECK(f.Insert(L"X"));
    f.Tab(false);
    f.SetSize(SizeKind::Other, 2800);
    CHECK(f.Insert(L"Y"));
    for (auto align : {Vertical::Top, Vertical::Baseline, Vertical::Bottom}) {
        auto data = f.Data();
        spec.vertical = align;
        data.marks[0].matrix = spec;
        const FormulaLayout aligned(data, fonts);
        const auto& a = aligned.Stops();
        CHECK(Near(a[1].baseline - a[3].baseline,
                   align == Vertical::Top ? .8 * 14 : align == Vertical::Bottom ? -.2 * 14 : 0));
        CHECK(aligned.Vertical(1, true) == 5 && aligned.Vertical(3, true) == 6);
    }

    f.Tab(false);
    CHECK(f.Wrap(Tpl::root) && f.InsertMatrix({}));
    const auto nested = Render::Layout(f.Data());
    const int p = f.Caret();
    CHECK(nested.Hit(nested.Cell(p + 3).Center()) == p + 3);
    CHECK(nested.Vertical(p + 1, true) == p + 3);

    f.Load(L"");
    spec.Resize(32, 32);
    spec.rowLines.assign(33, MatrixLine::Dotted);
    spec.colLines.assign(33, MatrixLine::Dotted);
    CHECK(f.InsertMatrix(spec));
    const auto dense = Render::Layout(f.Data());
    HDC dc = CreateMetaFileW(nullptr);
    CHECK(dc);
    const bool drawn = Render::DrawWmf(dc, dense);
    auto file = CloseMetaFile(dc);
    CHECK(file && drawn && GetMetaFileBitsEx(file, 0, nullptr) > 24000);
    DeleteMetaFile(file);
    std::cout << "PASS: matrix metrics, alignment, spacing, navigation, nested hits and WMF rules\n";
    return 0;
}

int Fonts()
{
    auto& fonts = Render::SystemFonts();
    auto plain = fonts.Find({L"Cambria"}), face = fonts.Find({L"Cambria Math"});
    CHECK(plain && !plain->math && face && face->math);
    const auto& math = *face->math;
    CHECK(math.axis && math.rule && math.overlap && !math.italic.empty() && !math.accent.empty());
    const auto font = Render::Native(face);
    const void* data = nullptr;
    void* context = nullptr;
    UINT32 length = 0;
    BOOL exists = FALSE;
    CHECK(SUCCEEDED(font->TryGetFontTable(DWRITE_MAKE_OPENTYPE_TAG('M','A','T','H'),
        &data, &length, &context, &exists)) && exists);
    const auto start = static_cast<const uint8_t*>(data);
    std::vector<uint8_t> bytes(start, start+length);
    font->ReleaseFontTable(context);
    const auto count = font->GetGlyphCount();
    CHECK(ReadMathTable(bytes, count));
    CHECK(!ReadMathTable({}, count) && !ReadMathTable({bytes.data(), 16}, count));
    CHECK(!ReadMathTable({bytes.data(), length/2}, count) && !ReadMathTable(bytes, 2));
    auto bad = bytes;
    bad[1] = 2;
    CHECK(!ReadMathTable(bad, count));
    bad = bytes;
    bad[8] = bad[9] = 255;
    CHECK(!ReadMathTable(bad, count));
    DWRITE_FONT_METRICS metrics{};
    font->GetMetrics(&metrics);
    const auto headTag = DWRITE_MAKE_OPENTYPE_TAG('h','e','a','d');
    CHECK(SUCCEEDED(font->TryGetFontTable(headTag, &data, &length, &context, &exists)) && exists);
    const auto head = static_cast<const uint8_t*>(data);
    const bool version699 = length >= 8 && head[4] == 0 && head[5] == 6 &&
        std::lround((head[6]*256 + head[7])*100./65536) == 99;
    font->ReleaseFontTable(context);
    if (version699) {
        CHECK(metrics.designUnitsPerEm == 2048 && math.axis == 585 && math.rule == 133 && math.overlap == 200);
        CHECK(math.script == 73 && math.scriptScript == 60 && math.displayMin == 2500);
        CHECK(math.numerator == 1200 && math.denominator == 1030 && math.radicalRule == 133);
        CHECK(math.radicalGap == 166 && math.degreeBefore == 133 && math.degreeAfter == -640 && math.degreeRaise == 65);
        CHECK(math.stackUp == 940 && math.stackDown == 770 && math.stackGap == 400);
        CHECK(math.skewHorizontal == 800 && math.skewVertical == 133);
    }
    std::cout << "Cambria Math: em " << face->units << ", axis " << math.axis << ", rule " << math.rule
              << ", overlap " << math.overlap << "\n";
    const std::wstring chars = L"([{∑∫∮∬∭√⏞→";
    const size_t expected[]{8,8,8,5,5,4,4,4,6,5,1};
    for (size_t j = 0; j < chars.size(); ++j) {
        const bool horizontal = j >= 9;
        const auto id = face->Index(chars[j]);
        const auto& variants = (horizontal ? math.horizontal : math.vertical).at(id);
        if (version699) CHECK(variants.variants.size() == expected[j]);
        std::cout << "Base " << id << " at 14pt, variants before/at/after:";
        for (auto v : variants.variants) {
            const double limit = v.advance * (14. / face->units);
            const auto before = SelectGlyph(*face, id, 14, limit-.0001, horizontal);
            const auto at = SelectGlyph(*face, id, 14, limit, horizontal);
            const auto after = SelectGlyph(*face, id, 14, limit+.0001, horizontal);
            CHECK(before.elements[0].id == v.id && at.elements[0].id == v.id);
            CHECK(Near(at.advance, limit) && Near(at.em, 14));
            CHECK(after.advance > limit && (after.assembled || after.elements[0].id != v.id || after.em > 14));
            std::cout << ' ' << v.id << '@' << limit << "->" << after.elements[0].id << 'x' << after.elements.size();
        }
        auto tall = SelectGlyph(*face, id, 14, 150, horizontal);
        CHECK(tall.advance >= 149.999 && tall.assembled == !variants.parts.empty());
        if (tall.assembled) {
            CHECK(tall.elements.size() > variants.parts.size());
            for (size_t i = 1; i < tall.elements.size(); ++i) {
                const auto prev = tall.elements[i-1];
                auto part = std::find_if(variants.parts.begin(), variants.parts.end(),
                    [&](auto p) { return p.id == prev.id; });
                CHECK(part != variants.parts.end());
                const double delta = (tall.elements[i].position - prev.position)*face->units/14;
                CHECK(delta > 0 && delta <= part->advance - math.overlap + .001);
            }
        } else CHECK(tall.em > 14);
        std::cout << ", 150pt: " << tall.elements.size() << " parts at " << tall.em << "pt\n";
    }
    CHECK(!SelectGlyph(*face, face->Index(U'('), 14, 1e6).assembled);
    CHECK(SelectGlyph(*plain, plain->Index(U'('), 14, 70).em > 14);
    for (auto c : std::wstring_view(L"φϕθϑπϖ≤≥=≠")) {
        char32_t scalar = c;
        const auto symbol = fonts.Resolve({L"Symbol"}, scalar);
        CHECK(symbol->style.name == L"Symbol" && scalar == SymbolCode(c, false));
        CHECK(symbol->Index(scalar) && symbol->Shape(std::wstring(1, wchar_t(scalar)), 14).ids[0] == symbol->Index(scalar));
    }
    CHECK(SymbolCode(L'φ', false) == 0xf06a && SymbolCode(L'ϕ', false) == 0xf066);
    char32_t scalar = U'ℝ';
    if (const auto extra = fonts.Find({L"MT Extra"})) {
        CHECK(fonts.Resolve(extra->style, scalar) == extra && scalar == SymbolCode(L'ℝ', true));
        CHECK(extra->Index(scalar) && extra->Shape(std::wstring(1,wchar_t(scalar)), 14).ids[0] == extra->Index(scalar));
    }
    scalar = U'Я';
    auto substitute = fonts.Resolve({L"Symbol"}, scalar);
    CHECK(scalar == U'Я' && substitute->Index(scalar) && substitute->style.name != L"Symbol");
    scalar = U'ℝ';
    substitute = fonts.Resolve({L"Missing MT Extra"}, scalar);
    CHECK(scalar == U'ℝ' && substitute->Index(scalar));
    Formula f;
    f.Load(L"ℝπЯ");
    auto profile = f.Data().profile;
    profile.fonts[int(Style::Extra)-1] = {L"Missing MT Extra"};
    f.SetProfile(profile);
    const auto original = f.Data().Contents();
    auto layout = Render::Layout(f.Data());
    CHECK(layout.Runs().size() == 3 && f.Data().Contents() == original);
    f.Move(0);
    f.Move(f.Size(), true);
    f.SetStyle(Style::Other, {L"Arial", true, true});
    f.SetSize(SizeKind::Other, 1250);
    auto manual = Render::Layout(f.Data());
    const auto& last = manual.Runs().back();
    CHECK(last.em == 12.5 && (last.face->style == FontStyle{L"Arial", true, true}));
    std::cout << "PASS: MATH validation, constructions, Symbol, MT Extra, Unicode fallback and overrides\n";
    return 0;
}

int Output()
{
    Formula f;
    f.Load(L"\ue100\ue118x+1\004a\003\003=\ue172x\001i\003\004i=1\004n\003");
    const auto original = f.Data();
    const auto sample = Render::Layout(original);
    const RECT clip{0,0,512,256};
    BITMAPINFO info{};
    info.bmiHeader = {sizeof(BITMAPINFOHEADER), clip.right, -clip.bottom, 1, 32, BI_RGB};
    auto memory = CreateCompatibleDC(nullptr);
    void* pixels = nullptr;
    HBITMAP image = CreateDIBSection(memory, &info, DIB_RGB_COLORS, &pixels, nullptr, 0);
    CHECK(memory && image && pixels);
    auto old = SelectObject(memory, image);
    for (auto text : {L"\ue118e123\004sda\003", L"\ue118\001" L"32\003\002" L"312\003\004\003"}) {
        f.Load(text);
        const auto layout = Render::Layout(f.Data());
        for (UINT dpi : {96, 144, 192}) for (int zoom : {100, 140, 200, 400}) {
            ViewTransform view{ViewTransform::PixelsPerPoint(dpi * zoom), {5.4, 12.6}};
            const auto pen = MulDiv(1, dpi, 96);
            for (int i = 1; i < f.Size(); ++i) {
                if (layout.IsColumnJoin(i)) continue;
                f.Move(i);
                const auto caret = Render::PixelCaret(layout, f, view, dpi);
                CHECK(caret.stem.right - caret.stem.left == pen);
                CHECK(caret.underline.bottom - caret.underline.top == pen);
                CHECK(caret.underline.bottom == caret.stem.bottom);
                CHECK(caret.underline.left <= caret.stem.left && caret.underline.right >= caret.stem.left);
                if (auto row = layout.SelectedLine(f.LineStart(), f.LineEnd())) {
                    CHECK(caret.underline.top > view.Screen({0, row->bottom}).y);
                    CHECK(caret.stem.top <= view.Screen({0, row->top}).y);
                }
            }
        }
        f.Move(1);
        f.Move(f.LineEnd());
        const ViewTransform view{192 * 2. / 72, {6, 12}};
        const auto caret = Render::PixelCaret(layout, f, view, 192);
        const auto bar = layout.Shapes().front().path.front().y;
        CHECK(caret.underline.bottom < view.Screen({0, bar}).y);
        for (bool visible : {true, false}) {
            FillRect(memory, &clip, GetSysColorBrush(COLOR_WINDOW));
            Render::DrawScreen(memory, clip, layout, view, &f, visible ? &caret : nullptr);
            const auto expected = GetSysColor(visible ? COLOR_WINDOWTEXT : COLOR_WINDOW);
            CHECK(GetPixel(memory, caret.stem.left, caret.stem.top) == expected);
            CHECK(GetPixel(memory, caret.underline.left, caret.underline.top) == expected);
            CHECK(GetPixel(memory, caret.underline.left, caret.underline.top - 1) == GetSysColor(COLOR_WINDOW));
        }
    }
    f.LoadData(original);
    for (HRESULT failure : {S_OK, D2DERR_RECREATE_TARGET, E_OUTOFMEMORY, S_OK}) {
        FillRect(memory, &clip, static_cast<HBRUSH>(GetStockObject(WHITE_BRUSH)));
        Render::FailNextPaint(failure);
        Render::DrawScreen(memory, clip, sample, {4, {3,3}});
        GdiFlush();
        int dark = 0, gray = 0;
        for (int i = 0; i < clip.right * clip.bottom; ++i) {
            const auto v = static_cast<BYTE*>(pixels)[i*4];
            if (v < 64) ++dark;
            if (v && v < 255) ++gray;
        }
        CHECK(dark > 100 && f.Data() == original);
        if (failure != E_OUTOFMEMORY) CHECK(gray > 50);
    }
    // At fractional scales a gap in either assembly exposes a full white
    // scanline. Scan the left delimiter and the shaft, excluding the label.
    for (double scale : {1.65, 2.375}) for (bool horizontal : {false, true}) {
        f.Load(horizontal ? L"\ue150WWWWWWWWWWWW\003" : L"\ue100x\nx\nx\003");
        const auto a = Render::Layout(f.Data());
        const ViewTransform view{scale, {3.27, 2.68}};
        FillRect(memory, &clip, static_cast<HBRUSH>(GetStockObject(WHITE_BRUSH)));
        Render::DrawScreen(memory, clip, a, view);
        GdiFlush();
        Box sign{INFINITY, INFINITY, -INFINITY, -INFINITY};
        for (const auto& r : a.Runs()) if (!r.first) {
            const auto ink = r.face->Metrics(r.glyphs.ids.front(), r.em).ink.Moved(r.origin);
            sign.left = (std::min)(sign.left, ink.left);
            sign.top = (std::min)(sign.top, ink.top);
            sign.right = (std::max)(sign.right, ink.right);
            sign.bottom = (std::max)(sign.bottom, ink.bottom);
        }
        const auto body = Render::PixelRect(sign, view);
        CHECK(body.bottom < clip.bottom && body.right < clip.right);
        const int stop = int(view.Screen({a.Stops()[1].x, 0}).x);
        const int mid = int(view.Screen({0, a.Axis()}).y);
        const int start = horizontal ? body.left + 4 : body.top + 2;
        const int finish = horizontal ? body.right - 4 : body.bottom - 2;
        for (int i = start; i < finish; ++i) {
            bool ink = false;
            for (int j = horizontal ? mid - 2 : 0; j < (horizontal ? mid + 3 : stop); ++j) {
                const int offset = horizontal ? j * clip.right + i : i * clip.right + j;
                if (static_cast<BYTE*>(pixels)[offset * 4] < 180) ink = true;
            }
            CHECK(ink);
        }
    }
    SelectObject(memory, old);
    DeleteObject(image);
    DeleteDC(memory);
    std::cout << "PASS: fractional assembly joints, offscreen drawing, target loss and fallback\n";
    for (int n : {18, 1024}) {
        f.Load(std::wstring(n, L'W'));
        const auto layout = Render::Layout(f.Data());
        const auto size = Render::Extent(layout);
        HDC dc = CreateMetaFileW(nullptr);
        CHECK(dc);
        bool drawn = Render::DrawWmf(dc, layout);
        auto file = CloseMetaFile(dc);
        CHECK(file && drawn && GetMetaFileBitsEx(file, 0, nullptr) > UINT(n*10));
        DeleteMetaFile(file);
        CHECK(size.cx <= 32000 && size.cy <= 32000);
        if (n == 1024) CHECK(size.cx == 32000 && size.cy < 100);
        const auto error = .02 + .5 * 72 / 2540 * std::hypot((std::max)(1., std::ceil((layout.Size().Width()+1)*2540/72)/32000.),
                                                            (std::max)(1., std::ceil((layout.Size().Height()+1)*2540/72)/32000.));
        if (n == 18) CHECK(error <= .05);
        std::cout << n << " W, width " << layout.Size().Width() << "pt, WMF bound " << error << "pt\n";
    }
    return 0;
}
}

int TemplateTests();

int LayoutTests()
{
    return Fonts() || Geometry() || Matrices() || TemplateTests() || Output();
}
