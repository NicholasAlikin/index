#include "render/Fonts.h"
#include "render/Output.h"
#include <algorithm>
#include <cmath>
#include <iostream>

#define CHECK(expr) do { if (!(expr)) { std::cerr << "TemplateTests " << __LINE__ << ": " #expr "\n"; return 1; } } while (0)

namespace {
using namespace Tpl;
bool Near(double a, double b) { return std::abs(a - b) < .00001; }

std::wstring Wrap(wchar_t kind, std::wstring_view base, std::wstring_view second = {}, std::wstring_view third = {})
{
    std::wstring text(1, kind);
    text += base;
    if (Fields(kind) > 1) { text += Formula::separator; text += second; }
    if (Fields(kind) > 2) { text += Formula::separator; text += third; }
    return text + Formula::close;
}

FormulaLayout Layout(std::wstring text)
{
    Formula f;
    f.Load(std::move(text));
    return Render::Layout(f.Data());
}

Box Ink(const FormulaLayout::Run& r)
{
    return r.face->Metrics(r.glyphs.ids.front(), r.em).ink.Moved(r.origin);
}

std::vector<Box> Signs(const FormulaLayout& layout, int anchor = 0)
{
    std::vector<Box> boxes;
    for (const auto& r : layout.Runs())
        if (r.first == anchor) boxes.push_back(Ink(r));
    return boxes;
}

std::vector<Box> FenceSigns(const FormulaLayout& layout)
{
    auto boxes = Signs(layout);
    for (const auto& shape : layout.Shapes())
        if (shape.anchor == 0 && shape.path.size() == 4)
            boxes.push_back({shape.path[0].x, shape.path[0].y, shape.path[2].x, shape.path[2].y});
    return boxes;
}

int AllTemplates()
{
    int codes = 0, hits = 0;
    for (wchar_t kind = first; kind < end; ++kind) {
        if (!Fields(kind)) continue;
        ++codes;
        for (int mode : {0, 1, 2}) {
            Formula f;
            CHECK(f.Wrap(kind));
            for (int i = 0; i < Fields(kind); ++i) {
                if (mode == 2 && i == 0) CHECK(f.Wrap(root));
                if (mode) CHECK(f.Insert(i == 0 ? L"x" : i == 1 ? L"ij" : L"n"));
                if (mode == 2 && i == 0) f.Tab(false);
                f.Tab(false);
            }
            CHECK(f.Caret() == f.Size());
            const auto saved = f.Data();
            CHECK(f.Insert(L"z"));
            f.Undo();
            CHECK(f.Data() == saved && f.Caret() == f.Size());
            const auto restored = FormulaData::ReadContents(saved.Contents());
            CHECK(restored && *restored == saved);
            const auto a = Render::Layout(saved), b = Render::Layout(*restored);
            CHECK(a.Ink() == b.Ink() && a.Size() == b.Size() && a.Stops() == b.Stops());
            CHECK(a.Size().Width() > 0 && a.Size().Height() > 0);
            CHECK(a.Ink().left >= 0 && a.Ink().top >= 0 && a.Ink().right <= a.Size().right + .00001);
            CHECK(a.Ink().bottom <= a.Size().bottom + .00001);
            const auto levels = Formula::Levels(saved.text);
            for (int i = 0; i <= f.Size(); ++i) {
                const auto& s = a.Stops()[i];
                CHECK(s.level == levels[i]);
                const Point p = s.blank ? a.Cell(i).Center() : Point{s.x, a.Caret(i).Center().y};
                for (int zoom : {100, 125, 200, 400}) {
                    const ViewTransform view{ViewTransform::PixelsPerPoint(144 * zoom), {5.4, -7.3}};
                    const auto pixel = view.Screen(p);
                    const int hit = a.Hit(view.Logical({std::round(pixel.x), std::round(pixel.y)}));
                    if (hit != i) {
                        std::cerr << "Template +" << kind - first << " mode " << mode << " at " << zoom
                                  << "%: stop " << i << " -> " << hit << "\n";
                        return 1;
                    }
                    ++hits;
                }
                if (s.above >= 0) CHECK(a.Stops()[a.Vertical(i, false)].field == s.above);
                if (s.below >= 0) CHECK(a.Stops()[a.Vertical(i, true)].field == s.below);
            }
            if (mode == 2) {
                HDC dc = CreateMetaFileW(nullptr);
                CHECK(dc);
                const bool drawn = Render::DrawWmf(dc, a);
                auto file = CloseMetaFile(dc);
                CHECK(file && drawn && GetMetaFileBitsEx(file, 0, nullptr) > 100);
                DeleteMetaFile(file);
            }
        }
    }
    std::cout << "PASS: " << codes << " template codes, empty/simple/nested, " << hits
              << " pixel hits, levels, navigation, undo, INDX and WMF\n";
    return 0;
}

int FencesAndOperators()
{
    const auto frac = Wrap(fraction, L"x", L"y");
    const auto tall = Wrap(fence, frac);
    // Text anywhere in this WMF would disable smoothing for the tall signs.
    {
        HDC dc = CreateMetaFileW(nullptr);
        CHECK(dc);
        const auto sample = tall + Wrap(Formula::sup, L"2") + Wrap(op + 5, L"x") +
                            Wrap(op, L"y" + Wrap(Formula::sub, L"мин"));
        const bool drawn = Render::DrawWmf(dc, Layout(sample));
        auto file = CloseMetaFile(dc);
        CHECK(file && drawn);
        const UINT bytes = GetMetaFileBitsEx(file, 0, nullptr);
        std::vector<WORD> words(bytes / 2);
        CHECK(bytes >= 18 && GetMetaFileBitsEx(file, bytes, words.data()) == bytes);
        DeleteMetaFile(file);
        int polygons = 0;
        for (size_t i = words[1]; i < words.size();) {
            CHECK(i + 3 <= words.size());
            const size_t n = words[i] + (size_t(words[i+1]) << 16);
            CHECK(n >= 3 && i + n <= words.size());
            if (words[i+2] == META_POLYPOLYGON) {
                CHECK(n >= 4);
                polygons += words[i+3];
            }
            CHECK(words[i+2] != META_TEXTOUT && words[i+2] != META_EXTTEXTOUT);
            i += n;
        }
        CHECK(polygons > 1); // More than the fraction rule alone.
    }
    for (bool upperFirst : {true, false}) {
        const auto up = Wrap(Formula::sup, L"3"), down = Wrap(Formula::sub, L"4");
        const auto line = Layout(tall + (upperFirst ? up + down : down + up) + L"x" + up + down);
        const auto signs = FenceSigns(line);
        CHECK(signs.size() == 2);
        const auto& stops = line.Stops();
        const auto start = tall.size() + 1;
        const double upper = stops[start + (upperFirst ? 0 : 3)].baseline;
        const double lower = stops[start + (upperFirst ? 3 : 0)].baseline;
        CHECK(Near(upper, signs.back().top + line.Em() / 4));
        CHECK(Near(lower, signs.back().bottom + line.Em() / 12));
        CHECK(upper < stops[start + 7].baseline && lower > stops[start + 10].baseline);
    }
    Formula selection;
    const auto nested = Wrap(fence, Wrap(halfFence, frac));
    selection.Load(nested + Wrap(fence, L"z"));
    selection.AlignFences();
    CHECK(!selection.CanUndo() && selection.SelectedFences().empty());
    selection.Move(3);
    selection.Move(4, true);
    CHECK(selection.SelectedFences() == std::vector<int>{1});
    selection.AlignFences();
    CHECK(selection.Data().marks[1].fenceAlign == FenceAlign::Fit);
    CHECK(selection.Data().marks[0].fenceAlign == FenceAlign::Symmetric);
    selection.Move(0);
    selection.Move(int(nested.size()), true);
    CHECK(selection.SelectedFences().size() == 2);
    selection.AlignFences(FenceAlign::Center);
    CHECK(selection.Data().marks[0].fenceAlign == FenceAlign::Center && selection.Data().marks[1].fenceAlign == FenceAlign::Center);
    CHECK(selection.Data().marks[nested.size()].fenceAlign == FenceAlign::Symmetric);
    CHECK(FormulaData::ReadContents(selection.Data().Contents()) == selection.Data());
    selection.Undo();
    CHECK(selection.Data().marks[0].fenceAlign == FenceAlign::Symmetric && selection.Data().marks[1].fenceAlign == FenceAlign::Fit);
    selection.Move(selection.Size(), true);
    selection.AlignFences();
    CHECK(selection.Data().marks[0].fenceAlign == FenceAlign::Fit && selection.Data().marks[1].fenceAlign == FenceAlign::Center);
    CHECK(selection.Data().marks[nested.size()].fenceAlign == FenceAlign::Fit);
    for (const auto& body : {std::wstring(L"123"), frac}) {
        const auto bars = Layout(Wrap(fence + 4, body));
        CHECK(FenceSigns(bars).size() == 2);
        for (const auto& bar : FenceSigns(bars)) CHECK(Near(bar.Width(), bars.Em() / 21));
    }
    for (wchar_t kind = first; kind <= braKet; ++kind) {
        const int pair = FenceIndex(kind);
        if (pair < 0 && kind != braKet) continue;
        const auto a = Layout(Wrap(kind, frac, L"x"));
        const auto signs = FenceSigns(a);
        const size_t count = pair < 0 ? 3 : (left[pair] != L' ') + (right[pair] != L' ');
        CHECK(signs.size() == count);
        for (auto ink : signs) {
            CHECK(Near(ink.Center().y, a.Axis()) && Near(ink.Height(), signs.front().Height()));
            const auto body = Layout(frac);
            const auto inside = body.Ink().Moved({0, a.Stops()[1].baseline - body.Baseline()});
            CHECK(ink.top < inside.top && ink.bottom > inside.bottom);
        }
    }
    const auto bra = Layout(Wrap(braKet, L"x", frac));
    CHECK(Signs(bra)[1].bottom > bra.Stops()[6].baseline);
    const auto face = Render::SystemFonts().Find({L"Cambria Math"});
    const auto& m = *face->math;
    for (int index = 0; index < int(operators.size()); ++index) {
        const wchar_t code = wchar_t(op + index * 5);
        if (index >= 5 && index <= 9) {
            Formula f;
            for (const int variant : {2, 4}) {
                const auto removed = wchar_t(code + variant);
                CHECK(!Operator(removed) && !Fields(removed) && !f.Wrap(removed));
                CHECK(!Formula::Valid(std::wstring(1, removed) + L"x\004a\004b\003", true));
            }
            continue;
        }
        const auto a = Layout(Wrap(code + 2, L"x", L"i=12345", L"n") + L"z");
        const auto sign = Signs(a).front();
        const auto& s = a.Stops();
        CHECK(a.HitLine(sign.Center()) == 0);
        for (auto [start, last] : {std::pair{1,2}, std::pair{3,10}, std::pair{11,12}}) {
            const auto line = a.SelectedLine(start, last);
            CHECK(line && a.HitLine(line->Center()) == start);
        }
        CHECK(!a.SelectedLine(4,10));
        CHECK(Near(sign.Center().y, a.Axis()));
        CHECK(sign.Height() >= 14. * m.displayMin / face->units - .01);
        CHECK(s[1].x > (std::max)(s[10].x, sign.right));
        CHECK(s[1].below == 3 && s[1].above == 11);
        const auto lowInk = Layout(L"i=12345"), highInk = Layout(L"n");
        CHECK(s[3].baseline + (lowInk.Ink().top - lowInk.Baseline()) * .58 >= sign.bottom);
        CHECK(s[11].baseline + (highInk.Ink().bottom - highInk.Baseline()) * .58 <= sign.top);
        const double low = (s[3].x + s[10].x) / 2, high = (s[11].x + s[12].x) / 2;
        CHECK(Near((low + high) / 2, sign.Center().x));
        if (index >= 1 && index <= 9) CHECK(high > low);
        const auto side = Layout(Wrap(code + 4, L"x", L"i=12345", L"n"));
        CHECK(side.HitLine(side.Cell(1).Center()) == 1);
        CHECK(side.HitLine(side.Cell(6).Center()) == 3);
        CHECK(side.HitLine(side.Cell(11).Center()) == 11);
        CHECK(side.Stops()[1].x > side.Stops()[10].x);
        CHECK(side.Stops()[1].x > side.Stops()[12].x);
        if (index >= 1 && index <= 9) CHECK(side.Stops()[3].x < side.Stops()[11].x);
    }
    int cells = 0;
    for (int row = 1; row <= 9; ++row) for (int column = 0; column < (row == 3 || row == 4 ? 5 : 3); ++column) {
        const int variant = column >= 3 ? (column - 2) * 2 :
                            column ? (row == 1 ? 2 : 1) + (column - 1) * 2 : 0;
        const wchar_t kind = wchar_t(op + 5 * row + variant);
        CHECK(Fields(kind) == (column ? (row == 1 || column >= 3 ? 3 : 2) : 1));
        const auto compact = Layout(Wrap(kind, L"x", L"i", L"n"));
        const auto text = Wrap(kind, Wrap(fraction, frac, frac), L"i", L"n");
        const auto big = Layout(text + L"z");
        const auto next = big.Stops()[text.size()];
        CHECK(Near(next.baseline, big.Baseline()));
        CHECK(next.x > Signs(big).front().right);
        if (row == 2) CHECK(Near(Signs(big).front().Height(), Signs(compact).front().Height()));
        else CHECK(Signs(big).front().Height() > Signs(compact).front().Height());
        if (row >= 5) CHECK(Signs(big).size() == 1); // preserve the closed contour
        ++cells;
    }
    const auto sub = Layout(L"x\001" + Wrap(op, L"i") + L"\003");
    CHECK(Near(sub.Runs().back().em, 8.12));
    CHECK(Near(Layout(L"∑").Runs().front().em, 14));
    CHECK(Near(Layout(Wrap(op, L"x")).Runs().back().em, 14));
    std::cout << "PASS: 30 fences, bra-ket, 18 operators, " << cells << " integral cells and italic correction\n";
    return 0;
}

int RootsAndFractions()
{
    const auto face = Render::SystemFonts().Find({L"Cambria Math"});
    const auto& m = *face->math;
    const double unit = 14. / face->units;
    for (const auto& body : {std::wstring(L"x"), Wrap(root, L"x"), Wrap(fraction, L"x", L"a"),
                             std::wstring(L"a\nb\nc\nd\ne\nf")}) {
        const auto a = Layout(Wrap(radical, body, L"123"));
        const auto signs = Signs(a);
        const auto& bar = a.Shapes().back().path;
        CHECK(!signs.empty() && bar.size() == 4);
        const auto hook = signs.back();
        CHECK(Near(hook.top, bar[0].y) && bar[0].x < hook.right && bar[1].x > hook.right);
        CHECK(Near(bar[2].y - bar[0].y, unit * m.radicalRule));
        const auto inner = Layout(body);
        const double baseline = a.Stops()[1].baseline;
        CHECK(baseline - inner.Baseline() >= bar[2].y + unit * m.radicalGap - .00001);
        CHECK(baseline + inner.Size().Height() - inner.Baseline() <= signs.front().bottom + .00001);
        const int degree = int(body.size()) + 2;
        CHECK(Near(a.Stops()[degree].x, unit * m.degreeBefore));
        const auto degreeInk = Layout(L"123");
        const auto degreeBottom = a.Stops()[degree].baseline + .58 * (degreeInk.Ink().bottom - degreeInk.Baseline());
        CHECK(Near(degreeBottom, signs.front().bottom -
                   (signs.front().bottom - hook.top) * m.degreeRaise / 100.));
        if (body.find(L'\n') != body.npos) CHECK(signs.size() > 3);
    }
    const auto normal = Layout(Wrap(fraction, L"x", L"a"));
    const auto compact = Layout(Wrap(smallFraction, L"x", L"a"));
    CHECK(compact.Size().Height() < normal.Size().Height());
    const auto& bar = compact.Shapes().front().path;
    CHECK(Near((bar[0].y + bar[2].y) / 2, compact.Axis()));
    CHECK(Near(bar[2].y - bar[0].y, unit * m.rule * .58));
    const auto pile = Layout(Wrap(stack, L"x", L"a"));
    CHECK(pile.Shapes().empty() && Ink(pile.Runs()[1]).top - Ink(pile.Runs()[0]).bottom >= unit * m.stackGap - .00001);
    const auto prescript = Layout(Wrap(preBoth, L"ijk", L"n") + L"A");
    CHECK(Near(prescript.Stops()[4].x, prescript.Stops()[6].x));
    CHECK(Ink(prescript.Runs()[0]).top - Ink(prescript.Runs()[1]).bottom >= unit * m.scriptGap - .00001);
    const auto nested = Layout(Wrap(root, Wrap(fence, Wrap(fraction, L"x\001i\003", L"a"))));
    CHECK(nested.Stops()[3].level == 0 && nested.Stops()[5].level == 1);
    CHECK(Near(nested.Stops()[5].em, 8.12));
    std::cout << "PASS: radicals, degree, joins, fraction, stack and left scripts\n";
    return 0;
}

int HorizontalSigns()
{
    const auto negated = Layout(Wrap(negation, L"="));
    const auto slashSign = Signs(negated);
    CHECK(slashSign.size() == 1 && negated.Shapes().empty());
    CHECK(Near(slashSign.front().Center().y, negated.Axis()));
    CHECK(Near(slashSign.front().Center().x, (negated.Stops()[1].x + negated.Stops()[2].x) / 2));
    CHECK(slashSign.front().Height() > Ink(negated.Runs().front()).Height());
    CHECK(Layout(Wrap(strike + 2, L"=")).Shapes().size() == 1);
    const std::wstring label(40, L'W');
    for (wchar_t kind : {arrow, wchar_t(arrow + 17), pairedArrow, brace, wchar_t(brace + 3),
                         wchar_t(accent + 1), wchar_t(under + 4), wchar_t(wideAccent + 2)}) {
        const auto a = Layout(Wrap(kind, label, L"i"));
        const auto signs = Signs(a);
        CHECK(signs.size() >= 3);
        for (const auto& r : a.Runs()) if (!r.first) CHECK(Near(r.em, 14));
        if (Arrows(kind)) {
            CHECK(Ink(a.Runs().front()).bottom < signs.front().top);
            CHECK(Near(a.Stops()[1].x + a.Stops()[label.size() + 1].x, a.Advance() - 1));
        }
    }
    const auto harpoons = Layout(Wrap(pairedArrow + 11, label, L"n"));
    CHECK(Signs(harpoons).size() == 2 && harpoons.Shapes().size() == 2);
    CHECK(harpoons.Shapes()[0].path[1].x - harpoons.Shapes()[0].path[0].x > 100);
    const auto hat = Layout(Wrap(wideAccent + 1, label));
    CHECK(Signs(hat).size() == 1 && Near(hat.Runs().back().em, 14));
    const auto rect = Layout(Wrap(frame + 1, L"x"));
    CHECK(rect.Shapes().size() == 4 && Signs(rect).empty());
    std::cout << "PASS: assembled accents, labels, harpoon extensions, large hat fallback and frame\n";
    return 0;
}
}

int TemplateTests()
{
    return AllTemplates() || FencesAndOperators() || RootsAndFractions() || HorizontalSigns();
}
