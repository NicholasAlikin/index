#include "core/Mtef.h"
#include "core/Latex.h"
#include <algorithm>
#include <iostream>

#define CHECK(expr) do { if (!(expr)) { std::cerr << "MTEF " << __LINE__ << ": " #expr "\n"; return 1; } } while (0)

int MtefTests()
{
    using namespace Mtef;
    // Each superscript has a null lower slot and a nonempty upper slot.
    Bytes deep{5,1,0,7,9,0,0,10,1,0};
    for (int i = 0; i <= Formula::maxDepth; ++i)
        deep.insert(deep.end(), {3,0,28,0,0,1,1,1,0});
    deep.insert(deep.end(), {2,0,131,'x',0});
    deep.resize(deep.size() + 2 * (Formula::maxDepth + 1) + 2);
    CHECK(Read(deep).error.find(L"Вложенность полей") != std::wstring::npos);
    // Reading the selector alone masks broken delimiter glyphs on round trip.
    Formula bars;
    bars.Wrap(Tpl::fence + 4, FenceAlign::Symmetric);
    const auto encoded = Write(bars.Data());
    const Bytes sides{2,0,150,7,0xec,2,0,150,8,0xec};
    CHECK(std::ranges::search(encoded.bytes, sides).begin() != encoded.bytes.end());
    for (double points : {12.0, 12.5, 14.0}) {
        auto formula = Latex::Parse(L"x^2").data;
        formula.profile.sizes[0] = {points, Unit::Pt};
        const auto back = Read(Write(formula).bytes);
        CHECK(back.error.empty() && back.data.profile.Full() == points);
    }
    for (auto sample : {LR"(x=\frac{a+b}{c^2})",LR"(\sum_{i=1}^{n}{x_i})",
                        LR"(\int_0^1{\sqrt[3]{x}})",LR"(\left(\alpha+\beta\right))",
                        LR"(\begin{matrix}x&y\\1&2\end{matrix})", LR"(a+b\\c+d)",
                        LR"(\begin{matrix}a&\int{\int{\left(\frac{x_0^{\left(j\right)}}{s^2}\right)}}\end{matrix})"}) {
        const auto f = Latex::Parse(sample);
        CHECK(f.error.message.empty());
        const auto exported = Write(f.data);
        CHECK(exported.error.empty() && !exported.bytes.empty());
        const auto back = Read(exported.bytes);
        CHECK(back.error.empty() && back.data.text == f.data.text);
        for (size_t end = 0; end < exported.bytes.size(); ++end)
            CHECK(!Read(std::span(exported.bytes).first(end)).error.empty());
    }
    // Independent MTEF with a null subscript, encoded Symbol and explicit superscript.
    Bytes sample{5,1,0,7,9,'D','S','M','T','7',0,0,10,1,0,2,4,134,0xB1,3,'a',
                 3,0,28,0,0,1,1,11,1,0,2,0,136,'2',0,0,0,0,0};
    CHECK(Read(sample).data.text == L"α\2" L"2\3");
    CHECK(Read(sample).data.marks.front().style == Style::Math);
    Bytes spaces{5,1,0,7,9,0,0,10,1,0,2,0,152,4,0xef,2,0,152,4,0xef,0,0};
    CHECK(Read(spaces).data.text == L"\u2004\u2004");
    spaces[13] = 0xfe;
    auto error = Read(spaces).error;
    CHECK(error.find(L"U+EFFE") != std::wstring::npos && error.find(L'□') == std::wstring::npos);
    Bytes unknown{5,1,0,7,9,0,0,10,1,0,2,4,134,0xfe,0xef,0x2d,0,0};
    CHECK(Read(unknown).error.find(L"⟦−⟧") != std::wstring::npos);
    Bytes faces{5,1,0,7,9,0,0,10,1,0,2,0,130,'*',0,2,0,134,'=',0,2,0,129,'+',0,
                2,0,135,'f',0,2,0,130,'s',0,0,0};
    const auto mixed = Read(faces);
    CHECK(mixed.error.empty() && mixed.data.text == L"*=+fs");
    CHECK(mixed.data.marks[0].style == Style::Math && mixed.data.marks[1].style == Style::Math);
    CHECK(mixed.data.marks[2].style == Style::Text && mixed.data.marks[3].style == Style::Vector &&
          mixed.data.marks[4].style == Style::Function);
    sample[23] = 87;
    const auto unsupported = Read(sample);
    CHECK(unsupported.data.text.empty() && unsupported.error.find(L"87") != std::wstring::npos);
    Formula f;
    f.Load(L"x");
    f.Move(0,true);
    CHECK(f.Wrap(Tpl::stack));
    const auto rejected = Write(f.Data());
    CHECK(rejected.bytes.empty() && rejected.error.find(L"x") != std::wstring::npos);
    MatrixSpec m;
    m.Resize(4,3);
    m.rowLines.back() = MatrixLine::Dotted;
    m.colLines.front() = MatrixLine::Dashed;
    f.Load(L"");
    CHECK(f.InsertMatrix(m) && f.Insert(L"12"));
    const auto matrix = Read(Write(f.Data()).bytes);
    CHECK(matrix.error.empty() && matrix.data.text == f.Text() && matrix.data.marks.front().matrix == MatrixMark(m));
    Bytes column{5,1,0,7,9,0,0,10,1,0,5,0,1,0,1,1,1,0,0,1,0,2,0,136,'x',0,0,0,0,0};
    const auto single = Read(column);
    CHECK(single.error.empty() && single.data.marks.front().matrix &&
          single.data.marks.front().matrix->horizontal == MatrixSpec::Horizontal::Left);
    for (uint8_t variant : Bytes{82,85}) {
        Bytes integral{5,1,0,7,9,0,0,10,1,0,3,0,15,variant,0,1,0,2,0,136,'x',0,0,
                       1,0,2,0,136,'a',0,0,1,1,0,0,0};
        const auto imported = Read(integral);
        CHECK(imported.error.empty() && imported.data.text.find(L'a') != std::wstring::npos);
    }
    return 0;
}
