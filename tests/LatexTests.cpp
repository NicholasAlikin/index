#include "core/Latex.h"
#include "render/Output.h"
#include <iostream>

#define CHECK(expr) do { if (!(expr)) { std::cerr << "LatexTests " << __LINE__ << ": " #expr "\n"; return 1; } } while (0)

namespace {
bool RoundTrip(const FormulaData& original)
{
    const auto out = Latex::Write(original);
    if (!out.error.message.empty() || out.text.empty()) {
        std::wcerr << L"Write failed at " << out.error.offset << L" in " << Formula::Linear(original.text)
                   << L": " << out.error.message << L"\n";
        return false;
    }
    const auto in = Latex::Parse(out.text, original.profile);
    if (in.error.message.empty() && in.data == original) return true;
    std::wcerr << L"Round trip failed for " << out.text << L": " << in.error.message << L"\n";
    return false;
}

int Integral()
{
    // Same sequence of Wrap, Script and Tab as the integral in StandaloneSmoke,
    // with an explicit thin space before the differential.
    for (bool side : {false, true}) {
        Formula manual;
        auto profile = Profile::Factory();
        profile.sizes[0] = {16.5};
        manual.SetProfile(profile);
        CHECK(manual.Wrap(wchar_t(Tpl::op + (side ? 9 : 7))));
        CHECK(manual.Wrap(Tpl::fraction));
        CHECK(manual.Insert(L"x") && manual.Script(Formula::sup) && manual.Insert(L"2"));
        manual.Tab(false);
        manual.Tab(false);
        CHECK(manual.Wrap(Tpl::root));
        CHECK(manual.Insert(L"1-x") && manual.Script(Formula::sup) && manual.Insert(L"2"));
        for (int i = 0; i < 3; ++i) manual.Tab(false);
        CHECK(manual.Insert(L"\u2009dx"));
        manual.Tab(false);
        CHECK(manual.Insert(L"0"));
        manual.Tab(false);
        CHECK(manual.Insert(L"1"));
        manual.Tab(false);
        CHECK(manual.Caret() == manual.Size());
        CHECK(RoundTrip(manual.Data()));

        const auto in = Latex::Parse(side ? LR"(\int_0^1 \frac{x^2}{\sqrt{1-x^2}}\,dx)"
                                          : LR"(\int\limits_0^1 \frac{x^2}{\sqrt{1-x^2}}\,dx)", profile);
        CHECK(in.error.message.empty() && in.data == manual.Data());
        const auto a = Render::Layout(manual.Data()), b = Render::Layout(in.data);
        CHECK(a.Size() == b.Size() && a.Ink() == b.Ink() && a.Baseline() == b.Baseline());
        CHECK(a.Stops() == b.Stops() && a.Shapes().size() == b.Shapes().size());
        for (size_t i = 0; i < a.Shapes().size(); ++i) CHECK(a.Shapes()[i].path == b.Shapes()[i].path);

        Formula f;
        f.LoadData(in.data);
        int fields = 0;
        for (int i = 0; i < f.Size(); ++i) {
            if (!Formula::Opens(f.Text()[i]) && f.Text()[i] != Formula::separator) continue;
            f.Move(i + 1);
            CHECK(f.FieldStart() == i + 1 && f.Insert(L"q") && f.Text()[i + 1] == L'q');
            f.Undo();
            CHECK(f.Data() == in.data && f.Caret() == i + 1);
            ++fields;
        }
        CHECK(fields == 8);
        f.Move(f.Size());
        f.Tab(true);
        f.Move(f.FieldStart(), true);
        CHECK(f.Fragment().text == L"1" && f.Insert(L"π"));
        CHECK(FormulaData::ReadContents(f.Data().Contents()) == f.Data());
        CHECK(RoundTrip(f.Data()));
    }
    return 0;
}

int Expressions()
{
    struct Sample { std::wstring_view source, linear; };
    const Sample samples[] = {
        {LR"($A_{мин}^{k+1}=2,5\alpha x$)", L"A_{мин}^{k+1}=2,5αx"},
        {LR"(\(\sqrt[3]{\sqrt{x}}\))", L"√{√{x}}{3}"},
        {LR"(\[\left(\frac{x+1}{a}\right)=\sum_{i=1}^{n} x_i\])", L"(frac{x+1}{a})=∑{x_{i}}{i=1}{n}"},
        {LR"(\frac{x+1}{\sqrt{a}}=\sum_{i=1}^{n} x_i+\oint_{\Gamma} f(z)\,dz)",
         L"frac{x+1}{√{a}}=∑{x_{i}}{i=1}{n}+∮{f(z)\u2009dz}{Γ}"},
        {LR"(\left.\int_{a}^{b}{x+y}\right|_0)", L"∫{x+y}{a}{b}|_{0}"},
        {LR"(\left\{\frac{}{\sqrt{}}\right\})", L"{frac{}{√{}}}"},
        {LR"(\sum\nolimits^n_i{x}y+\int^1{z})", L"∑{x}{i}{n}y+∫{z}{}{1}"},
        {LR"(\oint\limits_\Gamma{\int_0^1{t}})", L"∮{∫{t}{0}{1}}{Γ}"},
        {LR"(x_{}^{}\\\frac{}{}\\)", L"x_{}^{}\nfrac{}{}\n"},
        {LR"(x\ y+\text{два слова})", L"x y+два слова"},
        {LR"(\text{цена 5\% \& \$ \{a\} \textbackslash{}x})", L"цена 5% & $ {a} \\x"},
        {LR"(\sqrt[{]}]{x})", L"√{x}{]}"},
        {LR"(\left\langle x\right\rangle y)", L"⟨x⟩y"},
        {LR"(\sin x+\cos(\alpha)+a\sin\cos x)", L"sinx+cos(α)+asincosx"},
        {LR"(\int_0^1{a+b}c)", L"∫{a+b}{0}{1}c"},
        {LR"(\int\int{f}+\iint{f})", L"∫{∫{f}}+∬{f}"},
        {LR"(\sum_i(x_i+y_i)=\prod_i{x_i})", L"∑{(x_{i}+y_{i})}{i}=∏{x_{i}}{i}"},
    };
    for (const auto& sample : samples) {
        const auto result = Latex::Parse(sample.source);
        CHECK(result.error.message.empty());
        CHECK(Formula::Linear(result.data.text) == sample.linear);
        CHECK(RoundTrip(result.data));
    }
    const auto text = Latex::Parse(LR"(\text{тест})");
    CHECK(text.data.marks.size() == 4 && text.data.marks.front().style == Style::Text);
    const auto trig = Latex::Parse(LR"(\sin x)").data;
    CHECK(ResolveStyles(trig.text, trig.marks) ==
          (std::vector{Style::Function, Style::Function, Style::Function, Style::Variable}));
    CHECK(Latex::Write(trig).text == LR"(\sin x)" && !Latex::Write(trig).formatting);
    Formula literal;
    CHECK(literal.Insert(L"𝑥\\#&%_{}$^~ αx\\a\nsin(α)"));
    CHECK(RoundTrip(literal.Data()));
    literal.Move(0, true);
    literal.SetStyle(Style::Text);
    CHECK(RoundTrip(literal.Data()));
    Formula greek;
    CHECK(greek.Insert(L"αβχδεϕφγηικλμνοπϖθϑρσςτυωξψζϱϵΑΒΧΔΕΦΓΗΙΚΛΜΝΟΠΘΡΣΤϒΩΞΨΖΥ"));
    CHECK(RoundTrip(greek.Data()));
    // Linear intentionally does not distinguish the two placements.
    CHECK(Latex::Parse(LR"(\sum_i^n{x})").data.text.starts_with(wchar_t(Tpl::op + 2)));
    CHECK(Latex::Parse(LR"(\sum\nolimits^n_i{x})").data.text.starts_with(wchar_t(Tpl::op + 4)));
    CHECK(Latex::Parse(LR"(\oint_\Gamma{a})").data.text.starts_with(wchar_t(Tpl::op + 28)));
    CHECK(Latex::Parse(LR"(\oint\limits_\Gamma{a})").data.text.starts_with(wchar_t(Tpl::op + 26)));
    for (wchar_t kind = Tpl::first; kind < Tpl::end; ++kind) {
        const int row = (kind - Tpl::op) / 5;
        if (Tpl::FenceIndex(kind) < 0 && !(Tpl::Operator(kind) && row != 2 && (row <= 5 || row >= 10))) continue;
        Formula f;
        CHECK(f.Wrap(kind));
        CHECK(RoundTrip(f.Data()));
        for (int i = 0; i < Tpl::Fields(kind); ++i) {
            CHECK(f.Insert(i == 0 ? L"a+b" : i == 1 ? L"γ" : L"n"));
            f.Tab(false);
        }
        CHECK(f.Insert(L"z") && RoundTrip(f.Data()));
    }
    return 0;
}

int Fragments()
{
    Formula f;
    f.Load(L"x=abc+y");
    f.Move(2);
    f.Move(5, true);
    f.SetStyle(Style::Other, {L"Arial", true, false});
    f.SetSize(SizeKind::Other, 1250);
    const auto before = f.Data(), fragment = f.Fragment();
    const auto out = Latex::Write(fragment);
    CHECK(out.error.message.empty() && out.formatting && out.text == L"abc");
    CHECK(FormulaData::ReadContents(fragment.Contents()) == fragment);
    CHECK(f.Data() == before && f.Selected());
    const auto in = Latex::Parse(LR"(\frac{\alpha}{\sqrt{3}})");
    CHECK(in.error.message.empty() && f.Paste(in.data));
    CHECK(!f.Selected() && Formula::Linear(f.Text()) == L"x=frac{α}{√{3}}+y");
    f.Undo();
    CHECK(f.Data() == before && f.Fragment() == fragment && f.Caret() == 5);

    std::wstring deep = L"x";
    for (int i = 0; i < Formula::maxDepth; ++i) deep = L"\\sqrt{" + deep + L"}";
    const auto valid = Latex::Parse(deep);
    CHECK(valid.error.message.empty() && RoundTrip(valid.data));
    CHECK(!Latex::Parse(L"\\sqrt{" + deep + L"}").error.message.empty());
    f.Load(L"");
    CHECK(f.Wrap(Tpl::root));
    const auto emptyRoot = f.Data();
    CHECK(!f.Paste(valid.data) && f.Data() == emptyRoot);
    f.Undo();
    CHECK(f.Text().empty());
    CHECK(f.Wrap(Tpl::op + 10)); // Fixed-size integral has no exact spelling.
    CHECK(!Latex::Write(f.Data()).error.message.empty());
    return 0;
}

int Matrices()
{
    const auto nested = Latex::Parse(LR"(\begin{matrix}
        \sum_i x & \begin{matrix}a & b \\ c & d\end{matrix} \\
        \text{А \& Б} & \frac{1}{\sqrt{2}} \\
        \end{matrix})");
    CHECK(nested.error.message.empty() && nested.data.Valid());
    CHECK(Formula::Linear(nested.data) == L"matrix{{∑{x}{i}}{matrix{{a}{b}}{{c}{d}}}}{{А & Б}{frac{1}{√{2}}}}");
    CHECK(RoundTrip(nested.data));
    const auto blank = Latex::Parse(LR"(\begin{matrix} & b \\ \& & \end{matrix})");
    CHECK(Formula::Linear(blank.data) == L"matrix{{}{b}}{{&}{}}");
    CHECK(!Latex::Write(blank.data).formatting && RoundTrip(blank.data));
    CHECK(RoundTrip(Latex::Parse(LR"(\begin{matrix}\end{matrix})").data));

    Formula f;
    MatrixSpec spec;
    CHECK(f.InsertMatrix(spec) && f.Insert(L"α\nβ"));
    f.Tab(false);
    CHECK(f.Insert(L"a&b"));
    const auto multiline = Latex::Write(f.Data());
    CHECK(multiline.text.find(LR"(\begin{gathered}\alpha\\\beta\end{gathered})") != std::wstring::npos);
    CHECK(!multiline.formatting && RoundTrip(f.Data()));
    spec.Resize(2, 2);
    spec.colLines[1] = MatrixLine::Dashed;
    CHECK(f.ChangeMatrix(spec));
    const auto styled = Latex::Write(f.Data());
    CHECK(styled.text == multiline.text && styled.formatting);
    f.Undo();
    CHECK(Latex::Parse(styled.text).data == f.Data());
    auto corrupt = f.Data();
    corrupt.marks.front().matrix = MatrixSpec{1, 1};
    CHECK(!Latex::Write(corrupt).error.message.empty());

    std::wstring full = L"\\begin{matrix}" + std::wstring(Formula::maxLength - 1, L'&') + L"\\end{matrix}";
    CHECK(RoundTrip(Latex::Parse(full).data));
    CHECK(!Latex::Parse(full + L"^{}").error.message.empty());
    full.insert(full.find(L'&'), 1, L'&');
    CHECK(!Latex::Parse(full).error.message.empty());
    std::wstring deep = L"a";
    for (int i = 0; i < Formula::maxDepth; ++i) deep = L"\\begin{matrix}" + deep + L"\\end{matrix}";
    CHECK(RoundTrip(Latex::Parse(deep).data));
    CHECK(!Latex::Parse(L"\\begin{matrix}" + deep + L"\\end{matrix}").error.message.empty());
    std::wstring groups;
    for (int i = 0; i < 2048; ++i) groups += L"\\begin{gathered}";
    CHECK(!Latex::Parse(groups).error.message.empty());
    return 0;
}

int Errors()
{
    const std::wstring source = L"  \\(я𝑥+\r\n\\unknown{x}\\) ";
    const auto error = Latex::Parse(source).error;
    CHECK(!error.message.empty() && error.offset == source.find(L"\\unknown"));
    CHECK(source.substr(error.offset, error.length) == L"\\unknown");
    for (std::wstring_view invalid : {LR"(\frac{x})", LR"(\sqrt[3{x})", LR"(\left(x)", LR"(x\right))",
            LR"(\oint_0^1{x})", LR"(\sum_{i=1}^{n)", LR"(x^)", LR"($x\))", LR"(\begin{matrix}x\end{gathered})",
            LR"(\begin{matrix}a & b \\ c\end{matrix})", LR"(\begin{matrix}x)", LR"(\begin{other}x\end{other})",
            LR"(\sum_i_j{x})", LR"(\int\nolimits\limits_0^1 x)", LR"(\left\unknown xyz\right))",
            LR"(\input{file})", L"\001a\003", L"\ue118a\004b\003", L"\xd800", L"\xdc00"}) {
        const auto e = Latex::Parse(invalid).error;
        CHECK(!e.message.empty() && e.offset <= invalid.size() && e.length <= invalid.size() - e.offset);
    }
    const std::wstring full(Formula::maxLength, L'x');
    CHECK(Latex::Parse(full).data.text == full && !Latex::Parse(full + L"x").error.message.empty());
    CHECK(!Latex::Parse(std::wstring(Latex::maxSource + 1, L' ')).error.message.empty());
    CHECK(!Latex::Parse(std::wstring(20000, L'{')).error.message.empty());
    std::wstring fields;
    for (int i = 0; i < Formula::maxLength; ++i) fields += L"^{}";
    CHECK(RoundTrip(Latex::Parse(fields).data));
    CHECK(!Latex::Parse(fields + L"^{}").error.message.empty());
    return 0;
}
}

int LatexTests()
{
    const auto slanted = Latex::Parse(LR"(a\leqslant b\geqslant c)");
    CHECK(slanted.data.text == L"a⩽b⩾c" && RoundTrip(slanted.data));
    CHECK(Latex::Write(slanted.data).text.find(L"\\leqslant") != std::wstring::npos);
    if (Integral() || Expressions() || Fragments() || Matrices() || Errors()) return 1;
    std::cout << "PASS: LaTeX round trips, integral layout and editing, limits, fences, matrices, undo and diagnostics\n";
    return 0;
}
