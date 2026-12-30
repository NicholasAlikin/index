#include "core/Formula.h"
#include <filesystem>
#include <iostream>

#define CHECK(expr) do { if (!(expr)) { std::cerr << __LINE__ << ": " #expr "\n"; return 1; } } while (0)

int LayoutTests();
int LatexTests();
int MtefTests();
void RenderPaletteProof();

static int MatrixTests()
{
    using enum MatrixAction;
    Formula f;
    MatrixSpec spec;
    spec.Resize(2, 2);
    spec.horizontal = MatrixSpec::Horizontal::Decimal;
    spec.vertical = MatrixSpec::Vertical::Bottom;
    spec.equalRows = spec.equalCols = true;
    spec.rowLines = {MatrixLine::Solid, MatrixLine::Dashed, MatrixLine::Dotted};
    spec.colLines = {MatrixLine::Dotted, MatrixLine::None, MatrixLine::Solid};
    CHECK(!f.CurrentMatrix() && !f.ChangeMatrix(spec) && !f.EditMatrix(Below));
    f.SetStyle(Style::Vector);
    CHECK(f.Insert(L"a"));
    f.Move(0, true);
    CHECK(f.InsertMatrix(spec));
    CHECK(f.Caret() == 2 && f.Data().marks[1].style == Style::Vector);
    for (auto value : {L"b", L"c", L"d"}) {
        f.Tab(false);
        CHECK(f.Insert(value));
    }
    const auto original = f.Data();
    CHECK(original.Valid() && Formula::Linear(original) == L"matrix{{a}{b}}{{c}{d}}");
    CHECK(FormulaData::ReadContents(original.Contents()) == original);
    f.Move(1);
    f.Move(2, true);
    CHECK(f.MoveSelection(8) && Formula::Linear(f.Data()) == L"matrix{{}{b}}{{c}{da}}");
    CHECK(f.CurrentMatrix() == spec && f.Fragment().marks[0].style == Style::Vector);
    f.Undo();
    CHECK(f.Data() == original);
    f.Move(8);
    f.Tab(false);
    CHECK(!f.CurrentMatrix());
    f.Move(4); // after b
    for (auto [action, expected] : {
            std::pair{Above, L"matrix{{}{x}}{{a}{b}}{{c}{d}}"},
            std::pair{Below, L"matrix{{a}{b}}{{}{x}}{{c}{d}}"},
            std::pair{Left,  L"matrix{{a}{x}{b}}{{c}{}{d}}"},
            std::pair{Right, L"matrix{{a}{b}{x}}{{c}{d}{}}"}}) {
        CHECK(f.EditMatrix(action));
        if (action == Below || action == Right) {
            CHECK(f.Text()[f.Caret()-1] == L'b');
            f.Tab(false);
            if (action == Below) f.Tab(false);
        }
        CHECK(f.Insert(L"x"));
        CHECK(f.Data().Valid() && Formula::Linear(f.Data()) == expected);
        const auto modified = *f.CurrentMatrix();
        if (action == Above || action == Below)
            CHECK(modified.rowLines[1] == MatrixLine::Dashed && modified.rowLines[2] == MatrixLine::Dashed);
        CHECK(modified.rowLines.front() == spec.rowLines.front() && modified.rowLines.back() == spec.rowLines.back());
        CHECK(modified.colLines.front() == spec.colLines.front() && modified.colLines.back() == spec.colLines.back());
        CHECK(f.EditMatrix(action == Above || action == Below ? DeleteRow : DeleteCol));
        CHECK(f.Data() == original);
        f.Undo();
        f.Undo();
        f.Undo();
        CHECK(f.Data() == original && f.Caret() == 4);
    }
    CHECK(f.EditMatrix(DeleteRow) && Formula::Linear(f.Data()) == L"matrix{{c}{d}}");
    CHECK(f.Caret() == f.FieldEnd());
    CHECK(!f.EditMatrix(DeleteRow));
    f.Undo();
    CHECK(f.EditMatrix(DeleteCol) && Formula::Linear(f.Data()) == L"matrix{{a}}{{c}}");
    CHECK(!f.EditMatrix(DeleteCol));
    f.Undo();
    auto wide = spec;
    wide.Resize(3, 5);
    CHECK(!f.MatrixWouldLoseData(wide) && f.ChangeMatrix(wide));
    CHECK(Formula::Linear(f.Data()) == L"matrix{{a}{b}{}{}{}}{{c}{d}{}{}{}}{{}{}{}{}{}}");
    CHECK(!f.MatrixWouldLoseData(spec) && f.Caret() == 4);
    CHECK(FormulaData::ReadContents(f.Data().Contents()) == f.Data());
    f.Undo();
    auto small = spec;
    small.Resize(1, 1);
    CHECK(f.MatrixWouldLoseData(small) && f.ChangeMatrix(small));
    CHECK(Formula::Linear(f.Data()) == L"matrix{{a}}" && f.CurrentMatrix() == small);
    f.Undo();
    f.Move(0);
    f.Move(f.Size(), true);
    CHECK(f.CurrentMatrix() == spec && f.ChangeMatrix(wide));
    f.Undo();
    CHECK(f.Selected() && f.Fragment() == original);
    f.Move(4);
    CHECK(f.Wrap(Tpl::fraction) && f.Insert(L"𝑥\ny") && f.CurrentMatrix() == spec);
    CHECK(f.ChangeMatrix(wide) && f.Caret() == 9);
    CHECK(f.InsertMatrix(small) && f.CurrentMatrix() == small);
    CHECK(f.InsertMatrix(small) && f.Insert(L"z") && f.EditMatrix(Below));
    CHECK(f.CurrentMatrix()->rows == 2 && f.CurrentMatrix()->cols == 1);
    CHECK(FormulaData::ReadContents(f.Data().Contents()) == f.Data());
    f.Move(0);
    f.Move(f.Size(), true);
    Formula other;
    CHECK(other.Paste(f.Fragment()) && other.Data() == f.Data());
    auto bad = original;
    bad.marks[0].matrix = small;
    CHECK(!bad.Valid() && !other.Paste(bad) && !FormulaData::ReadContents(bad.Contents()));
    bad.marks[0] = {};
    CHECK(!bad.Valid() && !other.Paste(bad) && !FormulaData::ReadContents(bad.Contents()));
    const auto metadata = original.Metadata();
    const size_t run = 1 + metadata.front();
    for (auto [offset, value] : {std::pair{0, 2}, {1, 1}, {3, 0}, {4, 65535}, {5, 7}, {5, 24}, {5, 128}, {6, 65535}}) {
        auto corrupt = metadata;
        corrupt[run + offset] = wchar_t(value);
        CHECK(!bad.ReadMetadata(corrupt));
    }
    MatrixSpec tooBig;
    tooBig.Resize(65535, 65535);
    CHECK(!tooBig.Valid() && !other.InsertMatrix(tooBig));
    tooBig.Resize(1, Formula::maxLength);
    f.Load(L"");
    CHECK(f.InsertMatrix(tooBig));
    CHECK(!f.EditMatrix(Above) && !f.EditMatrix(Right) && !f.Wrap(Tpl::root));
    CHECK(FormulaData::ReadContents(f.Data().Contents()) == f.Data());
    f.Erase(false);
    CHECK(f.Selected() && f.Fragment() == f.Data());
    f.Erase(false);
    CHECK(f.Text().empty());
    std::cout << "PASS: matrix edits, nested fields, limits, metadata and undo\n";
    return 0;
}

int wmain(int argc, wchar_t** argv)
{
    if (argc == 2 && std::wstring_view(argv[1]) == L"--palette") {
        RenderPaletteProof();
        return 0;
    }
    const auto& tensor = Profile::Factory();
    CHECK(tensor.Full() == 14 && tensor.Points({}, 1) == 8.12 && tensor.Points({}, 2) == 5.88);
    CHECK((tensor.Font(Style::User1) == FontStyle{L"Times New Roman", true, true}));
    CHECK((tensor.Font(Style::User2) == FontStyle{L"Symbol", true, false}));
    CHECK(tensor.Font(Style::Greek).italic && !tensor.Font(Style::UpperGreek).italic);
    CHECK(tensor.upper == 45 && tensor.lower == 25 && tensor.gap == 8);
    CHECK(Profile::Parse(tensor.Eqp()) == tensor);
    CHECK(!Profile::Parse(L"[Styles]\nText=Times"));
    auto invalid = tensor.Eqp();
    invalid.replace(invalid.find(L"14 pt"), 5, L"0 pt");
    CHECK(!Profile::Parse(invalid));
    invalid = tensor.Eqp();
    invalid.replace(invalid.find(L"Symbol,I"), 8, L"Symbol,Q");
    CHECK(!Profile::Parse(invalid));
    CHECK(ParseDecimal(L"12,5") == 12.5 && Decimal(10.50) == L"10.5");
    CHECK(!ParseDecimal(L"NaN") && !ParseDecimal(L"15..0"));
    if (argc == 2) {
        int profiles = 0;
        const auto folder = std::filesystem::path(argv[0]).parent_path() / L"TestProfiles";
        std::filesystem::create_directories(folder);
        CHECK(!std::filesystem::equivalent(folder, argv[1]));
        for (auto& file : std::filesystem::directory_iterator(argv[1])) {
            if (file.path().extension() != L".eqp") continue;
            const auto imported = Profile::Read(file.path().wstring());
            CHECK(imported);
            if (file.path().filename() == L"Times+Symbol+Tensor 14 .eqp") CHECK(*imported == tensor);
            const auto out = folder / file.path().filename();
            CHECK(imported->Write(out.wstring()));
            CHECK(Profile::Read(out.wstring()) == imported);
            ++profiles;
        }
        CHECK(profiles);
        std::cout << "PASS: " << profiles << " installed EQP profiles, import/export\n";
    }

    for (wchar_t code = Tpl::first; code < Tpl::end; ++code) {
        Formula sample;
        const int slots = Tpl::Fields(code);
        CHECK(sample.Wrap(code) == (slots != 0));
        if (!slots) continue;
        sample.Erase(false);
        CHECK(sample.Selected() && sample.Fragment() == sample.Data());
        sample.Erase(false);
        CHECK(sample.Text().empty());
        sample.Undo();
        sample.Move(1);
        for (int i = 0; i < slots; ++i) {
            CHECK(sample.Depth() == int(Tpl::Small(code, i)));
            CHECK(sample.Insert(L"x"));
            sample.Tab(false);
        }
        CHECK(sample.Caret() == sample.Size());
        CHECK(FormulaData::ReadContents(sample.Data().Contents()) == sample.Data());
        const auto filled = sample.Data();
        for (int p = 1; p <= sample.Size(); ++p) {
            if (p != 1 && p != sample.Size() && sample.Text()[p-1] != Formula::separator) continue;
            sample.Move(p);
            sample.Erase(false);
            CHECK(sample.Data() == filled && sample.Fragment() == filled);
            sample.Erase(false);
            CHECK(sample.Text().empty());
            sample.Undo();
            CHECK(sample.Data() == filled && sample.Selected());
        }
        sample.Move(sample.Size());
        for (int i = 0; i < slots; ++i) sample.Tab(true);
        CHECK(sample.Caret() == 2);
    }
    {
        Formula t;
        CHECK(t.Insert(L"x+1"));
        t.Move(0,true);
        CHECK(t.Wrap(Tpl::fraction));
        t.Tab(false);
        CHECK(t.Wrap(Tpl::root) && t.Insert(L"a"));
        t.Tab(false);
        t.Tab(false);
        CHECK(t.Caret() == t.Size() && Formula::Linear(t.Text()) == L"frac{x+1}{√{a}}");
        for (int i = 0; i <= t.Size(); ++i) {
            for (int j = 0; j <= t.Size(); ++j) {
                t.Move(i);
                t.Move(j,true);
                CHECK(Formula::Valid(t.Fragment().text, true));
            }
        }
        t.Move(2);
        t.Move(7,true);
        CHECK(t.Fragment().text == t.Text());
        CHECK(t.Wrap(Tpl::fence));
        CHECK(Formula::Linear(t.Text()) == L"(frac{x+1}{√{a}})");
        CHECK(FormulaData::ReadContents(t.Data().Contents()) == t.Data());
        CHECK(!Formula::Valid({&Formula::separator,1},true));
        CHECK(!Formula::Valid(std::wstring{Tpl::fraction,Formula::close},true));
        CHECK(!Formula::Valid(std::wstring{Tpl::root,Formula::separator,Formula::close},true));
        CHECK(!Formula::Valid(std::wstring{Tpl::root,Formula::close},false));
    }
    std::cout << "PASS: template slots, selection, editing and storage\n";
    Formula f;
    auto text = [&] { return Formula::Linear(f.Text()); };
    CHECK(FormulaData::ReadContents(f.Data().Contents()) == f.Data());
    {
        Formula plain;
        CHECK(plain.Insert(L"xᵢ + β² = 𝑥"));
        const auto contents = plain.Data().Contents();
        CHECK(std::string_view(reinterpret_cast<const char*>(contents.data()), 4) == "INDX");
        CHECK(contents[2] == 1 && contents[3] == plain.Size());
        CHECK(FormulaData::ReadContents(contents) == plain.Data());
        for (size_t n = 0; n < contents.size(); ++n)
            CHECK(!FormulaData::ReadContents(std::wstring_view(contents).substr(0, n)));
        CHECK(!FormulaData::ReadContents(contents + L"!"));
        for (const int offset : {0, 1, 2, 3, 4 + plain.Size(), 5 + plain.Size()}) {
            auto bad = contents;
            bad[offset] = 0xffff;
            CHECK(!FormulaData::ReadContents(bad));
        }
        auto bad = contents;
        bad[4] = Formula::sub;
        CHECK(!FormulaData::ReadContents(bad));
        bad[4] = 0xd800;
        CHECK(!FormulaData::ReadContents(bad));
    }
    CHECK(f.Insert(L"x"));
    CHECK(f.Script(Formula::sub));
    CHECK(text() == L"x_{}" && f.FieldStart() == 2 && f.FieldEnd() == 2);
    CHECK(f.Insert(L"i"));
    CHECK(f.Insert(L"+1"));
    CHECK(f.Insert(L"βЯ"));
    f.Step(true, false, false);
    CHECK(!f.FieldStart());
    CHECK(f.Insert(L"="));
    CHECK(text() == L"x_{i+1βЯ}=");
    f.Tab(true);
    CHECK(f.Caret() == f.FieldEnd() && f.FieldStart() == 2);
    f.Erase(false);
    CHECK(text() == L"x_{i+1β}=");
    f.Move(f.FieldStart());
    CHECK(f.Insert(L"n"));
    f.Tab(false);
    CHECK(f.Insert(L" "));
    CHECK(text() == L"x_{ni+1β} =");

    f.Load(L"ab");
    f.Move(1, true);
    CHECK(f.Script(Formula::sup));
    CHECK(text() == L"a^{b}" && f.Caret() == f.FieldEnd());
    f.Undo();
    CHECK(text() == L"ab" && f.Selected());
    CHECK(f.Script(Formula::sub, true));
    f.Tab(false);
    CHECK(f.Insert(L"m+2"));
    CHECK(f.Script(Formula::sub));
    CHECK(f.Insert(L"12"));
    CHECK(text() == L"a_{b}^{m+2_{12}}");
    CHECK(FormulaData::ReadContents(f.Data().Contents()) == f.Data());
    f.Tab(false);
    CHECK(f.FieldStart() == 5);
    f.Tab(false);
    CHECK(!f.FieldStart() && f.Caret() == f.Size());
    // Every possible mouse selection must be a self-contained fragment.
    const auto sample = f.Text();
    for (int i = 0; i <= static_cast<int>(sample.size()); ++i) {
        for (int j = 0; j <= static_cast<int>(sample.size()); ++j) {
            f.Load(sample);
            f.Move(i);
            f.Move(j, true);
            const auto [start, end] = f.Selection();
            CHECK(start <= i && start <= j && end >= i && end >= j);
            CHECK(Formula::Valid(sample.substr(start, end - start), true));
            CHECK(f.Insert(L"!"));
            CHECK(Formula::Valid(f.Text(), true));
            f.Undo();
            CHECK(f.Text() == sample && f.Caret() == j);
        }
    }

    f.Load(L"x");
    CHECK(f.Script(Formula::sup));
    f.Erase(false);
    CHECK(text() == L"x^{}" && Formula::Linear(f.Fragment()) == L"^{}");
    f.Erase(false);
    CHECK(text() == L"x");
    f.Undo();
    CHECK(text() == L"x^{}" && f.Selected());
    f.Move(2);
    f.Erase(true);
    CHECK(text() == L"x");
    CHECK(f.Insert(L"𝑥"));
    f.Step(false, false, false);
    CHECK(f.Caret() == 1);
    f.Erase(true);
    CHECK(text() == L"x");
    for (int i = 0; i < Formula::maxDepth; ++i) CHECK(f.Script(Formula::sup));
    CHECK(!f.Script(Formula::sup));
    CHECK(!f.Insert(L"\x01\x03"));
    CHECK(!Formula::Valid(L"\x03", true));
    CHECK(!Formula::Valid(L"\x01", true));
    CHECK(!f.Insert(L"\r"));
    CHECK(!f.Insert(std::wstring(1, 0xd800)));
    CHECK(f.Insert(std::wstring(Formula::maxLength - 1, L'a')));
    CHECK(!f.Insert(L"b"));
    for (bool upper : {false, true}) for (bool empty : {false, true}) {
        f.Load(L"x");
        CHECK(f.Script(Formula::sub, true));
        if (upper || !empty) CHECK(f.Insert(L"i"));
        f.Tab(false);
        if (!upper || !empty) CHECK(f.Insert(L"n"));
        if (!upper) f.Tab(true);
        f.Move(f.FieldStart());
        const auto original = f.Data();
        f.Erase(false);
        CHECK(f.Data() == original && f.Selected());
        CHECK(Formula::Linear(f.Fragment()) == (upper ? (empty ? L"^{}" : L"^{n}") : (empty ? L"_{}" : L"_{i}")));
        f.Erase(false);
        CHECK(text() == (upper ? L"x_{i}" : L"x^{n}"));
        f.Undo();
        CHECK(f.Data() == original);
        f.Move(f.Size());
        f.Erase(false);
        CHECK(f.Fragment().text == f.Text().substr(1));
        f.Erase(false);
        CHECK(text() == L"x");
    }
    f.Load(L"a\ue100x\ue118b\004cd\003\003z");
    f.Move(8);
    f.Erase(false);
    CHECK(!f.Selected() && text() == L"a(xfrac{b}{c})z");
    f.Move(6);
    f.Erase(false);
    CHECK(Formula::Linear(f.Fragment()) == L"frac{b}{c}");
    f.Erase(false);
    CHECK(text() == L"a(x)z");
    f.Load(L"abc");
    f.Move(1);
    CHECK(f.Insert(L"\n\n") && text() == L"a\n\nbc");
    CHECK(f.Caret() == 3 && f.LineStart() == 3 && f.LineEnd() == 5);
    f.Step(false, false, false);
    CHECK(f.LineStart() == 2 && f.LineEnd() == 2);
    f.Erase(false);
    CHECK(text() == L"a\nbc");
    f.Undo();
    CHECK(text() == L"a\n\nbc");
    f.Move(0);
    f.Move(f.Size(), true);
    const auto lines = f.Fragment();
    CHECK(f.Script(Formula::sub));
    CHECK(f.LineStart() == 4 && f.LineEnd() == 6);
    CHECK(f.FieldStart() == 1 && f.FieldEnd() == 6);
    f.SelectLine(5);
    CHECK(f.Fragment().text == L"bc");
    f.SelectLine(3);
    CHECK(!f.Selected() && f.Caret() == 3);
    f.SelectLine(0);
    CHECK(f.Fragment() == f.Data());
    f.Load(L"1\nx" + std::wstring(1, Tpl::fraction) + L"ab\004c\002" L"12\003\003y\n2");
    f.SelectLine(5);
    CHECK(f.Fragment().text == L"ab");
    f.SelectLine(7);
    CHECK(Formula::Linear(f.Fragment()) == L"c^{12}");
    f.SelectLine(10);
    CHECK(f.Fragment().text == L"12");
    f.SelectLine(2);
    CHECK(Formula::Linear(f.Fragment()) == L"xfrac{ab}{c^{12}}y");
    f.Load(L"");
    CHECK(f.Paste(lines));
    FormulaData restoredLines;
    restoredLines.text = f.Text();
    CHECK(restoredLines.ReadMetadata(f.Data().Metadata()) && restoredLines == f.Data());
    CHECK(FormulaData::ReadContents(f.Data().Contents()) == f.Data());
    f.Move(0, true);
    f.AdjustSize(1);
    CHECK(f.Data().marks[1] == Mark{} && f.Data().marks[2] == Mark{});
    CHECK(restoredLines.ReadMetadata(f.Data().Metadata()) && restoredLines == f.Data());
    f.Load(L"sin(x)+βΔ1≪");
    auto styles = ResolveStyles(f.Text(), f.Data().marks);
    CHECK(styles[0] == Style::Function && styles[2] == Style::Function && styles[3] == Style::Symbol);
    CHECK(styles[4] == Style::Variable && styles[7] == Style::Greek && styles[8] == Style::UpperGreek);
    CHECK(styles[9] == Style::Number && styles[10] == Style::Extra);
    CHECK(SymbolCode(L'β', false) == 0xf062 && SymbolCode(L'≪', true) == 0xf03d);
    f.Move(0);
    f.Move(3, true);
    f.SetStyle(Style::Variable);
    f.SetSize(SizeKind::User1);
    CHECK(f.Current().style == Style::Variable && f.Current().size == SizeKind::User1);
    CHECK(ResolveStyles(f.Text(), f.Data().marks)[0] == Style::Variable);
    f.Undo();
    CHECK(f.Current().size == SizeKind::Auto);
    f.Undo();
    CHECK(f.Current().style == Style::Math);
    for (auto style : {Style::Math, Style::Text, Style::Other}) {
        f.Load(L"");
        f.SetStyle(style, style == Style::Other ? FontStyle{L"Arial", true, false} : FontStyle{});
        f.SetSize(SizeKind::Other, 1250);
        const auto input = f.Current();
        f.Once(Style::Greek);
        CHECK(f.Insert(L"l") && f.Text() == L"λ" && f.Current() == input);
        f.Move(1);
        CHECK(f.Current() == input);
        f.Erase(false);
        CHECK(f.Current() == input && f.Insert(L"b\nc") && f.Text() == L"b\nc");
        CHECK(f.Data().marks[0] == input && f.Data().marks[2] == input);
        f.Undo();
        f.Undo();
        CHECK(f.Text() == L"λ" && f.Current() == input);
        f.Move(0);
        f.Erase(true);
        CHECK(f.Current() == input);
    }
    f.Load(L"");
    f.SetStyle(Style::Vector);
    CHECK(f.Insert(L"a"));
    f.Once(Style::Greek);
    CHECK(f.Insert(L"l"));
    f.SetStyle(Style::User1);
    CHECK(f.Insert(L"x"));
    f.Move(2);
    f.SetStyle(Style::Text);
    f.Erase(false);
    CHECK(f.Text() == L"ax" && f.Current().style == Style::Text);
    f.Once(Style::Greek);
    f.Erase(false);
    CHECK(f.Pending() == Style::Greek && f.Insert(L"b") && f.Text() == L"βx");
    CHECK(f.Current().style == Style::Text);
    CHECK(f.Script(Formula::sup));
    f.SetStyle(Style::Variable);
    f.Erase(false);
    f.Erase(false);
    CHECK(f.Text() == L"βx" && f.Current().style == Style::Variable);
    f.SetStyle(Style::Greek);
    CHECK(f.Insert(L"ab"));
    f.Erase(false);
    CHECK(f.Current().style == Style::Greek && f.Insert(L"l") && f.Text() == L"βαλx");
    f.Load(L"");
    f.SetStyle(Style::Text);
    CHECK(f.Insert(L"Я"));
    f.Once(Style::Vector);
    CHECK(f.Insert(L"A") && f.Current().style == Style::Text);
    f.SetStyle(Style::Greek);
    CHECK(f.Insert(L"abD") && f.Text() == L"ЯAαβΔ");
    f.SetStyle(Style::Other, {L"Arial", true, true});
    f.SetSize(SizeKind::Other, 1250);
    CHECK(f.Insert(L"𝑥") && f.Data().marks[5] == f.Data().marks[6]);
    f.Move(1, true);
    CHECK(f.Current().style == Style::Mixed && f.Current().size == SizeKind::Mixed);
    CHECK(f.Script(Formula::sup));
    CHECK(f.Data().marks[2].style == Style::Vector && f.Data().marks[6].custom.name == L"Arial");
    f.Move(0);
    f.Move(f.Size(), true);
    auto fragment = f.Fragment();
    auto profile = tensor;
    profile.sizes[0] = {16.5};
    profile.fonts[1] = {L"Calibri", false, true};
    f.SetProfile(profile);
    CHECK(f.Data().profile == profile);
    CHECK(FormulaData::ReadContents(f.Data().Contents()) == f.Data());
    const auto metadata = f.Data().Metadata();
    FormulaData restored;
    restored.text = f.Text();
    CHECK(restored.ReadMetadata(metadata) && restored == f.Data());
    CHECK(!restored.ReadMetadata(metadata.substr(0, metadata.size() - 1)));
    CHECK(!restored.ReadMetadata(metadata + L"!"));
    auto corrupt = metadata;
    corrupt[1 + corrupt.front()] = 0;
    CHECK(!restored.ReadMetadata(corrupt));
    corrupt = metadata;
    corrupt[2 + corrupt.front()] = 99;
    CHECK(!restored.ReadMetadata(corrupt));
    f.Undo();
    CHECK(f.Data() == fragment);
    f.Erase(false);
    CHECK(f.Paste(fragment) && f.Data() == fragment);
    std::cout << "PASS: math styles, sizes, one-shot, overrides, undo, fragments and INDX 1 storage\n";
    std::cout << "PASS: script editing, navigation, selection, undo, UTF-16 and limits\n";
    f.Load(L"d333s\002fd\003\001\003");
    f.Move(4);
    f.Move(1, true);
    f.SetStyle(Style::Vector);
    const auto source = f.Data(), digits = f.Fragment();
    CHECK(!f.MoveSelection(2) && !f.MoveSelection(4) && !f.MoveSelection(-1));
    CHECK(f.MoveSelection(10) && f.Text() == L"ds\002fd\003\001" L"333\003" && f.Fragment() == digits);
    CHECK(f.MoveSelection(1) && f.Data() == source);
    f.Undo();
    CHECK(f.Fragment() == digits);
    f.Undo();
    CHECK(f.Data() == source && f.Caret() == 1 && f.Fragment() == digits);
    for (wchar_t kind : {wchar_t(Tpl::op+2), wchar_t(Tpl::op+9)}) {
        f.Load(L"xy");
        CHECK(f.Wrap(kind));
        const auto initial = f.Data();
        f.Move(0);
        f.Move(2, true);
        CHECK(f.MoveSelection(5) && f.Data().Valid() && f.Text()[3] == L'x');
        CHECK(f.MoveSelection(1) && f.Data().Valid() && f.Text()[1] == L'x');
        CHECK(f.MoveSelection(0) && f.Data() == initial);
    }
    f.Load(L"\ue118a\004b\003\002x\003");
    f.Move(0);
    f.Move(5, true);
    CHECK(f.MoveSelection(7) && f.Text() == L"\002x\ue118a\004b\003\003" && f.Data().Valid());
    f.Load(L"\002a\003" + std::wstring(Formula::maxDepth, Formula::sup) + L"x" +
           std::wstring(Formula::maxDepth, Formula::close));
    f.Move(0);
    f.Move(3, true);
    CHECK(!f.MoveSelection(3 + Formula::maxDepth) && !f.CanUndo());
    f.Load(L"a𝑥b");
    f.Move(1);
    f.Move(0, true);
    CHECK(!f.MoveSelection(2) && f.MoveSelection(4) && f.Text() == L"𝑥ba");
    std::cout << "PASS: move selections, preserve marks, depth, undo and UTF-16 boundaries\n";
    if (MatrixTests() || LatexTests() || MtefTests()) return 1;
    return LayoutTests();
}
