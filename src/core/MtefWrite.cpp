#include "Mtef.h"
#include "MtefTemplates.h"
#include <algorithm>
#include <cmath>

namespace Mtef {
namespace {
using namespace Detail;
struct Range { size_t begin, end; };

class Writer {
    const FormulaData& data;
    const std::vector<Style> resolved;
    Bytes bytes{5,1,0,7,0,'D','S','M','T','7',0,0};
    std::wstring problems;
    int count = 0, lastSize = -1;

    void byte(int n) { bytes.push_back(static_cast<uint8_t>(n)); }
    void word(int n) { byte(n); byte(n >> 8); }
    void problem(Range r, const wchar_t* reason)
    {
        if (++count > 5) return;
        auto sample = Formula::Linear(std::wstring_view(data.text).substr(r.begin,r.end-r.begin),
                                      std::span(data.marks).subspan(r.begin,r.end-r.begin));
        if (sample.size() > 84) sample = sample.substr(0,81) + L"…";
        problems += L"\n• " + std::wstring(reason) + L" «" + sample + L"»";
    }
    void sizePreferences()
    {
        // EQN_PREFS dimensions are packed high nibble first, across entries.
        byte(18); byte(0); byte(Profile::sizeCount);
        int high = -1;
        auto nibble = [&](int n) {
            if (high < 0) high = n;
            else { byte(high * 16 + n); high = -1; }
        };
        for (const auto& size : data.profile.sizes) {
            const bool percent = size.unit == Unit::Percent;
            nibble(percent ? 4 : 2);
            for (auto c : Decimal(percent ? size.value : size.Points(0)))
                nibble(c == L'.' ? 10 : c - L'0');
            nibble(15);
        }
        if (high >= 0) nibble(0);
        byte(0); // spacing
        byte(0); // styles
    }
    void size(int level, const Mark& mark = {})
    {
        const auto fontSize = mark.size == SizeKind::Auto ? LevelSize(level) : mark.size;
        const int n = fontSize == SizeKind::Other ? -int(std::lround(mark.hundredths * .32)) :
                     int(fontSize)-1;
        if (n == lastSize) return;
        lastSize = n;
        if (n < 0) { byte(9); byte(101); word(n); }
        else if (n > 4) { byte(9); byte(n); byte(128); }
        else byte(10+n);
    }
    void character(wchar_t c, int face, int embell = 0, bool function = false)
    {
        const auto fontCode = (face == 4 || face == 5 || face == 6 || face == 11) ?
                              SymbolCode(c,face == 11) : 0;
        byte(2); byte((embell ? 1 : 0) | (function ? 2 : 0) | (fontCode ? 4 : 0));
        byte(128+face); word(c);
        if (fontCode) byte(fontCode);
        if (embell) { byte(6); byte(0); byte(embell); byte(0); }
    }
    void letter(size_t i, int level, int embell = 0)
    {
        auto c = data.text[i];
        if (c == Formula::alignPoint || c == L'\t') {
            problem({i,i+1}, c == Formula::alignPoint ? L"Метка выравнивания" : L"Табуляция");
            return;
        }
        if ((c >= 0xd800 && c <= 0xf8ff) || c >= 0xfffd) {
            if (c < 0xdc00 || c > 0xdfff)
                problem({i,i+(c < 0xdc00 ? 2 : 1)},L"Знак вне таблицы MathType");
            return;
        }
        const auto style = resolved[i];
        const auto face = std::find(std::begin(styles),std::end(styles),style);
        int id = face == std::end(styles) ? 1 : int(face-std::begin(styles));
        if (id == 6 && c == L'-') c = L'−';
        if (id == 6 && c == L'*') c = L'∗';
        if (id == 6 && !SymbolCode(c,false) && c > 127) {
            if (c >= 0x2000 && c <= 0x200b) id = 24;
            else {
                problem({i,i+1},L"Нет соответствия в Symbol");
                return;
            }
        }
        size(level, data.marks[i]);
        character(c,id,embell,id == 2 && (!i || resolved[i-1] != Style::Function));
    }
    // Scan one balanced field, stopping only on a delimiter at this depth.
    size_t end(size_t i, size_t limit, bool lines) const
    {
        int depth = 0;
        for (; i < limit; ++i) {
            const auto c = data.text[i];
            if (!depth && (lines ? c == L'\n' : c == Formula::close || c == Formula::separator)) break;
            depth += int(Formula::Opens(c)) - int(c == Formula::close);
        }
        return i;
    }
    void line(Range r, int level)
    {
        byte(1); byte(0);
        const size_t split = end(r.begin,r.end,true);
        if (split != r.end) {
            byte(4); byte(0); byte(1 + int(data.AlignmentAt(r.end))); byte(0);
            for (size_t i = r.begin; ; ) {
                const auto next = end(i,r.end,true);
                line({i,next},level);
                if (next == r.end) break;
                i = next+1;
            }
            byte(0);
        } else {
            for (size_t i = r.begin; i < r.end;) {
                if (Formula::Opens(data.text[i])) structure(i,level);
                else letter(i++,level);
            }
        }
        byte(0);
    }
    void partitions(int n, const std::vector<MatrixLine>& rules)
    {
        for (int i = 0; i <= n; i += 4) {
            int bits = 0;
            if (!rules.empty())
                for (int k = 0; k < 4 && i+k <= n; ++k) bits |= int(rules[i+k]) << (2*k);
            byte(bits);
        }
    }
    void structure(size_t& i, int level)
    {
        const auto start = i;
        const auto c = data.text[i++];
        std::vector<Range> fields;
        do {
            const auto finish = end(i,data.text.size(),false);
            fields.push_back({i,finish});
            i = finish+1;
        } while (data.text[i-1] == Formula::separator);
        size(level);
        if (c == Tpl::matrix) {
            const auto& spec = *data.marks[start].matrix;
            if (spec.rows > 255 || spec.cols > 255)
                return problem({start,i},L"Параметры матрицы");
            byte(5); byte(0); byte(4); byte(int(spec.horizontal)+1); byte(int(spec.vertical));
            byte(spec.rows); byte(spec.cols);
            partitions(spec.rows,spec.rowLines);
            partitions(spec.cols,spec.colLines);
            for (const auto& cell : fields) line(cell,level);
        } else {
            const auto t = Describe(c);
            if (t.selector < 0) {
                if (i == start+3 && !Formula::Token(data.text[start+1])) {
                    const auto e = std::find(std::begin(embellishments),std::end(embellishments),c);
                    if (e != std::end(embellishments)) {
                        letter(start+1,level,int(e-std::begin(embellishments)));
                        return;
                    }
                }
                return problem({start,i},L"Шаблон");
            }
            byte(3); byte(0); byte(t.selector);
            if (t.variation > 127) { byte(t.variation | 128); byte(t.variation >> 8); }
            else byte(t.variation);
            byte(t.selector == 15 && (t.variation & 256));
            for (const int k : t.slots) {
                if (k >= 0) size(level+int(Small(c,k)));
                if (k < 0) { byte(1); byte(1); }
                else line(fields[k],level+int(Small(c,k)));
            }
            for (auto g : t.glyphs) {
                if (Operator(c)) {
                    byte(level == 0 ? 13 : 14);
                    lastSize = -1;
                }
                else size(level);
                character(g,Operator(c) ? 6 : 22);
            }
        }
        byte(0);
    }
public:
    explicit Writer(const FormulaData& value) : data(value), resolved(ResolveStyles(data.text,data.marks)) {}
    Export run()
    {
        sizePreferences();
        size(0);
        line({0,data.text.size()},0);
        byte(0);
        if (count) {
            if (count > 5) problems += L"\n… еще " + std::to_wstring(count-5);
            return {{}, L"Нельзя передать в MathType следующие фрагменты." + problems};
        }
        return {std::move(bytes),{}};
    }
};
}

Export Write(const FormulaData& data)
{
    if (!data.Valid() || data.text.empty()) return {{},L"Пустая или поврежденная формула index."};
    return Writer(data).run();
}
}
