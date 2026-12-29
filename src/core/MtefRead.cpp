#include "Mtef.h"
#include "MathOperators.h"
#include "MtefTemplates.h"
#include <algorithm>
#include <cwchar>

namespace Mtef {
namespace {
using namespace Detail;
using std::wstring;
using std::to_wstring;

enum Record { End, Line, Char, Tmpl, Pile, Matrix, Embell, Ruler, FontStyleDef, Size,
              Full, Sub, Sub2, Sym, SubSym, Color, ColorDef, FontDef, Preferences, Encoding };
struct Node {
    int type = 0, id = 0, variation = 0, face = 0, size = 0;
    bool empty = false;
    MatrixMark matrixSpec;
    std::vector<Node> children;
};

wstring unicode(int id)
{
    wchar_t buffer[16]{};
    swprintf_s(buffer,L"U+%04X",unsigned(id));
    return buffer;
}

// The input can be a foreign OLE stream or an HGLOBAL from any application.
// Parse into a bounded tree before modifying any selection in the editor.
class Reader {
    std::span<const uint8_t> bytes;
    size_t pos = 0;
    int records = 0, currentSize = 0;
    FormulaData out;
    wstring problems;
    int issues = 0;

    [[noreturn]] void fail(const wstring& reason) const
    {
        throw reason + L" (MTEF, байт " + to_wstring(pos) + L").";
    }
    void require(bool ok) const { if (!ok) fail(L"Поврежденные или неполные данные MathType"); }
    int byte() { require(pos < bytes.size()); return bytes[pos++]; }
    void skip(size_t n) { require(n <= bytes.size()-pos); pos += n; }
    int word() { const int lo = byte(); return lo + 256*byte(); }
    int index() { const int i = byte(); return i == 255 ? word() : i; }
    void string() { while (byte()) {} }
    void ruler() { skip(3*byte()); }

    void dimensions(bool sizes)
    {
        const int n = byte();
        int half = -1;
        auto nibble = [&] {
            if (half >= 0) return std::exchange(half,-1);
            const int b = byte();
            half = b & 15;
            return b >> 4;
        };
        for (int j = 0; j < n; ++j) {
            const int unit = nibble();
            wstring value;
            for (int x = nibble(); x != 15; x = nibble()) {
                require(value.size() < 64);
                value += x == 10 ? L'.' : x == 11 ? L'-' : wchar_t(L'0'+x);
            }
            if (sizes && j == 0 && unit == 2) {
                auto pt = ParseDecimal(value);
                if (pt && *pt >= 1 && *pt <= 144) {
                    const auto old = out.profile.sizes[0];
                    out.profile.sizes[0] = {*pt,Unit::Pt};
                    if (!out.profile.ValidSizes()) out.profile.sizes[0] = old;
                }
            }
        }
    }
    void definition(int type)
    {
        switch (type) {
        case Ruler: ruler(); break;
        case FontStyleDef: index(); byte(); break;
        case Size: {
            const int k = byte();
            if (k == 101) currentSize = int(int16_t(word()));
            else if (k == 100) { currentSize = byte(); word(); }
            else { currentSize = k; byte(); }
            break;
        }
        case Full: case Sub: case Sub2: case Sym: case SubSym: currentSize = type-Full; break;
        case Color: index(); break;
        case ColorDef: {
            const int flags = byte();
            skip(flags & 1 ? 8 : 6);
            if (flags & 4) string();
            break;
        }
        case FontDef: index(); string(); break;
        case Preferences:
            byte();
            dimensions(true); dimensions(false);
            for (int i = byte(); i; --i) if (index()) byte();
            break;
        case Encoding: string(); break;
        default: fail(L"Неизвестная запись MathType № " + to_wstring(type));
        }
    }
    void partitions(std::vector<MatrixLine>& rules, int n)
    {
        int bits = 0;
        for (int i = 0; i <= n; ++i) {
            if (!(i%4)) bits = byte();
            rules.push_back(MatrixLine(bits & 3));
            bits >>= 2;
        }
    }
    std::vector<Node> list(int depth)
    {
        if (depth > 32) fail(L"Слишком глубокая вложенность формулы");
        std::vector<Node> nodes;
        for (;;) {
            const int type = byte();
            if (!type) return nodes;
            if (++records > 16384) fail(L"Слишком большая формула MathType");
            if (type >= Ruler) { definition(type); continue; }
            Node n;
            n.type = type;
            n.size = currentSize;
            const int flags = byte();
            if (flags & 8) {
                const int dx = byte(), dy = byte();
                if (dx == 128 && dy == 128) skip(4);
            }
            switch (type) {
            case Line:
                if (flags & 4) word();
                n.empty = (flags & 1) != 0;
                break;
            case Char: {
                const int face = byte();
                n.face = face == 255 ? word()-32768 : face-128;
                if (!(flags & 32)) n.id = word();
                if (flags & 4) byte();
                if (flags & 16) word();
                break;
            }
            case Tmpl:
                n.id = byte();
                n.variation = byte();
                if (n.variation & 128) n.variation = (n.variation & 127) | (byte()<<8);
                byte();
                break;
            case Pile: n.id = byte(); byte(); break;
            case Matrix: {
                MatrixSpec spec;
                byte();
                const int horizontal = byte();
                // With one row each cell spans its column, so alignment is immaterial.
                spec.horizontal = MatrixSpec::Horizontal(horizontal-1);
                spec.vertical = MatrixSpec::Vertical(byte());
                spec.rows = byte();
                spec.cols = byte();
                if (!horizontal && spec.rows == 1) spec.horizontal = MatrixSpec::Horizontal::Left;
                if (!spec.Valid()) fail(L"Размер или выравнивание матрицы недоступны в index");
                partitions(spec.rowLines,spec.rows);
                partitions(spec.colLines,spec.cols);
                n.matrixSpec = spec;
                break;
            }
            case Embell: n.id = byte(); break;
            }
            if ((type == Line || type == Pile) && (flags & 2)) { require(byte() == Ruler); ruler(); }
            if (!n.empty && type != Embell && (type != Char || (flags & 1))) n.children = list(depth+1);
            nodes.push_back(std::move(n));
        }
    }

    void preview(const Node& n, wstring& s) const
    {
        if (s.size() >= 80) return;
        if (n.type == Char) s += n.id >= 32 && n.id < 0xd800 ? wchar_t(n.id) : L'□';
        if (n.type == Line) s += L'{';
        for (const auto& child : n.children) preview(child,s);
        if (n.type == Line) s += L'}';
    }
    void problem(const Node& n, const wstring& reason)
    {
        if (++issues > 5) return;
        wstring s;
        preview(n,s);
        problems += L"\n• " + reason + L" «" + s + L"»";
    }
    void put(wchar_t c, const Mark& mark = {})
    {
        if (out.text.size() >= Formula::maxUnits) fail(L"Превышена длина формулы index");
        out.text += c;
        out.marks.push_back(mark);
    }
    void symbol(const Node& n, int level)
    {
        if (n.id < 32 || (n.id >= 0xd800 && n.id <= 0xf8ff) || n.id >= 0xfffd) {
            problem(n,n.id ? L"Знак " + unicode(n.id) : L"Знак без кода Unicode");
            return;
        }
        for (const auto& e : n.children) {
            if (e.type != Embell || size_t(e.id) >= std::size(embellishments) || !embellishments[e.id])
                return problem(n,L"Надстрочный или подстрочный знак № " + to_wstring(e.id));
            put(embellishments[e.id]);
        }
        Mark mark;
        if (n.face > 0 && size_t(n.face) < std::size(styles)) {
            const auto face = styles[n.face];
            // MTEF records the resolved typeface even for ordinary math input.
            // Restore automatic spacing, axis alignment and Greek/Latin runs.
            // Keep explicit text, named functions, vectors and user styles.
            const auto c = wchar_t(n.id);
            const bool math = face == Style::Variable || face == Style::Number ||
                ((face == Style::Greek || face == Style::UpperGreek) && c >= 0x370 && c <= 0x3ff) ||
                ((face == Style::Symbol || face == Style::Extra) && GreekLetter(c) == c) ||
                (face == Style::Function && MathOperators::Spaced(c));
            if (!math) mark.style = face;
        }
        if (n.size < 0 && n.size >= -4608 && n.size <= -32) {
            mark.size = SizeKind::Other;
            mark.hundredths = (100*(-n.size)+16)/32;
        } else if (n.size >= 0 && n.size <= 6 && n.size != int(LevelSize(level))-1)
            mark.size = SizeKind(n.size+1);
        put(wchar_t(n.id),mark);
        for (size_t j = 0; j < n.children.size(); ++j) put(Formula::close);
    }
    RowAlign field(const Node& n, int level)
    {
        require(n.type == Line || n.type == Pile);
        auto align = n.type == Pile && n.id >= 1 && n.id <= 3 ? RowAlign(n.id - 1) : RowAlign::Left;
        bool initial = true;
        for (const auto& child : n.children) {
            if (n.type == Pile) {
                if (!initial) put(L'\n');
                field(child,level);
            } else if (child.type == Char) symbol(child,level);
            else if (child.type == Pile) align = field(child,level);
            else if (child.type == Matrix) {
                Mark mark;
                mark.matrix = child.matrixSpec;
                require(int(child.children.size()) == mark.matrix->rows*mark.matrix->cols);
                put(Tpl::matrix,mark);
                for (const auto& cell : child.children)
                    finishField(cell, level, &cell == &child.children.back());
            } else if (child.type == Tmpl) structure(child,level);
            else fail(L"Неожиданный элемент в строке");
            initial = false;
        }
        return align;
    }
    void finishField(const Node& n, int level, bool last)
    {
        Mark mark;
        mark.alignment = field(n, level);
        put(last ? Formula::close : Formula::separator, mark);
    }
    void structure(const Node& n, int level)
    {
        std::vector<const Node*> lines;
        wstring glyphs;
        for (const auto& child : n.children) {
            if (child.type == Char) glyphs += wchar_t(child.id);
            else if (child.type == Line || child.type == Pile) lines.push_back(&child);
            else fail(L"Неожиданный элемент шаблона");
        }
        if (n.id == 29 && !n.variation && lines.size() == 2) {
            for (int j = 0; j < 2; ++j) {
                put(j == 0 ? Formula::sub : Formula::sup);
                finishField(*lines[j], level+1, true);
            }
            return;
        }
        const auto match = [&](wchar_t c) {
            const auto t = Describe(c);
            if (t.selector != n.id) return false;
            // Limit placement is immaterial when no limit is present.
            int mask = Operator(c) && Fields(c) == 1 ? ~0x40 : ~0;
            // Only the single integral has separate fixed and expanding forms.
            if (n.id == 15 && (n.variation & 15) > 1) mask &= ~0x100;
            if ((t.variation & mask) != (n.variation & mask)) return false;
            if (n.id == 22 && t.glyphs != glyphs) return false;
            if (lines.size() > t.slots.size()) return false;
            const int k = Tpl::Reserved(c) ? Fields(c) : 1;
            std::vector<const Node*> order(k);
            for (size_t j = 0; j < lines.size(); ++j) {
                if (t.slots[j] >= 0) order[t.slots[j]] = lines[j];
                else if (!lines[j]->children.empty()) return false;
            }
            if (std::find(order.begin(),order.end(),nullptr) != order.end()) return false;
            put(c);
            for (int j = 0; j < k; ++j)
                finishField(*order[j], level+int(Small(c,j)), j == k-1);
            return true;
        };
        if (match(Formula::sub) || match(Formula::sup)) return;
        for (wchar_t c = Tpl::first; c < Tpl::end; ++c)
            if (Fields(c) && match(c)) return;
        problem(n,L"Шаблон MathType № " + to_wstring(n.id) + L", вариант " + to_wstring(n.variation));
    }
public:
    explicit Reader(std::span<const uint8_t> input) : bytes(input) {}
    Import run()
    {
        const int version = byte();
        if (version != 5) fail(L"Эта версия MTEF пока не поддерживается, нужна версия 5");
        skip(4);
        string();
        byte();
        const auto body = list(0);
        require(body.size() == 1);
        out.alignment = field(body.front(),0);
        if (issues) {
            if (issues > 5) problems += L"\n… еще " + to_wstring(issues-5);
            return {{},L"В index пока нельзя перенести следующие фрагменты." + problems};
        }
        if (out.text.empty()) fail(L"Формула MathType пуста");
        if (!out.Valid()) fail(L"Формула превышает ограничения index по длине или вложенности");
        return {std::move(out),{}};
    }
};
}

Import Read(std::span<const uint8_t> bytes)
{
    if (bytes.size() > maxBytes) return {{},L"Слишком большой объект MathType."};
    try { return Reader(bytes).run(); }
    catch (const std::wstring& message) { return {{},message}; }
}
}
