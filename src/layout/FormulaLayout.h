#pragma once

#include "core/Formula.h"
#include "Metrics.h"

class FormulaLayout {
public:
    struct Run {
        int first, end;
        Face face;
        double em;
        Point origin;
        Glyphs glyphs;
    };
    struct Shape { int anchor; std::vector<Point> path; };
    struct Stop {
        double x = 0, baseline = 0;
        int level = 0, field = 0;
        double em = 0, blank = 0;
        bool continuation = false, join = false;
        int above = -1, below = -1;
        bool operator==(const Stop&) const = default;
    };

    FormulaLayout() = default;
    FormulaLayout(const FormulaData& data, FontSource& fonts);
    double Em() const { return levels_[0]; }
    double Advance() const { return advance_; }
    double Baseline() const { return baseline_; }
    double Axis() const { return baseline_ - axis_; }
    Box Ink() const { return ink_; }
    Box Size() const { return size_; }
    Box Caret(int pos) const;
    Box InputCaret(const Formula& formula) const;
    std::optional<Box> InputLine(int pos, bool includeRoot = false) const;
    Box Cell(int pos) const;
    int Hit(Point point) const;
    int HitLine(Point point) const;
    std::optional<Box> SelectedLine(int first, int last) const;
    std::vector<Box> SelectionBoxes(const Formula& formula) const;
    int Vertical(int pos, bool down) const;
    bool IsColumnJoin(int pos) const { return stops_[pos].join; }
    const auto& Stops() const { return stops_; }
    const auto& Runs() const { return runs_; }
    const auto& Shapes() const { return shapes_; }

private:
    struct Bounds { double top, bottom; };
    struct Row { int first, last; Box bounds; };
    struct MatrixCell { int anchor, first, last; Box bounds; };
    struct Template;
    static bool IsRelation(wchar_t c);
    double ScriptOffset(const Profile&, double em, bool upper, Bounds box) const;
    double ScriptGap(const Profile&, double em) const;
    void Connect(int first, int end, int above, int below);
    Bounds Measure(FontSource&, const FormulaData&, int level, int& at, double& x);
    Bounds MeasureLine(FontSource&, const FormulaData&, int level, int field, int& at, double& x);
    Bounds MeasureTemplate(FontSource&, const FormulaData&, int level, int& at, double& x);
    Bounds MeasureMatrix(FontSource&, const FormulaData&, int level, int& at, double& x);
    void AddGlyph(int anchor, const Face&, GlyphId, double em, Point origin);
    void Finish(Bounds bounds);
    Box Caret(int pos, double em) const;
    void Shift(int first, int end, double dy);
    std::array<double, Formula::maxDepth + 1> levels_{};
    struct Letter {
        Face face;
        double em = 0, before = 0, after = 0;
        bool greek = false, variable = false;
    };
    std::vector<Letter> letters_;
    std::wstring display_;
    Face math_;
    std::vector<Stop> stops_;
    std::vector<Row> rows_;
    std::vector<Row> objects_;
    std::vector<MatrixCell> matrixCells_;
    std::vector<Run> runs_;
    std::vector<Shape> shapes_;
    double baseline_ = 0, axis_ = 0, advance_ = 0;
    Box size_, ink_;
};
