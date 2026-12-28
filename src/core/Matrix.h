#pragma once

#include <memory>
#include <vector>

enum class MatrixLine { None, Solid, Dashed, Dotted };
enum class MatrixAction { Above, Below, Left, Right, DeleteRow, DeleteCol };

struct MatrixSpec {
    enum class Horizontal { Left, Center, Right, Equals, Decimal };
    enum class Vertical { Top, Baseline, Bottom };

    int rows = 2, cols = 2;
    Horizontal horizontal = Horizontal::Center;
    Vertical vertical = Vertical::Baseline;
    bool equalRows = false, equalCols = false;
    // Boundary 0 precedes the first cell. The last boundary follows the
    // last cell. Empty vectors mean there are no rules on that axis.
    std::vector<MatrixLine> rowLines, colLines;
    void Resize(int r, int c);
    bool Valid() const;
    bool operator==(const MatrixSpec&) const;
};

// Most marks have no matrix. Copies of a formula (undo, clipboard, OLE)
// share an immutable set of parameters, but compare by value on reload.
class MatrixMark {
public:
    MatrixMark() = default;
    MatrixMark(const MatrixSpec& spec) : value_(std::make_shared<const MatrixSpec>(spec)) {}
    explicit operator bool() const { return bool(value_); }
    const MatrixSpec& operator*() const { return *value_; }
    const MatrixSpec* operator->() const { return value_.get(); }
    bool operator==(const MatrixMark& other) const {
        return value_ == other.value_ || (value_ && other.value_ && *value_ == *other.value_);
    }

private:
    std::shared_ptr<const MatrixSpec> value_;
};
