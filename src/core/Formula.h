#pragma once

#include "Styles.h"
#include "Templates.h"
#include <span>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

struct FormulaData {
    std::wstring text;
    std::vector<Mark> marks;
    Profile profile = Profile::Factory();
    RowAlign alignment = RowAlign::Left;
    RowAlign AlignmentAt(size_t end) const { return end == text.size() ? alignment : marks[end].alignment; }
    bool operator==(const FormulaData&) const = default;
    // At most 37 words per character with a custom face and size, plus
    // three words per field delimiter, at most four additional words per
    // matrix cell (dimensions, flags, packed rules), and the profile length.
    static constexpr int maxLength = 1024, maxUnits = 3 * maxLength;
    static constexpr int maxMetadata = 3 + Profile::maxLength + maxLength * (37 + 2 * 3 + 4);
    static_assert(maxMetadata <= 65535);
    static constexpr int maxContents = 5 + maxUnits + maxMetadata;
    std::wstring Contents() const;
    static std::optional<FormulaData> ReadContents(std::wstring_view contents);
    std::wstring Metadata() const;
    bool ReadMetadata(std::wstring_view metadata);
    bool Valid() const;
};

// A template has one opening token, one or more slots separated by 4, and one closing token.
// A position is a gap between tokens. Even an empty field has its own gap.
class Formula {
public:
    static constexpr wchar_t sub = 1, sup = 2, close = 3, separator = 4, alignPoint = 5;
    static constexpr int maxDepth = 32, maxLength = FormulaData::maxLength, maxUnits = FormulaData::maxUnits;
    static bool Opens(wchar_t c) { return c == sub || c == sup || Tpl::Reserved(c); }
    static bool Token(wchar_t c) { return c < L' ' || Tpl::Reserved(c); }
    static std::vector<int> Levels(std::wstring_view text);
    bool Accent(wchar_t kind);
    bool Wrap(wchar_t kind, FenceAlign mode = FenceAlign::Symmetric);
    std::vector<int> SelectedFences() const;
    void AlignFences(std::optional<FenceAlign> mode = {}); // no mode cycles each target
    bool InsertMatrix(const MatrixSpec& spec);
    std::optional<MatrixSpec> CurrentMatrix() const;
    bool MatrixWouldLoseData(const MatrixSpec& spec) const;
    bool ChangeMatrix(const MatrixSpec& spec);
    bool EditMatrix(MatrixAction action);
    static bool Valid(std::wstring_view text, bool structured, std::span<const Mark> marks = {});
    static std::wstring Linear(std::wstring_view text, std::span<const Mark> marks = {});
    static std::wstring Linear(const FormulaData& data) { return Linear(data.text, data.marks); }

    const FormulaData& Data() const { return state_.data; }
    const std::wstring& Text() const { return Data().text; }
    int Size() const { return static_cast<int>(Text().size()); }
    int Caret() const { return state_.caret; }
    int FieldStart() const { return FieldStart(Caret()); }
    int FieldEnd() const { return FieldEnd(Caret()); }
    int LineStart() const { return FieldStart(Caret(), true); }
    int LineEnd() const { return FieldEnd(Caret(), true); }
    std::pair<int, int> Selection() const;
    bool Selected() const { return state_.anchor != Caret(); }
    bool CanUndo() const { return !undo_.empty(); }

    void Load(std::wstring text);
    void LoadData(FormulaData data);
    RowAlign Alignment() const { return Data().AlignmentAt(FieldEnd(Selection().first)); }
    void SetAlignment(RowAlign alignment);
    void SetProfile(const Profile& profile);
    Mark Current() const;
    void SetStyle(Style style, const FontStyle& custom = {});
    void SetSize(SizeKind kind, int hundredths = 0);
    void AdjustSize(int direction);
    int Depth() const;
    void Once(Style style) { once_ = style; }
    Style Pending() const { return once_; }
    Style TypingStyle() const { return once_ == Style::Math ? state_.input.style : once_; }
    FormulaData Fragment() const;
    bool Paste(const FormulaData& fragment);
    bool CanMoveSelection(int target) const;
    bool MoveSelection(int target);
    void Move(int position, bool extend = false);
    void SelectLine(int position);
    void Step(bool right, bool extend, bool skipField);
    void Tab(bool backwards);
    bool Insert(std::wstring_view text);
    bool Script(wchar_t kind, bool both = false);
    void Erase(bool right);
    void Undo();

private:
    struct MatrixRange;
    int MatrixStart() const;
    bool ReplaceMatrix(const MatrixRange& range, const MatrixSpec& spec, int row, int col);
    bool WrapTemplate(wchar_t kind, int count, const MatrixMark& matrix, FenceAlign mode = FenceAlign::Symmetric);
    int FieldStart(int pos, bool line = false, bool whole = false) const;
    int FieldEnd(int pos, bool line = false, bool whole = false) const;
    int Next(int pos) const;
    int Previous(int pos) const;
    void Remember();
    bool Replace(int first, int last, std::wstring_view value, int caret, const std::vector<Mark>& marks);
    struct State {
        FormulaData data;
        int anchor = 0, caret = 0;
        Mark input;
    };
    Style once_ = Style::Math;
    State state_;
    std::vector<State> undo_;
};
