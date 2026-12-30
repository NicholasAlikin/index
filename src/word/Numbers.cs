using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    internal static partial class Numbers
    {
        const string Variable = "IndexEquationPattern";
        const string Equation = "IndexEquation";
        const string Chapter = "IndexChapter";
        const string Section = "IndexSection";
        const string Bookmark = "IndexEq";
        const char Slot = '\u25CA';
        internal static readonly Regex Token = new Regex(@"\{([csn](?::[IiAa])?|h[1-9]|(?:style|ref):[^{}""\\\p{Cc}◊]+)\}|\\([{}""\\◊])");
        static readonly Regex StyleToken = new Regex(@"\{style:([^}]+)\}");
        const RegexOptions FieldOptions = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
        // Require an actual nested field start, never just the words "SEQ IndexEquation".
        static readonly Regex NumberCode = new Regex(@"\x13\s*SEQ\s+(""IndexEqS[0-9a-f]{8}\x13|IndexEquation\b(?!\s+\\r\b))", FieldOptions);
        static readonly Regex OtherField = new Regex(@"\x13(?!\s*(?:IF\s+0\s*=\s*1\s+""IndexRule:|SEQ\b|STYLEREF\b|=|QUOTE\s+""◊""))", FieldOptions);
        static readonly Regex ResetCode = new Regex(@"\x13\s*SEQ\s+(IndexChapter|IndexSection|IndexEquation)\s+(?:\\r\s+(\d+)\s+)?\\h\b", FieldOptions);
        static readonly Regex ReferenceCode = new Regex(@"^\s*REF\s+(IndexEqF?[0-9a-f]{32})\b", FieldOptions);

        internal static bool Valid(string pattern)
        {
            if (String.IsNullOrEmpty(pattern) || pattern.Length > 512) return false;
            var seen = new HashSet<char>();
            foreach (Match token in Token.Matches(pattern))
            {
                string key = token.Groups[1].Value;
                if (key.Length == 0) continue;
                if (!seen.Add(key.Length > 3 ? 'h' : key[0])) return false;
            }
            if (seen.Count == 0 || (seen.Contains('h') && (seen.Contains('c') || seen.Contains('s'))))
                return false;
            foreach (char ch in Token.Replace(pattern, ""))
                if (Char.IsControl(ch) || ch == Slot || "{}\"\\".IndexOf(ch) >= 0) return false;
            return true;
        }

        internal static string Pattern(Word.Document doc)
        {
            foreach (Word.Variable v in doc.Variables)
                if (v.Name == Variable && Valid(v.Value)) return v.Value;
            return "({n})";
        }

        // Each QUOTE owns the punctuation and nested fields. A copied paragraph
        // needs no document variable, bookmark or add-in to recalculate with F9.
        internal sealed class Code
        {
            internal readonly string Text;
            internal readonly Code[] Parts;

            internal Code(string text, params Code[] children)
            {
                Text = text;
                Parts = children;
            }

            internal void Fill(Word.Field field)
            {
                if (Parts.Length == 0) return;
                Word.Range code = field.Code;
                string text = code.Text;
                int start = code.Start, pos = text.Length;
                // Fill from the right so field codes and results never shift earlier slots.
                for (int i = Parts.Length - 1; i >= 0; --i)
                {
                    pos = text.LastIndexOf(Slot, pos - 1);
                    Word.Range slot = code.Duplicate;
                    slot.SetRange(start + pos, start + pos + 1);
                    Parts[i].Add(slot);
                }
                field.Update();
            }

            internal Word.Field Add(Word.Range range)
            {
                Word.Field field = range.Fields.Add(range, Word.WdFieldType.wdFieldEmpty, Text, false);
                Fill(field);
                return field;
            }

            internal void Replace(Word.Field field)
            {
                // Preserve the outer field and its bookmarks, including incoming REF links.
                field.Code.Text = " " + Text + " ";
                Fill(field);
            }
        }

        static string Switch(string token)
        {
            if (token.Length < 3) return "";
            switch (token[2])
            {
                case 'I': return @" \* ROMAN";
                case 'i': return @" \* roman";
                case 'A': return @" \* ALPHABETIC";
                default: return @" \* alphabetic";
            }
        }

        // Keep the identifier short enough for Word and stable across documents.
        // Different styles may have identical outline numbers (e.g. two "1.1"s).
        static string StyleSequence(string name)
        {
            uint id = 2166136261;
            foreach (char ch in name) id = unchecked((id ^ ch) * 16777619);
            return "IndexEqS" + id.ToString("X8");
        }

        static Code StyleNumber(string name)
        {
            return new Code("STYLEREF \"" + name + "\" \\s");
        }

        static Code StyleCounter(string name, string switches)
        {
            // SEQ \s recognises built-in headings only. Word evaluates a
            // quoted SEQ identifier with a nested full outline number.
            return new Code("SEQ \"" + StyleSequence(name) + Slot + "\"" + switches, StyleNumber(name));
        }

        internal static Code Number(string pattern)
        {
            if (!Valid(pattern)) throw new ArgumentException("Неверный формат номера.");
            var fields = new List<Code>();
            Match heading = Regex.Match(pattern, @"\{h([1-9])\}");
            string restart = heading.Success ? @" \s " + heading.Groups[1].Value : "";
            string style = StyleToken.Match(pattern).Groups[1].Value;
            string quoted = Token.Replace(pattern, delegate(Match match) {
                string key = match.Groups[1].Value;
                if (key.Length == 0)
                {
                    string literal = match.Groups[2].Value;
                    if (literal != "◊") return literal == "\\" || literal == "\"" ? match.Value : literal;
                    fields.Add(new Code("QUOTE \"◊\""));
                }
                else if (key.StartsWith("ref:", StringComparison.Ordinal))
                    fields.Add(new Code("STYLEREF \"" + key.Substring(4) + "\" \\n"));
                else if (key.StartsWith("style:", StringComparison.Ordinal)) fields.Add(StyleNumber(style));
                else switch (key[0])
                {
                    case 'n':
                        fields.Add(style.Length != 0
                            ? StyleCounter(style, Switch(key))
                            : new Code("SEQ " + Equation + restart + Switch(key)));
                        break;
                    case 'h':
                        fields.Add(new Code("STYLEREF " + key[1] + @" \s"));
                        break;
                    default:
                        // Before the first marker SEQ \c returns 0. Store chapter and
                        // section zero-based, so no reset gets copied with the first line.
                        string name = key[0] == 'c' ? Chapter : Section;
                        fields.Add(new Code("= 1 + " + Slot + Switch(key), new Code("SEQ " + name + @" \c")));
                        break;
                }
                return Slot.ToString();
            });
            // A prefix-only number still occupies its place in the sequence.
            if (!fields.Exists(f => f.Text.StartsWith("SEQ ", StringComparison.Ordinal)))
            {
                fields.Add(new Code(@"SEQ IndexEquation \n \h"));
                quoted += Slot;
            }
            return new Code("QUOTE \"" + quoted + "\"", fields.ToArray());
        }

        internal static Code Boundary(BreakSpec spec, string pattern, bool? custom = null, bool first = false)
        {
            var fields = new List<Code>();
            Action<string, int> reset = delegate(string name, int value) {
                if (value >= 0)
                    fields.Add(new Code("SEQ " + name + (value == 0 ? "" : @" \r " + (value - 1)) + @" \h"));
            };
            reset(Chapter, spec.Chapter);
            reset(Section, spec.Section);
            if (spec.Start > 0)
            {
                reset(Equation, spec.Start);
                string style = StyleToken.Match(pattern).Groups[1].Value;
                if (style.Length != 0)
                    fields.Add(StyleCounter(style, @" \r " + (spec.Start - 1) + @" \h"));
            }
            // Keep an empty result even when every counter continues.
            if (custom.HasValue)
            {
                string data = Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(pattern));
                fields.Add(new Code("IF 0 = 1 \"IndexRule:" + (first ? "F" : "S") +
                    (custom.Value ? "C" : "P") + ":" + data + "\" \"\""));
            }
            if (fields.Count == 0) throw new ArgumentException("Не задано начало нумерации.");
            return new Code("QUOTE \"" + new string(Slot, fields.Count) + "\"", fields.ToArray());
        }

        internal static Word.Range Whole(Word.Field field)
        {
            Word.Range range = field.Code;
            range.SetRange(range.Start - 1, field.Result.End + 1);
            return range;
        }

        internal static Word.Field Insert(Word.Range point)
        {
            var marker = PreviousBreak(point);
            string pattern = marker == null ? null : StoredPattern(Instructions(marker));
            if (marker != null && point.Start <= marker.Result.End)
                point.SetRange(marker.Result.End + 1, marker.Result.End + 1);
            return Number(pattern ?? Pattern(point.Document)).Add(point);
        }

        internal static bool IsNumber(Word.Field field)
        {
            if (field.Type != Word.WdFieldType.wdFieldQuote) return false;
            string text = Instructions(field);
            return NumberCode.IsMatch(text) && !ResetCode.IsMatch(text);
        }

        internal static Word.Field At(Word.Range point)
        {
            if (point.StoryType != Word.WdStoryType.wdMainTextStory) return null;
            foreach (Word.Field field in point.Paragraphs.First.Range.Fields)
            {
                if (!IsNumber(field)) continue;
                var range = Whole(field);
                if (point.Start >= range.Start && point.End <= range.End) return field;
            }
            return null;
        }

        internal static List<Word.Field> List(Word.Document doc)
        {
            var numbers = new List<Word.Field>();
            foreach (Word.Field f in doc.Fields)
                if (IsNumber(f)) numbers.Add(f);
            return numbers;
        }

        static string Instructions(Word.Field field)
        {
            Word.Range range = field.Code;
            range.TextRetrievalMode.IncludeFieldCodes = true;
            string text = range.Text ?? "";
            return OtherField.IsMatch(text) ? "" : text;
        }

        internal static void Update(Word.Document doc)
        {
            Refresh(doc, null, null, 0);
        }

        static void Refresh(Word.Document doc, Code code, Word.Range selection, int scope)
        {
            var app = doc.Application;
            bool updating = app.ScreenUpdating;
            try
            {
                if (updating) app.ScreenUpdating = false;
                RefreshFields(doc, code, selection, scope);
            }
            finally { if (updating) app.ScreenUpdating = true; }
        }

        // Word includes nested counters and embedded objects in Fields. Read
        // their order once, avoiding a COM call for each irrelevant field.
        // This is only a filter: always check the live field before editing.
        static IEnumerable<Word.Field> Candidates(Word.Document doc)
        {
            Word.Fields fields = doc.Fields;
            int count = fields.Count;
            if (count >= 64 && !doc.TrackRevisions)
            {
                Word.Range story = doc.Content;
                var mode = story.TextRetrievalMode;
                mode.IncludeHiddenText = true;
                mode.IncludeFieldCodes = true;
                string text = story.Text ?? "";
                var starts = Regex.Matches(text, @"\x13\s*(SEQ\b|EMBED\b|=)?", FieldOptions);
                // Fields in results (e.g. a generated TOC) can be absent
                // from the code view. Never use partial field ordinals.
                if (starts.Count == count)
                {
                    for (int i = 0; i < count; ++i)
                        if (!starts[i].Groups[1].Success) yield return fields[i + 1];
                    yield break;
                }
            }
            foreach (Word.Field field in fields) yield return field;
        }

        static void RefreshFields(Word.Document doc, Code code, Word.Range selection, int scope)
        {
            // Collect once, before replacing any nested fields. Determine the
            // selection now, since changed instructions shift later positions.
            var numbers = new List<KeyValuePair<Word.Field, bool>>();
            var links = new List<KeyValuePair<Word.Field, string>>();
            int start = scope == 2 ? selection.Start : 0, end = scope == 2 ? selection.End : 0;
            foreach (Word.Field f in Candidates(doc))
            {
                var type = f.Type;
                if (type == Word.WdFieldType.wdFieldQuote && !f.Locked)
                {
                    string text = Instructions(f);
                    bool reset = IsBoundary(text);
                    if (!reset && !NumberCode.IsMatch(text)) continue;
                    bool replace = !reset && (scope == 1 || (scope == 2 && f.Code.Start - 1 < end && f.Result.End + 1 > start));
                    numbers.Add(new KeyValuePair<Word.Field, bool>(f, replace));
                }
                else if (type == Word.WdFieldType.wdFieldRef && !f.Locked)
                {
                    Match match = ReferenceCode.Match(f.Code.Text);
                    if (match.Success) links.Add(new KeyValuePair<Word.Field, string>(f, match.Groups[1].Value));
                }
            }

            // Build the nested fields once. Copy only the instruction, never
            // the enclosing QUOTE, its bookmarks or its displayed result.
            Word.Range template = null;
            foreach (var number in numbers)
            {
                Word.Field field = number.Key;
                if (number.Value)
                {
                    if (template == null)
                    {
                        code.Replace(field); // Also updates the first QUOTE.
                        if (!doc.TrackRevisions) template = field.Code;
                        continue;
                    }
                    field.Code.FormattedText = template.FormattedText;
                }
                field.Update();
            }

            var bookmarks = doc.Bookmarks;
            var missing = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            foreach (var pair in links)
            {
                string name = pair.Value;
                bool lost;
                if (!missing.TryGetValue(name, out lost))
                {
                    // Word itself reports a deleted bookmark. A numbered display
                    // can also lose just the object while its number remains.
                    if (bookmarks.Exists(name))
                    {
                        var target = bookmarks[name].Range;
                        lost = target.Start == target.End || (name.Length == 40 && !HasEquation(target));
                    }
                    missing.Add(name, lost);
                }
                if (lost) pair.Key.Result.Text = "Ошибка! Источник ссылки не найден.";
                else pair.Key.Update();
            }
        }

        internal static void Format(Word.Range selection, string pattern, int scope)
        {
            Word.Document doc = selection.Document;
            Code code = Number(pattern);
            if (scope != 0) Refresh(doc, code, selection, scope);
            if (scope != 2)
            {
                foreach (Word.Variable v in doc.Variables)
                    if (v.Name == Variable) { v.Value = pattern; doc.Saved = false; return; }
                doc.Variables.Add(Variable, pattern);
                doc.Saved = false;
            }
        }

        internal static Word.Field PreviousBreak(Word.Range point)
        {
            Word.Field last = null;
            foreach (Word.Field f in Candidates(point.Document))
            {
                if (f.Code.Start - 1 > point.Start) break;
                if (f.Type == Word.WdFieldType.wdFieldQuote && IsBoundary(Instructions(f))) last = f;
            }
            return last;
        }

        internal static BreakSpec ReadBreak(Word.Field field)
        {
            var spec = new BreakSpec { Chapter = -1, Section = -1 };
            foreach (Match m in ResetCode.Matches(Instructions(field)))
            {
                int value = m.Groups[2].Success ? Int32.Parse(m.Groups[2].Value) + 1 : 0;
                switch (m.Groups[1].Value.ToLowerInvariant())
                {
                    case "indexchapter": spec.Chapter = value; break;
                    case "indexsection": spec.Section = value; break;
                    case "indexequation": spec.Start = value; break;
                }
            }
            return spec;
        }

        internal static void SetBreak(Word.Range point, Word.Field previous, BreakSpec spec)
        {
            Word.Document doc = point.Document;
            if (previous != null)
            {
                if (previous.Locked) throw new InvalidOperationException("Поле начала нумерации заблокировано.");
                if (spec.Empty) previous.Delete();
                else Boundary(spec, Pattern(doc)).Replace(previous);
            }
            else
            {
                point.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                Word.Range caret = Whole(Boundary(spec, Pattern(doc)).Add(point));
                caret.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                caret.Select();
            }
            Update(doc);
        }

        static bool HasEquation(Word.Range number)
        {
            foreach (Word.InlineShape shape in number.Paragraphs.First.Range.InlineShapes)
                if (shape.Type == Word.WdInlineShapeType.wdInlineShapeEmbeddedOLEObject &&
                    (String.Equals(shape.OLEFormat.ProgID, "Equation.index.1", StringComparison.OrdinalIgnoreCase) ||
                     String.Equals(shape.OLEFormat.ProgID, "Equation.DSMT4", StringComparison.OrdinalIgnoreCase)))
                    return true;
            return false;
        }

        internal static string Identity(Word.Field field, bool create)
        {
            Word.Range number = Whole(field);
            foreach (Word.Bookmark bookmark in number.Bookmarks)
                if (ReferenceCode.IsMatch("REF " + bookmark.Name) &&
                    bookmark.Start == number.Start && bookmark.End == number.End)
                    return bookmark.Name;
            if (!create) return null;
            // 39 characters for a standalone number, 40 for a numbered display.
            string name = Bookmark + (HasEquation(number) ? "F" : "") + Guid.NewGuid().ToString("N");
            number.Document.Bookmarks.Add(name, number);
            return name;
        }

        internal static void Reference(Word.Range point, Word.Field target)
        {
            if (point.Document != target.Result.Document || !IsNumber(target))
                throw new InvalidOperationException("Номер больше недоступен. Выберите формулу заново.");
            Word.Range number = Whole(target);
            point.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            if (point.Start > number.Start && point.Start < number.End)
                throw new InvalidOperationException("Поместите курсор за пределами номера.");
            string name = Identity(target, true);
            Word.Range caret = Whole(new Code("REF " + name + @" \h").Add(point));
            caret.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            caret.Select();
        }
    }
}
