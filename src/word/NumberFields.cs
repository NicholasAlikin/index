using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    internal static partial class Numbers
    {
        internal static string Escape(string literal)
        {
            return Regex.Replace(literal, @"[{}""\\◊]", m => "\\" + m.Value);
        }

        static string ReadPart(string code)
        {
            string suffix = "";
            var format = Regex.Match(code, @"\\\*\s+(ROMAN|roman|ALPHABETIC|alphabetic)\b");
            if (format.Success)
            {
                string name = format.Groups[1].Value;
                suffix = ":" + (name == "ROMAN" ? "I" : name == "roman" ? "i" : name[0].ToString());
            }
            if (Regex.IsMatch(code, @"^SEQ\s+", FieldOptions))
                return Regex.IsMatch(code, @"\\h\b", FieldOptions) ? "" : "{n" + suffix + "}";
            if (code.StartsWith("="))
                return (code.IndexOf(Chapter, StringComparison.OrdinalIgnoreCase) >= 0 ? "{c" : "{s") + suffix + "}";
            if (code == "QUOTE \"◊\"") return "\\◊";
            var heading = Regex.Match(code, @"^STYLEREF\s+(?:([1-9])|""([^""]+)"")\s+\\([ns])", FieldOptions);
            if (!heading.Success) return null;
            if (heading.Groups[1].Success) return "{h" + heading.Groups[1].Value + "}";
            return (heading.Groups[3].Value == "n" ? "{ref:" : "{style:") + heading.Groups[2].Value + "}";
        }

        // Read the outer QUOTE only. Each nested expression is one template part,
        // even when a style counter itself contains another STYLEREF.
        internal static string ReadPattern(Word.Field field)
        {
            var outer = Regex.Match(Instructions(field), @"^\s*QUOTE\s+""(.*)""\s*$", FieldOptions | RegexOptions.Singleline);
            if (!outer.Success) return null;
            string body = outer.Groups[1].Value;
            var result = new StringBuilder();
            int depth = 0, start = 0;
            for (int i = 0; i < body.Length; i++)
            {
                char ch = body[i];
                if (ch == '\x13')
                {
                    if (depth++ == 0) start = i + 1;
                }
                else if (ch == '\x15')
                {
                    if (--depth != 0) continue;
                    string part = ReadPart(body.Substring(start, i - start).Split('\x14')[0].Trim());
                    if (part == null) return null;
                    result.Append(part);
                }
                else if (depth == 0)
                {
                    if (ch == '\\' && i + 1 < body.Length) ch = body[++i];
                    result.Append(Escape(ch.ToString()));
                }
            }
            string pattern = result.ToString();
            return depth == 0 && Valid(pattern) ? pattern : null;
        }

        internal static string HeadingName(Word.Document doc, string key)
        {
            return key.StartsWith("h", StringComparison.Ordinal)
                ? doc.Styles[-1 - (key[1] - '0')].NameLocal.Split(';', ',')[0] : key.Substring(key.IndexOf(':') + 1);
        }

        internal static string FirstHeading(Word.Document doc, string name)
        {
            try
            {
                var range = doc.Content;
                var find = range.Find;
                find.ClearFormatting();
                find.set_Style(name);
                if (find.Execute(FindText: "", Forward: true, Wrap: Word.WdFindWrap.wdFindStop,
                                 Format: true, MatchWildcards: false))
                    return (range.Paragraphs.First.Range.ListFormat.ListString ?? "").Trim().TrimEnd('.');
            }
            catch (COMException) { }
            return "";
        }

        static readonly Regex Rule = new Regex(@"\x13\s*IF\s+0\s*=\s*1\s+""IndexRule:([FS])([CP]):([A-Za-z0-9+/=]+)""\s+""""", FieldOptions);

        static bool IsBoundary(string code)
        {
            return ResetCode.IsMatch(code) || Rule.IsMatch(code);
        }

        static string StoredPattern(string code)
        {
            var match = Rule.Match(code);
            if (!match.Success) return null;
            try
            {
                string value = Encoding.UTF8.GetString(Convert.FromBase64String(match.Groups[3].Value));
                return Valid(value) ? value : null;
            }
            catch (FormatException) { return null; }
        }

        internal sealed class BoundaryInfo
        {
            internal Word.Field Field;
            internal BreakSpec Spec = new BreakSpec { Chapter = -1, Section = -1 };
            internal int? Chapter, Section;
            internal int PreviousChapter, PreviousSection, PreviousNumber;
            internal bool Custom;
            internal string Pattern, Label, Heading = "", Example = "";
            internal int Position { get { return Field == null ? 0 : Field.Code.Start - 1; } }
        }

        internal static int Advance(int previous, int change)
        {
            return change < 0 ? previous : change == 0 ? previous + 1 : change;
        }

        internal static List<BoundaryInfo> Boundaries(Word.Document doc, bool examples)
        {
            var rows = new List<BoundaryInfo> { new BoundaryInfo() };
            var current = rows[0];
            int chapter = 1, section = 1, number = 0;
            foreach (Word.Field field in Candidates(doc))
            {
                if (field.Type != Word.WdFieldType.wdFieldQuote) continue;
                string code = Instructions(field);
                if (IsBoundary(code))
                {
                    var rule = Rule.Match(code);
                    if (rows.Count == 1 && current.Field == null &&
                        (rule.Groups[1].Value == "F" || (!rule.Success && field.Code.Start == 1)))
                        rows.Clear();
                    current = new BoundaryInfo { Field = field, Spec = ReadBreak(field),
                        Custom = rule.Groups[2].Value == "C", Pattern = StoredPattern(code), PreviousNumber = number };
                    if (current.Spec.Start > 0) number = current.Spec.Start - 1;
                    rows.Add(current);
                }
                else if (examples && NumberCode.IsMatch(code))
                {
                    if (current.Example.Length == 0)
                    {
                        current.Example = field.Result.Text ?? "";
                        if (current.Pattern == null) current.Pattern = ReadPattern(field);
                    }
                    ++number;
                }
            }
            string fallback = Pattern(doc);
            for (int i = 0; i < rows.Count; ++i)
            {
                var row = rows[i];
                row.Label = "Раздел " + (i + 1);
                row.PreviousChapter = chapter;
                row.PreviousSection = section;
                chapter = Advance(chapter, row.Spec.Chapter);
                section = Advance(section, row.Spec.Section);
                if (row.Pattern == null) row.Pattern = fallback;
                if (!examples || row.Custom) continue;
                foreach (Match token in Token.Matches(row.Pattern))
                {
                    string key = token.Groups[1].Value;
                    if (key.Length > 3 || key.StartsWith("h", StringComparison.Ordinal))
                        row.Heading = HeadingName(doc, key);
                    else if (key.StartsWith("c", StringComparison.Ordinal)) row.Chapter = chapter;
                    else if (key.StartsWith("s", StringComparison.Ordinal)) row.Section = section;
                }
            }
            return rows;
        }

        internal static int Current(List<BoundaryInfo> rows, int position)
        {
            return Math.Max(0, rows.FindLastIndex(row => row.Position <= position));
        }

        internal static void ApplyRule(Word.Range point, string pattern, bool custom, BreakSpec spec, bool all)
        {
            var doc = point.Document;
            var rows = Boundaries(doc, false);
            int index = Current(rows, point.Start);
            var template = Number(pattern);
            var targets = all ? rows : new List<BoundaryInfo> { rows[index] };
            if (targets.Exists(row => row.Field != null && row.Field.Locked))
                throw new InvalidOperationException("Поле начала нумерации заблокировано.");
            foreach (var row in targets)
            {
                var code = Boundary(spec, pattern, custom, row == rows[0]);
                if (row.Field == null) row.Field = code.Add(doc.Range(0, 0));
                else code.Replace(row.Field);
            }
            if (all) Refresh(doc, template, null, 1);
            else
            {
                int end = index + 1 < rows.Count ? rows[index + 1].Position : doc.Content.End;
                Refresh(doc, template, doc.Range(index == 0 ? 0 : rows[index].Position, end), 2);
            }
        }

        internal static void Split(Word.Range point)
        {
            point.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            var doc = point.Document;
            var rows = Boundaries(doc, true);
            var row = rows[Current(rows, point.Start)];
            if (row.Field != null && point.Start >= row.Position && point.Start <= row.Field.Result.End)
                point.SetRange(row.Field.Result.End + 1, row.Field.Result.End + 1);
            var number = At(point);
            if (number != null)
            {
                var range = Whole(number);
                if (range.Start < point.Start && point.Start < range.End)
                    throw new InvalidOperationException("Поместите курсор за пределами номера.");
            }
            var marker = Boundary(row.Spec, row.Pattern, row.Custom).Add(point);
            var caret = Whole(marker);
            caret.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            caret.Select();
            Update(doc);
        }

        internal static void MergeAll(Word.Document doc)
        {
            var rows = Boundaries(doc, true);
            if (rows.Count == 1) return;
            var template = Number(rows[0].Pattern);
            // Check every boundary before deleting any. The first can be implicit.
            for (int i = 1; i < rows.Count; ++i)
                if (rows[i].Field.Locked)
                    throw new InvalidOperationException("Начало раздела " + (i + 1) + " заблокировано.");
            int start = rows[1].Position;
            for (int i = rows.Count - 1; i > 0; --i) rows[i].Field.Delete();
            Refresh(doc, template, doc.Range(start, doc.Content.End), 2);
        }

        internal static void Merge(Word.Range point)
        {
            var doc = point.Document;
            var rows = Boundaries(doc, true);
            int index = Current(rows, point.Start);
            if (index <= 0) throw new InvalidOperationException("Первый раздел начинается с начала документа. Удалять нечего.");
            var field = rows[index].Field;
            if (field.Locked) throw new InvalidOperationException("Поле начала нумерации заблокировано.");
            int start = rows[index].Position;
            field.Delete();
            int end = index + 1 < rows.Count ? rows[index + 1].Position : doc.Content.End;
            Refresh(doc, Number(rows[index - 1].Pattern), doc.Range(start, end), 2);
        }
    }
}
