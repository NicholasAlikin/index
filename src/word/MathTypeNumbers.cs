using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    // MathType 7 desktop uses Word fields, bookmarks and two document properties.
    // Run only on the temporary copy, after replacing the equation objects.
    internal static partial class MathTypeNumbers
    {
        const RegexOptions Options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
        static readonly Regex Counter = new Regex(@"(?:^|\x13)\s*SEQ\s+""?Index(?:Equation|Chapter|Section|EqS[0-9a-f]{8})\b", Options);
        static readonly Regex MathType = new Regex(@"(?:^|\x13)\s*SEQ\s+MT(?:Eqn|Chap|Sec)\b", Options);
        static readonly Regex Number = new Regex(
            @"^\s*QUOTE\s+""([(\[]?)\x13\s*SEQ\s+IndexEquation\s*(?:\x14[0-9]*)?\x15([)\]]?)""\s*$", Options);
        static readonly Regex Reference = new Regex(@"^\s*REF\s+(IndexEqF?[0-9a-f]{32})\b", Options);
        const string SectionStyle = "MTEquationSection";
        const string FormatProperty = "MTEquationNumber2";

        static InvalidOperationException Unsupported()
        {
            return new InvalidOperationException("Для MathType выберите единый формат (1), [1] или 1 " +
                "без глав, параграфов, сбросов счетчика и заблокированных полей.");
        }

        static string Instructions(Word.Field field)
        {
            Word.Range code = field.Code;
            code.TextRetrievalMode.IncludeFieldCodes = true;
            code.TextRetrievalMode.IncludeHiddenText = true;
            return code.Text ?? "";
        }

        // MACROBUTTON and GOTOBUTTON have no result separator. Editing the
        // QUOTE/REF code in place leaves a stale result that breaks F9 on reopen.
        static Word.Field Add(Word.Range range, string text, params string[] children)
        {
            var field = range.Fields.Add(range, Word.WdFieldType.wdFieldEmpty, "", false);
            field.Code.Text = " " + text;
            int start = field.Code.Start + 1, pos = text.Length;
            // Fill from right to left so results don't shift the next slot.
            for (int i = children.Length - 1; i >= 0; --i)
            {
                pos = text.LastIndexOf('◊', pos - 1);
                var slot = field.Code.Duplicate;
                slot.SetRange(start + pos, start + pos + 1);
                slot.Fields.Add(slot, Word.WdFieldType.wdFieldEmpty, children[i], false);
            }
            field.Update();
            return field;
        }

        internal static void ClearProperties(Word.Document doc)
        {
            dynamic properties = doc.CustomDocumentProperties;
            for (int i = properties.Count; i > 0; --i)
            {
                dynamic property = properties[i];
                if (property.Name == FormatProperty || property.Name == SectionStyle) property.Delete();
            }
        }

        static void Initialise(Word.Document doc, string format)
        {
            ClearProperties(doc);
            dynamic properties = doc.CustomDocumentProperties;
            properties.Add(SectionStyle, false, Office.MsoDocProperties.msoPropertyTypeString, "1");
            properties.Add(FormatProperty, false, Office.MsoDocProperties.msoPropertyTypeString, format);

            Word.Style style;
            try { style = doc.Styles[SectionStyle]; }
            catch (COMException ex)
            {
                if ((ex.ErrorCode & 0xffff) != 5941) throw;
                style = doc.Styles.Add(SectionStyle, Word.WdStyleType.wdStyleTypeCharacter);
                style.Font.Hidden = -1;
                style.Font.Color = Word.WdColor.wdColorRed;
            }
            if (style.Type != Word.WdStyleType.wdStyleTypeCharacter || style.Font.Hidden != -1)
                throw new InvalidOperationException("Стиль MTEquationSection не подходит для скрытой метки MathType.");

            const string action = "MACROBUTTON MTEditEquationSection2 ";
            const string title = "Equation Chapter 1 Section 1";
            var marker = Add(doc.Range(0, 0), action + title + "◊◊◊", @"SEQ MTEqn \r \h \* MERGEFORMAT",
                @"SEQ MTSec \r 1 \h \* MERGEFORMAT", @"SEQ MTChap \r 1 \h \* MERGEFORMAT");
            int at = marker.Code.Start + 1 + action.Length;
            doc.Range(at, at + title.Length).set_Style(style);
        }

        static void ClearPreferences(Word.Document doc)
        {
            var variables = doc.Variables;
            for (int i = variables.Count; i > 0; --i)
            {
                Word.Variable variable = variables[i];
                string key = variable.Name;
                if (key == "IndexEquationTags" || key == "IndexEquationPattern" || key == "IndexEquationShortcuts" ||
                    Regex.IsMatch(key, @"^IndexTag_IndexEqF?[0-9a-f]{32}$", Options))
                    variable.Delete();
            }
        }

        static bool HasMathType(Word.Field field)
        {
            foreach (Word.InlineShape shape in field.Code.Paragraphs.First.Range.InlineShapes)
                if (shape.Type == Word.WdInlineShapeType.wdInlineShapeEmbeddedOLEObject &&
                    String.Equals(shape.OLEFormat.ProgID, "Equation.DSMT4", StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        static InvalidOperationException InvalidImport()
        {
            return new InvalidOperationException("Не удалось перенести нумерацию MathType. Проверьте формат номеров, блокировки и ссылки.");
        }

        // Word exposes the nested SEQ and REF fields separately as well.
        static string Normalise(string instructions)
        {
            string code = Regex.Replace(instructions, @"\x14[^\x15]*\x15", "}");
            code = code.Replace('\x13', '{').Replace('\x15', '}');
            return Regex.Replace(code, @"\s+|\\\*\s*MERGEFORMAT", "", Options);
        }

        static bool IsButton(string code)
        {
            return Regex.IsMatch(code, @"^(MACROBUTTONMT(PlaceRef|EditEquationSection)|GOTOBUTTONZEqnNum)", Options);
        }

        // Word fields and DOCX runs use the same grammar and ordering rules.
        sealed class ImportPlan<T>
        {
            internal readonly List<T> markers = new List<T>();
            internal readonly List<T> numbers = new List<T>();
            internal readonly List<KeyValuePair<T, string>> links = new List<KeyValuePair<T, string>>();
            internal string pattern;

            internal readonly Dictionary<T, BreakSpec> boundaries = new Dictionary<T, BreakSpec>();
            internal readonly Dictionary<T, Numbers.Code> custom = new Dictionary<T, Numbers.Code>();

            static int CounterValue(Match marker, string name)
            {
                if (!marker.Groups[name].Success) return -1;
                var value = marker.Groups[name + "Value"];
                return value.Success ? Int32.Parse(value.Value) : 0;
            }

            internal bool Add(T field, string code, string raw)
            {
                // An empty navigation button has no displayed REF to replace.
                if (Regex.IsMatch(code, @"^GOTOBUTTONZEqnNum\d+$", Options)) return true;
                var link = Regex.Match(code, @"^GOTOBUTTON(ZEqnNum\d+)\{REF\1(?:\\\*Charformat)?(?:\\!)?\}$", Options);
                if (link.Success)
                {
                    links.Add(new KeyValuePair<T, string>(field, link.Groups[1].Value));
                    return true;
                }
                var marker = Regex.Match(code, @"^MACROBUTTONMTEditEquationSection2[^{]*\{SEQMTEqn\\r\\h\}" +
                    @"(?<section>\{SEQMTSec(?:\\r(?<sectionValue>[1-9][0-9]{0,5}))?\\h\})?" +
                    @"(?<chapter>\{SEQMTChap(?:\\r(?<chapterValue>[1-9][0-9]{0,5}))?\\h\})?$", Options);
                if (marker.Success)
                {
                    var spec = new BreakSpec {
                        Section = CounterValue(marker, "section"),
                        Chapter = CounterValue(marker, "chapter"), Start = 1
                    };
                    // Repeated initial 1.1 markers are implicit in index.
                    if (numbers.Count != 0 || boundaries.Count != 0 || spec.Section != 1 || spec.Chapter != 1)
                        boundaries.Add(field, spec);
                    markers.Add(field);
                    return true;
                }
                if (Regex.IsMatch(code, @"^MACROBUTTONMTEditEquationSection", Options)) return false;
                var match = Regex.Match(code, @"^MACROBUTTONMTPlaceRef\{SEQMTEqn\\h\}([(\[]?)" +
                    @"(?<chapter>\{SEQMTChap\\c(?:\\\*Arabic)?\}\.)?(?<section>\{SEQMTSec\\c(?:\\\*Arabic)?\}\.)?" +
                    @"(?<heading>\{STYLEREF""[^""{}]+""\\n\}\.)?" +
                    @"\{SEQMTEqn\\c(?:\\\*Arabic)?\}([)\]]?)$", Options);
                string brackets = match.Groups[1].Value + match.Groups[2].Value;
                string prefix = (match.Groups["chapter"].Success ? "{c}." : "") +
                                (match.Groups["section"].Success ? "{s}." : "");
                string format = match.Groups[1].Value + prefix + "{n}" + match.Groups[2].Value;
                if (!match.Success || (brackets != "()" && brackets != "[]" && brackets != "") ||
                    (prefix.Length != 0 && markers.Count == 0)) throw InvalidImport();
                if (match.Groups["heading"].Success)
                {
                    // Keep the original style name including spaces. Only the marker resets the counter.
                    var style = Regex.Match(raw, @"\x13\s*STYLEREF\s+""([^""{}\\\p{Cc}◊]+)""\s*\\n\b", Options);
                    if (!style.Success || prefix.Length != 0) return false;
                    string local = match.Groups[1].Value + "{ref:" + style.Groups[1].Value + "}.{n}" + match.Groups[2].Value;
                    custom.Add(field, Numbers.Number(local));
                }
                else if (pattern != null && pattern != format) custom.Add(field, Numbers.Number(format));
                if (pattern == null) pattern = format;
                numbers.Add(field);
                return true;
            }
        }

        // These buttons have no result separator. Result.End includes the next character.
        static Word.Range ButtonRange(Word.Field field)
        {
            var code = field.Code;
            code.SetRange(code.Start - 1, code.End + 1);
            return code;
        }

        internal static bool Import(Word.Document doc, Action<string> progress = null)
        {
            if (progress != null) progress("Чтение полей MathType");
            var plan = new ImportPlan<Word.Field>();
            var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var nested = new HashSet<int>();
            bool mixed = false;
            foreach (Word.Field field in doc.Fields)
            {
                if (field.Type == Word.WdFieldType.wdFieldSequence)
                {
                    if (MathType.IsMatch(field.Code.Text) && !nested.Contains(field.Code.Start)) throw InvalidImport();
                    if (Counter.IsMatch(field.Code.Text)) mixed = true;
                    continue;
                }
                if (field.Type != Word.WdFieldType.wdFieldMacroButton &&
                    field.Type != Word.WdFieldType.wdFieldGoToButton) continue;
                string raw = Instructions(field);
                string code = Normalise(raw);
                if (!IsButton(code)) continue;
                if (field.Locked) throw InvalidImport();
                foreach (Word.Field child in field.Code.Fields)
                {
                    if (child.Locked) throw InvalidImport();
                    nested.Add(child.Code.Start);
                }
                if (!plan.Add(field, code, raw)) return false;
            }
            var markers = plan.markers;
            var numbers = plan.numbers;
            var links = plan.links;
            string pattern = plan.pattern;
            if (markers.Count == 0 && numbers.Count == 0 && links.Count == 0) return true;
            if (mixed) throw InvalidImport();
            if (progress != null) progress("Замена полей параграфа MathType");
            for (int i = markers.Count - 1; i >= 0; --i)
            {
                BreakSpec boundary;
                if (plan.boundaries.TryGetValue(markers[i], out boundary))
                    Numbers.Boundary(boundary, pattern ?? "").Add(ButtonRange(markers[i]));
                else markers[i].Delete();
            }
            if (progress != null) progress("Установка формата номеров");
            if (pattern != null) Numbers.Format(doc.Content, pattern, 0);
            var defaultNumber = Numbers.Number(pattern ?? Numbers.Pattern(doc));
            int ordinal = 0;
            foreach (var field in numbers)
            {
                if (progress != null) progress("Замена номера № " + (++ordinal));
                var range = ButtonRange(field);
                var bookmarks = new List<string>();
                foreach (Word.Bookmark bookmark in range.Bookmarks)
                    if (Regex.IsMatch(bookmark.Name, @"^(ZEqnNum\d+|IndexEqF?[0-9a-f]{32})$", Options))
                        bookmarks.Add(bookmark.Name);
                Numbers.Code template;
                var number = plan.custom.TryGetValue(field, out template) ? template.Add(range) : defaultNumber.Add(range);
                foreach (string name in bookmarks) doc.Bookmarks.Add(name, Numbers.Whole(number));
                foreach (string name in bookmarks)
                    if (name.StartsWith("ZEqnNum", StringComparison.OrdinalIgnoreCase))
                        names.Add(name, Numbers.Identity(number, true));
            }
            ordinal = 0;
            foreach (var pair in links)
            {
                if (progress != null) progress("Замена ссылки № " + (++ordinal));
                string name;
                if (!names.TryGetValue(pair.Value, out name)) throw InvalidImport();
                var range = ButtonRange(pair.Key);
                range.Fields.Add(range, Word.WdFieldType.wdFieldEmpty, "REF " + name + @" \h", false);
            }
            if (progress != null) progress("Обновление номеров и ссылок");
            ClearProperties(doc);
            Numbers.Update(doc);
            return true;
        }

        internal static void Convert(Word.Document doc, Action<string> progress = null)
        {
            var fields = new List<KeyValuePair<Word.Field, string>>();
            var links = new List<Word.Field>();
            var children = new HashSet<int>();
            var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            string format = null;
            bool mixed = false;
            foreach (Word.Field field in doc.Fields)
            {
                if (field.Type == Word.WdFieldType.wdFieldRef && Reference.IsMatch(field.Code.Text))
                {
                    if (field.Locked || !Regex.IsMatch(field.Code.Text, @"^\s*REF\s+\w+\s+\\h\s*$", Options))
                        throw Unsupported();
                    links.Add(field);
                    continue;
                }
                if (field.Type != Word.WdFieldType.wdFieldQuote && field.Type != Word.WdFieldType.wdFieldSequence &&
                    field.Type != Word.WdFieldType.wdFieldMacroButton) continue;
                string code = Instructions(field);
                if (MathType.IsMatch(code)) mixed = true;
                if (!Counter.IsMatch(code)) continue;
                // Word enumerates the inner SEQ immediately after its QUOTE.
                if (field.Type == Word.WdFieldType.wdFieldSequence && children.Contains(field.Code.Start)) continue;
                var match = Number.Match(code);
                string pattern = match.Groups[1].Value + "#E1" + match.Groups[2].Value;
                if (!match.Success || field.Locked || field.Code.Fields.Count != 1 || field.Code.Fields[1].Locked ||
                    (pattern != "(#E1)" && pattern != "[#E1]" && pattern != "#E1") ||
                    (format != null && pattern != format)) throw Unsupported();
                format = pattern;
                children.Add(field.Code.Fields[1].Code.Start);
                string id = Numbers.Identity(field, false);
                if (id != null && id.Length == 40 && !HasMathType(field))
                    throw new InvalidOperationException("У номера " + field.Result.Text + " нет формулы MathType. Проверьте этот абзац.");
                fields.Add(new KeyValuePair<Word.Field, string>(field, id));
                if (id != null) names.Add(id, null);
            }
            if (mixed && fields.Count != 0)
                throw new InvalidOperationException("В документе есть две нумерации, index и MathType. Объедините их перед экспортом.");
            int next = 100000;
            foreach (var link in links)
            {
                string id = Reference.Match(link.Code.Text).Groups[1].Value;
                if (!names.ContainsKey(id)) throw new InvalidOperationException("Не найден номер для ссылки index. Обновите ссылки в исходном документе.");
                if (names[id] != null) continue;
                string name;
                do { name = "ZEqnNum" + next++; } while (doc.Bookmarks.Exists(name));
                names[id] = name;
            }

            ClearPreferences(doc);
            if (fields.Count == 0) return;
            Initialise(doc, format);
            foreach (var pair in fields)
            {
                if (progress != null) progress("Перенос номеров в MathType");
                string id = pair.Value;
                var button = Add(Numbers.Whole(pair.Key), @"MACROBUTTON MTPlaceRef \* MERGEFORMAT ◊" + format.Replace("#E1", "◊"),
                    @"SEQ MTEqn \h \* MERGEFORMAT", @"SEQ MTEqn \c \* Arabic \* MERGEFORMAT");
                if (id == null) continue;
                var value = button.Code.Fields[2];
                // MathType bookmarks include the visible parentheses and the
                // current-value field, never the hidden increment.
                int pad = format == "#E1" ? 0 : 1;
                var visible = doc.Range(value.Code.Start - 1 - pad, value.Result.End + 1 + pad);
                doc.Bookmarks.Add(id, visible);
                if (names[id] != null) doc.Bookmarks.Add(names[id], visible);
            }
            foreach (var link in links)
            {
                if (progress != null) progress("Перенос ссылок в MathType");
                string name = names[Reference.Match(link.Code.Text).Groups[1].Value];
                Add(Numbers.Whole(link), "GOTOBUTTON " + name + @"  \* MERGEFORMAT ◊",
                    "REF " + name + @" \* Charformat \! \* MERGEFORMAT");
            }
        }
    }
}
