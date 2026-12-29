using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    // MathType 7 desktop uses Word fields, bookmarks and two document properties.
    // Run only on the journal copy, after replacing the equation objects.
    internal static class MathTypeNumbers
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
                "без глав, разделов, сбросов счётчика и заблокированных полей.");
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

        static void Initialise(Word.Document doc, string format)
        {
            dynamic properties = doc.CustomDocumentProperties;
            for (int i = properties.Count; i > 0; --i)
            {
                dynamic property = properties[i];
                if (property.Name == FormatProperty || property.Name == SectionStyle) property.Delete();
            }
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

        internal static void Convert(Word.Document doc)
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
                string name = names[Reference.Match(link.Code.Text).Groups[1].Value];
                Add(Numbers.Whole(link), "GOTOBUTTON " + name + @"  \* MERGEFORMAT ◊",
                    "REF " + name + @" \* Charformat \! \* MERGEFORMAT");
            }
        }
    }
}
