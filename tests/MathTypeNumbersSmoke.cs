using System;
using System.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    public static class MathTypeNumbersSmoke
    {
        static void Check(bool ok, string detail)
        {
            if (!ok) throw new Exception(detail);
        }

        static Word.Range End(Word.Document doc)
        {
            int at = doc.Content.End - 1;
            return doc.Range(at, at);
        }

        static string Visible(Word.Document doc)
        {
            Word.Range range = doc.Content;
            range.TextRetrievalMode.IncludeHiddenText = false;
            range.TextRetrievalMode.IncludeFieldCodes = false;
            return range.Text.Replace("\r", "|");
        }

        static void Reject(Word.Document doc)
        {
            string before = Visible(doc);
            try { MathTypeNumbers.Convert(doc); }
            catch (InvalidOperationException)
            {
                Check(Visible(doc) == before && Numbers.List(doc).Count != 0, "Rejected document changed");
                return;
            }
            throw new Exception("Invalid export was accepted");
        }

        public static void Run(object document, string pattern)
        {
            var doc = (Word.Document)document;
            MathTypeNumbers.Convert(doc);
            doc.Variables.Add("OtherSetting", "unrelated");
            doc.Variables.Add("IndexEquationShortcuts", "index");
            Numbers.Format(End(doc), "({c}.{s}.{n})", 0);
            Numbers.Insert(End(doc));
            Reject(doc);
            Numbers.Format(End(doc), pattern, 1);
            var first = Numbers.List(doc)[0];
            first.Locked = true;
            Reject(doc);
            first.Locked = false;
            Numbers.SetBreak(End(doc), null, new BreakSpec { Chapter = -1, Section = -1, Start = 3 });
            Reject(doc);
            doc.Content.Delete();

            first = Numbers.Insert(End(doc));
            Numbers.Reference(End(doc), first);
            doc.Bookmarks[Numbers.Identity(first, false)].Delete();
            Reject(doc);
            doc.Content.Delete();
            Numbers.Insert(End(doc));
            var other = End(doc);
            other.Fields.Add(other, Word.WdFieldType.wdFieldEmpty, "SEQ MTEqn", false);
            Reject(doc);
            doc.Content.Delete();

            first = Numbers.Insert(End(doc));
            doc.Bookmarks.Add("IndexEqF" + Guid.NewGuid().ToString("N"), Numbers.Whole(first));
            Reject(doc);
            doc.Content.Delete();

            Tags.Enable(doc, true);
            End(doc).Text = "See ";
            End(doc).InsertParagraphAfter();
            Tags.Assign(Numbers.Insert(End(doc)), "eq:one");
            End(doc).InsertParagraphAfter();
            Tags.Assign(Numbers.Insert(End(doc)), "eq:two");
            var fields = Numbers.List(doc);
            Numbers.Reference(doc.Range(4, 4), fields[1]);
            End(doc).InsertParagraphAfter();
            Numbers.Reference(End(doc), fields[0]);
            End(doc).Text = ", ";
            Numbers.Reference(End(doc), fields[1]);
            End(doc).InsertParagraphAfter();
            var point = End(doc);
            point.Fields.Add(point, Word.WdFieldType.wdFieldEmpty, "QUOTE \"SEQ IndexEquation\"", false);
            Console.WriteLine("Original " + Visible(doc));
            MathTypeNumbers.Convert(doc);
            Verify(doc, pattern);
        }

        public static void Import(object document, string pattern, bool inserted)
        {
            var doc = (Word.Document)document;
            MathTypeNumbers.Import(doc);
            Check(Numbers.List(doc).Count == (inserted ? 3 : 2) && Numbers.Pattern(doc) == pattern, "Missing index numbers");
            Check(doc.Fields.Update() == 0, "Broken index references");
            if (inserted)
            {
                string digits = new string(Visible(doc).Where(Char.IsDigit).ToArray());
                Check(digits == "312323", Visible(doc));
                return;
            }
            string expected = "See 2|1|2|1, 2|SEQ IndexEquation|".Replace("1", pattern.Replace("{n}", "1"))
                .Replace("2", pattern.Replace("{n}", "2"));
            Check(Visible(doc) == expected, Visible(doc));
        }

        public static void CheckResults(object document, string pattern, string digits)
        {
            var doc = (Word.Document)document;
            string expected = String.Concat(digits.Select(d => pattern.Replace("{n}", d.ToString())));
            string actual = "";
            foreach (Word.Field field in doc.Fields)
            {
                if (field.Type == Word.WdFieldType.wdFieldRef) actual += field.Result.Text;
                if (field.Type != Word.WdFieldType.wdFieldMacroButton || !field.Code.Text.Contains("MTPlaceRef")) continue;
                Word.Range display = field.Code.Duplicate;
                display.Start = display.Fields[1].Code.End + 1;
                display.TextRetrievalMode.IncludeFieldCodes = false;
                actual += display.Text;
            }
            Check(actual == expected, "Expected " + expected + ", got " + actual);
            Console.WriteLine("Passed " + actual);
        }

        public static void Verify(object document, string pattern)
        {
            var doc = (Word.Document)document;
            CheckResults(doc, pattern, "21212");
            Check(doc.Variables.Count == 1 && doc.Variables["OtherSetting"].Value == "unrelated", "Wrong variables");
            Check(Visible(doc).Contains("SEQ IndexEquation"), "Unrelated QUOTE removed");
            Check(!Numbers.List(doc).Any(), "index numbers remain");
            Check(doc.Fields.Cast<Word.Field>().Count(f => f.Code.Text.TrimStart().StartsWith("MACROBUTTON MTPlaceRef")) == 2, "Wrong MT numbers");
            Check(doc.Fields.Cast<Word.Field>().Count(f => f.Code.Text.TrimStart().StartsWith("GOTOBUTTON ZEqnNum")) == 3, "Wrong MT links");
            Check(doc.Bookmarks.Cast<Word.Bookmark>().Count(b => b.Name.StartsWith("ZEqnNum")) == 2, "Wrong MT bookmarks");
            Check(doc.Bookmarks.Cast<Word.Bookmark>().Count(b => b.Name.StartsWith("IndexEq")) == 2, "Missing original bookmarks");
            Check(doc.Fields.Update() == 0, "F9 error");
            CheckResults(doc, pattern, "21212");
        }
    }
}
