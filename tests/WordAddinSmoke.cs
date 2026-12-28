using System;
using System.Linq;
using Word = Microsoft.Office.Interop.Word;
using Fields = IndexWord.Numbers;

namespace IndexWord
{
    // Compiled into the separate test driver, never registered in Word.
    public static class Smoke
    {
        public static void Run(object application, string mode)
        {
            Commands.Execute((Word.Application)application, mode);
        }

        static void Check(bool ok, string detail)
        {
            if (!ok) throw new Exception(detail);
        }

        static Word.Range End(Word.Document doc)
        {
            int at = doc.Content.End - 1;
            return doc.Range(at, at);
        }

        static void Expect(Word.Document doc, string expected)
        {
            string actual = String.Join(" ", Fields.List(doc).Select(f => f.Result.Text));
            Check(actual == expected, "Expected " + expected + ", got " + actual + " in " + doc.Content.Text);
            Console.WriteLine("Verified " + actual);
        }

        public static void Numbers(object application)
        {
            Check(WordShortcuts.Command(true, false, true) == "inline" &&
                  WordShortcuts.Command(false, false, true) == "display" &&
                  WordShortcuts.Command(false, true, true) == "right", "Wrong Q command");
            Check(WordShortcuts.Command(true, true, true) == null &&
                  WordShortcuts.Command(false, false, false) == null &&
                  WordShortcuts.Command(true, false, false) == null, "Unexpected Q shortcut");
            foreach (string invalid in new[] { "", "{n}{n}", "{c}", "{h1}.{c}.{n}", "{h2}.{h3}.{n}",
                "{z}.{n}", "{n}\\h", "{n}\"", "{style:x\\y}.{n}", "{n}\r", new string('x', 99) + "{n}" })
                Check(!Fields.Valid(invalid), "Invalid pattern accepted: " + invalid);

            var app = (Word.Application)application;
            var doc = app.ActiveDocument;
            Fields.Format(End(doc), "({c}.{s}.{n})", 0);
            Run(app, "number");
            Run(app, "number");
            Run(app, "section");
            Run(app, "number");
            Run(app, "chapter");
            Run(app, "number");
            Expect(doc, "(1.1.1) (1.1.2) (1.2.1) (2.1.1)");
            Word.Field last = Fields.PreviousBreak(End(doc));
            var spec = Fields.ReadBreak(last);
            Check(spec.Chapter == 0 && spec.Section == 1 && spec.Start == 1, "Next chapter marker");
            spec.Chapter = 3;
            spec.Section = 5;
            spec.Start = 4;
            Fields.SetBreak(End(doc), last, spec);
            Fields.Insert(End(doc));
            Check(doc.Fields.Update() == 0, "F9 rejected a field");
            Expect(doc, "(1.1.1) (1.1.2) (1.2.1) (3.5.4) (3.5.5)");
            Fields.Reference(End(doc), Fields.List(doc)[3]);
            Word.Field link = doc.Fields[doc.Fields.Count];
            Check(link.Result.Text == "(3.5.4)", "Wrong REF: " + link.Result.Text);
            Fields.Format(Fields.Whole(Fields.List(doc)[3]), "(А.{n})", 2);
            Expect(doc, "(1.1.1) (1.1.2) (1.2.1) (А.4) (3.5.5)");
            Check(link.Result.Text == "(А.4)", "REF after selection format: " + link.Result.Text);
            Fields.Format(End(doc), "[{c:I}-{s:A}-{n}]", 1);
            Expect(doc, "[I-A-1] [I-A-2] [I-B-1] [III-E-4] [III-E-5]");
            Check(link.Result.Text == "[III-E-4]", "REF after reformat");
            Fields.Format(End(doc), "Б.{n}", 0);
            Fields.Insert(End(doc));
            Expect(doc, "[I-A-1] [I-A-2] [I-B-1] [III-E-4] [III-E-5] Б.6");
            Fields.SetBreak(End(doc), null, new BreakSpec { Chapter = -1, Section = -1, Start = 1 });
            Fields.Insert(End(doc));
            Check(Fields.List(doc).Last().Result.Text == "Б.1", "Restart without a chapter");
            doc.Content.Delete();
            Word.Range unrelated = End(doc);
            var quote = doc.Fields.Add(unrelated, Word.WdFieldType.wdFieldEmpty,
                "QUOTE \"Пример SEQ IndexEquation\"", false);
            End(doc).InsertParagraphAfter();
            Fields.Insert(End(doc));
            Fields.Reference(doc.Range(0, 0), Fields.List(doc)[0]);
            Word.Field forward = doc.Fields[1];
            End(doc).InsertParagraphAfter();
            Fields.Insert(doc.Range(quote.Result.End + 1, quote.Result.End + 1));
            Fields.Format(End(doc), "({n})", 1);
            Check(quote.Result.Text == "Пример SEQ IndexEquation", "Changed a foreign QUOTE");
            Check(forward.Result.Text == "(2)", "REF before target: " + forward.Result.Text);
            doc.Content.Delete();
            Headings(app);
        }

        static void Headings(Word.Application app)
        {
            var doc = app.ActiveDocument;
            var custom = doc.Styles.Add("Мой раздел", Word.WdStyleType.wdStyleTypeParagraph);
            custom.ParagraphFormat.OutlineLevel = Word.WdOutlineLevel.wdOutlineLevel2;
            var heading = doc.Styles[Word.WdBuiltinStyle.wdStyleHeading1];
            var list = doc.ListTemplates.Add(true, "Test");
            var first = list.ListLevels[1];
            first.NumberStyle = Word.WdListNumberStyle.wdListNumberStyleArabic;
            first.NumberFormat = "Глава %1.";
            first.LinkedStyle = heading.NameLocal;
            var second = list.ListLevels[2];
            second.NumberStyle = Word.WdListNumberStyle.wdListNumberStyleArabic;
            second.NumberFormat = "%1.%2.";
            second.LinkedStyle = custom.NameLocal;
            Check(Commands.Styles(doc).Contains(custom.NameLocal), "Style missing from the dialog");
            Action<Word.Style> title = delegate(Word.Style style) {
                Word.Range point = End(doc);
                point.Text = "Заголовок";
                point.set_Style(style);
                End(doc).InsertParagraphAfter();
                End(doc).set_Style(Word.WdBuiltinStyle.wdStyleNormal);
            };
            Action number = delegate {
                Fields.Insert(End(doc));
                End(doc).InsertParagraphAfter();
            };
            Fields.Format(End(doc), "({h1}.{n})", 0);
            title(heading);
            number();
            number();
            title(heading);
            number();
            Fields.Format(End(doc), "({style:Мой раздел}.{n})", 0);
            title(custom);
            number();
            number();
            title(custom);
            number();
            Check(doc.Fields.Update() == 0, "F9 in numbered headings");
            Expect(doc, "(1.1) (1.2) (2.1) (2.1.1) (2.1.2) (2.2.1)");
            doc.Paragraphs[1].Range.Delete();
            Check(doc.Fields.Update() == 0, "F9 after heading delete");
            Expect(doc, "(1.1) (1.2) (1.1) (1.1.1) (1.1.2) (1.2.1)");
            Fields.Reference(End(doc), Fields.List(doc).Last());
            End(doc).InsertParagraphAfter();
            Fields.SetBreak(End(doc), null, new BreakSpec { Chapter = 4, Section = 6, Start = 3 });
        }

        public static void Reopen(object application)
        {
            var doc = ((Word.Application)application).ActiveDocument;
            Check(Fields.Pattern(doc) == "({style:Мой раздел}.{n})", "Lost the number pattern");
            var marker = Fields.ReadBreak(Fields.PreviousBreak(End(doc)));
            Check(marker.Chapter == 4 && marker.Section == 6 && marker.Start == 3, "Lost the marker");
            Fields.Insert(End(doc));
            Check(doc.Fields.Update() == 0, "F9 after reopen");
            Expect(doc, "(1.1) (1.2) (1.1) (1.1.1) (1.1.2) (1.2.1) (1.2.3)");
            var link = doc.Fields.Cast<Word.Field>().Single(f => f.Type == Word.WdFieldType.wdFieldRef);
            Check(link.Result.Text == "(1.2.1)", "Lost the REF after reopen");

            var heading = doc.Styles[Word.WdBuiltinStyle.wdStyleHeading2];
            var list = doc.Styles[Word.WdBuiltinStyle.wdStyleHeading1].ListTemplate;
            list.ListLevels[2].LinkedStyle = heading.NameLocal;
            doc.Content.Delete();
            Fields.Format(End(doc), "{h2}.{n}", 0);
            foreach (var style in new[] { doc.Styles[Word.WdBuiltinStyle.wdStyleHeading1], heading, heading })
            {
                var line = End(doc);
                line.Text = "Заголовок";
                line.set_Style(style);
                End(doc).InsertParagraphAfter();
                End(doc).set_Style(Word.WdBuiltinStyle.wdStyleNormal);
                if (style.NameLocal != heading.NameLocal) continue;
                Fields.Insert(End(doc));
                End(doc).InsertParagraphAfter();
                Fields.Insert(End(doc));
                End(doc).InsertParagraphAfter();
            }
            Check(doc.Fields.Update() == 0, "F9 with Heading 2");
            Expect(doc, "1.1.1 1.1.2 1.2.1 1.2.2");
        }
    }
}
