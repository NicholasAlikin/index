using System;
using System.Linq;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;
using Fields = IndexWord.Numbers;

namespace IndexWord
{
    // Compiled into the separate test driver, never registered in Word.
    public static class Smoke
    {
        public static void PickerWindow()
        {
            string path = @"Software\IndexPickerSmoke-" + Guid.NewGuid().ToString("N");
            string key = @"HKEY_CURRENT_USER\" + path;
            var area = Screen.PrimaryScreen.WorkingArea;
            try
            {
                System.Drawing.Size enlarged;
                using (var picker = new ReferencePicker(key))
                {
                    var list = picker.Controls.OfType<ListView>().Single();
                    var original = picker.Size;
                    var before = list.Size;
                    list.Columns.Add("Tag");
                    list.Columns.Add("Number");
                    list.Columns.Add("Page");
                    for (int i = 0; i < 100; ++i) list.Items.Add(i.ToString());
                    var handle = picker.Handle;
                    var target = list.Handle;
                    picker.Width += 120;
                    picker.Height += 100;
                    enlarged = picker.Size;
                    Check(list.Width > before.Width && list.Height > before.Height, "List did not grow");
                    picker.SaveSize();
                    picker.ToggleList();
                    Check(picker.Width == original.Width && picker.Height < original.Height, "Compact size");
                    picker.SaveSize();
                    picker.ToggleList();
                    Check(picker.Size == enlarged && list.Height == before.Height + 100, "Expand size");
                    list.Items[2].Focused = list.Items[2].Selected = true;
                    var proc = list.GetType().GetMethod("WndProc",
                        System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
                    Action<int> wheel = delta => proc.Invoke(list, new object[] {
                        Message.Create(target, 0x020A, new IntPtr(delta << 16), IntPtr.Zero) });
                    if (SystemInformation.MouseWheelScrollLines != 0)
                    {
                        wheel(-480);
                        int first = list.TopItem.Index;
                        Check(first > 0, "Wheel did not scroll");
                        wheel(480);
                        Check(list.TopItem.Index == 0, "Reverse wheel");
                        for (int i = 0; i < 8; ++i) wheel(-60);
                        Check(list.TopItem.Index == first && list.Items[2].Selected, "Wheel burst or selection");
                    }
                    picker.ToggleList();
                    picker.Close();
                }
                for (int i = 0; i < 2; ++i)
                using (var reopened = new ReferencePicker(key))
                {
                    var handle = reopened.Handle;
                    var minimum = reopened.Size;
                    reopened.RestoreWindow(area);
                    Check(reopened.Height < minimum.Height && reopened.Width == minimum.Width, "Reopen hidden");
                    if (i == 1)
                    {
                        reopened.ToggleList();
                        Check(reopened.Size == enlarged, "Restore after hidden reopen");
                    }
                    reopened.Close();
                }
                using (var reopened = new ReferencePicker(key))
                {
                    reopened.RestoreWindow(area);
                    Check(reopened.Size == enlarged, "Reopen size");
                }
            }
            finally { Microsoft.Win32.Registry.CurrentUser.DeleteSubKey(path, false); }
            Console.WriteLine("PASS: picker wheel, saved size and list visibility across closes.");
        }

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
            Check(Tags.Valid("Сила, опора 1") && Tags.Valid("eq:энергия-2.а_1") && Tags.Valid(new string('t', 48)), "Valid tags rejected");
            foreach (string value in new[] { "", " a", ".1", "x\r", "{a}", "x\\z", new string('t', 49) })
                Check(!Tags.Valid(value), "Bad tag accepted: " + value);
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
            ManyFields(doc);
            doc.Content.Delete();
            Headings(app);
        }

        static void ManyFields(Word.Document doc)
        {
            Fields.Format(End(doc), "({c}.{s}.{n})", 0);
            for (int i = 0; i < 12; ++i)
            {
                Fields.Insert(End(doc));
                End(doc).InsertParagraphAfter();
            }
            var numbers = Fields.List(doc);
            Fields.Reference(doc.Range(0, 0), numbers.Last());
            Word.Field link = doc.Fields[1];
            numbers[0].Locked = true;
            Fields.Format(End(doc), "[{s}-{n}]", 1);
            Check(numbers[0].Result.Text == "(1.1.1)", "Replaced a locked number");
            Check(link.Result.Text == "[1-12]", "Forward REF after bulk format");
            numbers[0].Locked = false;
            numbers[1].Result.Paragraphs.First.Range.Delete();
            Fields.Update(doc);
            Check(link.Result.Text == "[1-11]", "Forward REF after bulk update");
            Check(doc.Fields.Update() == 0 && link.Result.Text == "[1-11]", "F9 after bulk format");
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
            Check(!Tags.Enabled(doc), "Tag mode should start off");
            Tags.Enable(doc, true);
            var target = Fields.List(doc).Last();
            Tags.Assign(target, "eq:масса");
            bool duplicate = false;
            try { Tags.Assign(Fields.List(doc).First(), "EQ:Масса"); }
            catch (InvalidOperationException) { duplicate = true; }
            Check(duplicate, "Duplicate tag accepted");
            Fields.Reference(End(doc), target);
            var link = doc.Fields[doc.Fields.Count];
            Check(link.Result.Text == "(2.2.1)", "REF before heading change");
            Tags.Assign(target, "eq:баланс");
            Tags.Enable(doc, false);
            doc.Paragraphs[1].Range.Delete();
            Check(doc.Fields.Update() == 0, "F9 after heading delete");
            Expect(doc, "(1.1) (1.2) (1.1) (1.1.1) (1.1.2) (1.2.1)");
            Check(link.Result.Text == "(1.2.1)", "F9 REF after heading delete: " + link.Result.Text);
            Tags.Enable(doc, true);
            Check(Tags.For(Fields.List(doc).Last(), Tags.Read(doc)) == "eq:баланс", "Lost tag on mode switch");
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
            Check(Tags.Enabled(doc) && Tags.For(Fields.List(doc)[5], Tags.Read(doc)) == "eq:баланс", "Tag after reopen");
            Console.WriteLine("PASS: tags, rename, uniqueness, REF after heading change and reopen.");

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
            var last = Fields.List(doc).Last();
            Fields.Reference(doc.Range(0, 0), last);
            var firstLink = doc.Fields[1];
            Check(firstLink.Result.Text == "1.2.2", "Forward link before heading change");
            doc.Paragraphs[2].Range.Delete();
            Fields.Update(doc);
            Check(firstLink.Result.Text == "1.1.2", "Forward link after heading change: " + firstLink.Result.Text);
            Fields.List(doc).Last().Result.Paragraphs.First.Range.Delete();
            Fields.Update(doc);
            ExpectMissing(firstLink);
        }

        static void ExpectMissing(Word.Field field)
        {
            string value = field.Result.Text ?? "";
            Check(value.Contains("Ошибка") || value.Contains("Error!"), "Stale reference: " + value);
            Console.WriteLine("PASS: deleted target -> " + value);
        }

        public static void VerifyTags(object application)
        {
            var doc = ((Word.Application)application).ActiveDocument;
            Fields.Format(End(doc), "[{n}]", 1);
            var map = Tags.Read(doc);
            var names = Fields.List(doc).Select(field => Tags.For(field, map));
            Check(String.Join(" ", names) == "eq:кинетика eq:баланс eq:длина eq:ширина", "Unexpected tags " + String.Join(" ", names));
            var links = doc.Fields.Cast<Word.Field>().Where(f => f.Type == Word.WdFieldType.wdFieldRef);
            Check(String.Join(" ", links.Select(f => f.Result.Text)) == "[1] [2]", "REF after reformat");
            using (var picker = new ReferencePicker((Word.Application)application))
            {
                var list = picker.Controls.OfType<ListView>().Single();
                var handle = list.Handle;
                picker.LoadRows(null);
                var click = typeof(ListView).GetMethod("OnColumnClick",
                    System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
                Action<int> sort = column => click.Invoke(list, new object[] { new ColumnClickEventArgs(column) });
                Check(list.Items[0].Text == "eq:кинетика", "Initial number order");
                var first = list.Items[0];
                var second = list.Items[1];
                first.SubItems[1].Text = "(1.10)";
                second.SubItems[1].Text = "(1.2)";
                first.SubItems[2].Text = "10";
                second.SubItems[2].Text = "2";
                foreach (var column in new[] { 1, 0, 2 })
                {
                    sort(column);
                    Check((first.Index < second.Index) == (column == 1), "Wrong order for column " + column);
                    sort(column);
                    Check((first.Index > second.Index) == (column == 1), "Wrong reverse order for column " + column);
                    Check(first.Selected, "Lost selection on sort");
                }
            }
            Console.WriteLine("PASS: picker column sorting and selection.");
            Console.WriteLine("PASS: tags at insertion, left/right, F9, links after reformat.");
        }

        public static void DeleteEquation(object application)
        {
            var doc = ((Word.Application)application).ActiveDocument;
            var target = Fields.List(doc).Last();
            Fields.Reference(End(doc), target);
            var link = doc.Fields[doc.Fields.Count];
            Check(link.Result.Text == "(2)", "Initial REF to OLE");
            doc.InlineShapes[1].Range.Paragraphs.First.Range.Delete();
            Fields.Update(doc);
            Check(link.Result.Text == "(1)", "REF after deleting preceding display: " + link.Result.Text);
            doc.InlineShapes[1].Delete();
            Fields.Update(doc);
            ExpectMissing(link);
        }
    }
}
