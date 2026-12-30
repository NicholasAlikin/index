using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    internal static partial class Dialogs
    {
        static NumberDialog format;
        internal static Word.Document FormatDocument { get { return format == null ? null : format.Document; } }

        internal static void CloseFormat()
        {
            if (format == null) return;
            // Word is switching documents or shutting down.
            format.FormClosing -= ReturnToOwner;
            format.Close();
        }

        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr hwnd, int command);
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hwnd);

        static void ReturnToOwner(object sender, FormClosingEventArgs e)
        {
            if (e.Cancel || e.CloseReason != CloseReason.UserClosing) return;
            var dialog = (Form)sender;
            if (GetForegroundWindow() != dialog.Handle) return;
            // Transfer activation before Windows chooses the next window in Z order.
            const int GW_OWNER = 4;
            IntPtr owner = GetWindow(dialog.Handle, GW_OWNER);
            if (IsWindowVisible(owner) && !IsIconic(owner)) SetForegroundWindow(owner);
        }

        internal static void Format(IWin32Window owner, Word.Range range)
        {
            if (format != null) { format.Activate(); return; }
            var doc = range.Document;
            var rows = Numbers.Boundaries(doc, true);
            var row = rows[Numbers.Current(rows, range.Start)];
            format = new NumberDialog(doc, Commands.Styles(doc), row);
            format.FormClosing += ReturnToOwner;
            format.FormClosed += delegate { format = null; };
            try { format.Show(owner); }
            catch { format.Dispose(); format = null; throw; }
        }

        sealed class NumberDialog : Prompt
        {
            [DllImport("user32.dll")]
            static extern IntPtr SendMessage(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam);

            readonly Word.Document doc;
            readonly Dictionary<string,string> samples = new Dictionary<string,string>();
            readonly List<string> headings = new List<string>();
            readonly RadioButton simple, advanced;
            readonly CheckBox chapter, section, number, heading, restart;
            readonly ComboBox chapters, sections, numbers, styles, brackets;
            readonly TextBox separator;
            readonly Label example, note;
            readonly RadioButton all;
            readonly Func<int> chapterValue, sectionValue, startValue;
            readonly Numbers.BoundaryInfo context;
            Form table;
            internal Word.Document Document { get { return doc; } }
            internal readonly TextBox Template;
            bool loading;
            const string LeftMarks = " ([{<«|";
            const string RightMarks = " )]}>»|";
            static readonly string[] Suffix = { "", ":I", ":i", ":A", ":a" };

            CheckBox Check(string text, int y)
            {
                return Place(new CheckBox { Text = text }, 24, y, 122);
            }

            ComboBox Sequence(string name, int y)
            {
                var box = Place(new ComboBox { AccessibleName = name, DropDownStyle = ComboBoxStyle.DropDownList },
                                152, y, 142);
                box.Items.AddRange(new[] { "1, 2, 3, …", "I, II, III, …", "i, ii, iii, …", "A, B, C, …", "a, b, c, …" });
                box.SelectedIndex = 0;
                return box;
            }

            internal NumberDialog(Word.Document document, string[] names, Numbers.BoundaryInfo row)
                : base("Формат номеров формул", 507)
            {
                doc = document;
                context = row;
                string pattern = row.Pattern;
                ClientSize = new Size(596, 507);
                simple = Place(new RadioButton { Text = "Простой формат" }, 16, 11, 184);

                chapter = Check("Глава", 48);
                chapters = Sequence("Нумерация глав", 48);
                section = Check("Параграф", 80);
                sections = Sequence("Нумерация параграфов", 80);
                chapterValue = Counter(chapters, "Глава", 48, row.Spec.Chapter, "Текущая", "Следующая", "Задать номер");
                sectionValue = Counter(sections, "Параграф", 80, row.Spec.Section, "Текущий", "Следующий", "Задать номер");
                heading = Check("Заголовок", 112);
                styles = Place(new ComboBox { AccessibleName = "Стиль заголовка",
                    DropDownStyle = ComboBoxStyle.DropDownList }, 152, 112, 428);
                for (int i = 1; i <= 9; i++)
                {
                    string name = Numbers.HeadingName(doc, "h" + i);
                    styles.Items.Add(Char.ToUpper(name[0]) + name.Substring(1));
                    headings.Add("h" + i);
                }
                foreach (string name in names)
                {
                    styles.Items.Add(name);
                    headings.Add("style:" + name);
                }
                styles.SelectedIndex = 0;
                restart = Place(new CheckBox { Text = "Начинать с 1 под каждым заголовком", Checked = true },
                                152, 140, 320);
                number = Check("Номер", 173);
                numbers = Sequence("Нумерация формул", 173);
                startValue = Counter(numbers, "Номер", 173, row.Spec.Start, "Начать с номера", "Продолжить");
                Place(new Label { Text = "Обрамление" }, 24, 212, 120);
                brackets = Place(new ComboBox { AccessibleName = "Обрамление",
                    DropDownStyle = ComboBoxStyle.DropDownList }, 152, 209, 428);
                brackets.Items.Add("Без скобок");
                for (int i = 1; i < LeftMarks.Length; ++i)
                    brackets.Items.Add(LeftMarks[i] + "   " + RightMarks[i]);
                brackets.SelectedIndex = 0;
                Place(new Label { Text = "Разделитель" }, 24, 244, 120);
                separator = Place(new TextBox { AccessibleName = "Разделитель", MaxLength = 50, Text = "." }, 152, 241, 428);
                separator.HandleCreated += delegate {
                    // EM_SETMARGINS, EC_LEFTMARGIN. The margin is never part of Text.
                    SendMessage(separator.Handle, 0xD3, (IntPtr)1, (IntPtr)Math.Max(5, separator.Font.Height / 2));
                };
                advanced = Place(new RadioButton { Text = "Свой шаблон" }, 16, 282, 134);
                Template = Place(new TextBox { AccessibleName = "Шаблон", Text = pattern, MaxLength = 512 }, 152, 283, 428);
                Place(new Label { Text = "Пример" }, 16, 320, 122);
                example = Place(new Label { AccessibleName = "Пример", UseMnemonic = false,
                    AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft }, 152, 315, 428);
                note = Place(new Label { UseMnemonic = false }, 16, 350, 564, 48);
                Place(new Label { Text = "Область применения" }, 16, 415, 162);
                var scope = Place(new Panel(), 182, 410, 398, 30);
                all = new RadioButton { Text = "Весь документ", Width = 165 };
                scope.Controls.Add(all);
                scope.Controls.Add(new RadioButton { Text = "Текущий раздел", Left = 175, Width = 200, Checked = true });
                var list = Place(new Button { Text = "Разделы нумерации документа" }, 16, 465, 270, 27);
                list.Click += delegate {
                    try
                    {
                        if (table != null && !table.IsDisposed) { table.Activate(); return; }
                        table = MarkerTable(doc);
                        table.Show(this);
                    }
                    catch (Exception ex) { MessageBox.Show(this, ex.Message, Text); }
                };
                Ok.Text = "Применить";
                AcceptButton = Place(Ok, 370, 465, 100, 27);
                Ok.Click += delegate { Apply(); };
                var cancel = Place(new Button { Text = "Отмена" }, 480, 465, 100, 27);
                cancel.Click += delegate { Close(); };
                CancelButton = cancel;
                AutoScaleDimensions = new SizeF(96, 96);
                AutoScaleMode = AutoScaleMode.Dpi;
                ResumeLayout(true);

                bool standard = LoadPattern(pattern) && !row.Custom;
                simple.Checked = standard;
                advanced.Checked = !standard;
                simple.CheckedChanged += delegate {
                    if (loading) return;
                    if (simple.Checked) LoadPattern(Template.Text);
                    RefreshFormat();
                };
                foreach (var check in new[] { chapter, section, heading })
                    check.CheckedChanged += PrefixChanged;
                foreach (var check in new[] { number, restart })
                    check.CheckedChanged += delegate { RefreshFormat(); };
                foreach (var box in new[] { chapters, sections, numbers, styles, brackets })
                    box.SelectedIndexChanged += delegate { RefreshFormat(); };
                separator.TextChanged += delegate { RefreshFormat(); };
                Template.TextChanged += delegate { if (!simple.Checked) Preview(); };
                RefreshFormat();
            }

            void PrefixChanged(object sender, EventArgs args)
            {
                if (loading) return;
                loading = true;
                try
                {
                    if (((CheckBox)sender).Checked)
                    {
                        if (sender == heading) chapter.Checked = section.Checked = false;
                        else heading.Checked = false;
                    }
                    simple.Checked = true;
                }
                finally { loading = false; }
                RefreshFormat();
            }

            Func<int> Counter(ComboBox sequence, string name, int y, int value, params string[] choices)
            {
                bool formula = choices.Length == 2;
                var mode = Place(new ComboBox { AccessibleName = name + " — отсчёт",
                    DropDownStyle = ComboBoxStyle.DropDownList }, 304, y, 172);
                mode.Items.AddRange(choices);
                mode.SelectedIndex = formula ? (value > 0 ? 0 : 1) : Math.Min(value + 1, 2);
                var input = Place(new NumericUpDown { AccessibleName = name + " — номер",
                    Minimum = 1, Maximum = 999999, Value = Math.Max(1, value), Enabled = value > 0 }, 486, y, 94);
                Func<bool> explicitValue = () => mode.SelectedIndex == (formula ? 0 : 2);
                Action sync = delegate {
                    mode.Enabled = sequence.Enabled;
                    input.Enabled = mode.Enabled && explicitValue();
                };
                sequence.EnabledChanged += delegate { sync(); };
                mode.SelectedIndexChanged += delegate { sync(); Preview(); };
                input.ValueChanged += delegate { Preview(); };
                sync();
                return () => explicitValue() ? (int)input.Value : formula ? 0 : mode.SelectedIndex - 1;
            }

            [DllImport("user32.dll")]
            static extern bool ShowWindow(IntPtr hwnd, int command);

            void Apply()
            {
                try
                {
                    var app = doc.Application;
                    var point = app.Selection.Range;
                    if (point.Document != doc || point.StoryType != Word.WdStoryType.wdMainTextStory)
                        throw new InvalidOperationException("Установите курсор в основном тексте документа.");
                    var frame = (IntPtr)app.ActiveWindow.Hwnd;
                    bool returnToWord = IsWindowVisible(frame) && !IsIconic(frame);
                    var undo = app.UndoRecord;
                    undo.StartCustomRecord("index — формат номеров формул");
                    try
                    {
                        Numbers.ApplyRule(point, Template.Text, advanced.Checked, new BreakSpec {
                            Chapter = chapterValue(), Section = sectionValue(), Start = startValue()
                        }, all.Checked);
                    }
                    finally { undo.EndCustomRecord(); }
                    if (returnToWord && GetForegroundWindow() == Handle && IsIconic(frame))
                        ShowWindow(frame, 9); // SW_RESTORE
                    Close();
                }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, Text); }
            }

            static string Sample(int value, int mode)
            {
                if (mode == 0) return value.ToString();
                if (mode >= 3)
                    return new string((char)((mode == 3 ? 'A' : 'a') + (value - 1) % 26), (value - 1) / 26 + 1);
                int[] weights = { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };
                string[] digits = { "M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I" };
                string roman = "";
                for (int i = 0; i < weights.Length; ++i)
                    while (value >= weights[i]) { roman += digits[i]; value -= weights[i]; }
                return mode == 1 ? roman : roman.ToLowerInvariant();
            }

            static string Literal(string value)
            {
                return Regex.Replace(value, @"\\([{}""\\◊])", "$1");
            }

            // Only choose simple mode when the generated template is lossless.
            bool LoadPattern(string pattern)
            {
                loading = true;
                try
                {
                    chapter.Checked = section.Checked = number.Checked = heading.Checked = false;
                    int last = -1;
                    foreach (Match m in Numbers.Token.Matches(pattern))
                    {
                        string key = m.Groups[1].Value;
                        if (key.Length == 0) continue;
                        if (last >= 0) separator.Text = Literal(pattern.Substring(last, m.Index - last));
                        last = m.Index + m.Length;
                        int mode = Array.IndexOf(Suffix, key.Substring(1));
                        if (mode >= 0)
                        {
                            CheckBox check = key[0] == 'c' ? chapter : key[0] == 's' ? section : number;
                            ComboBox box = key[0] == 'c' ? chapters : key[0] == 's' ? sections : numbers;
                            check.Checked = true;
                            box.SelectedIndex = mode;
                        }
                        else
                        {
                            heading.Checked = true;
                            restart.Checked = !key.StartsWith("ref:", StringComparison.Ordinal);
                            string name = Numbers.HeadingName(doc, key);
                            int index = styles.FindStringExact(name);
                            if (index < 0)
                            {
                                index = styles.Items.Add(name);
                                headings.Add("style:" + name);
                            }
                            styles.SelectedIndex = index;
                        }
                    }
                    string plain = Literal(pattern);
                    int pair = plain.Length < 2 ? 0 : LeftMarks.IndexOf(plain[0]);
                    brackets.SelectedIndex = pair > 0 && plain[plain.Length - 1] == RightMarks[pair] ? pair : 0;
                    return last >= 0 && separator.Text.Length <= 50 && Compose() == pattern;
                }
                finally { loading = false; }
            }

            string Compose()
            {
                var parts = new List<string>();
                if (chapter.Checked) parts.Add("{c" + Suffix[chapters.SelectedIndex] + "}");
                if (section.Checked) parts.Add("{s" + Suffix[sections.SelectedIndex] + "}");
                if (heading.Checked)
                    parts.Add("{" + (restart.Checked ? headings[styles.SelectedIndex] : "ref:" + styles.Text) + "}");
                if (number.Checked) parts.Add("{n" + Suffix[numbers.SelectedIndex] + "}");
                string value = String.Join(Numbers.Escape(separator.Text), parts);
                int pair = brackets.SelectedIndex;
                return pair == 0 ? value : Numbers.Escape(LeftMarks[pair].ToString()) + value + Numbers.Escape(RightMarks[pair].ToString());
            }

            void RefreshFormat()
            {
                if (loading) return;
                bool edit = simple.Checked;
                number.Enabled = brackets.Enabled = separator.Enabled = edit;
                chapters.Enabled = edit && chapter.Checked;
                sections.Enabled = edit && section.Checked;
                styles.Enabled = restart.Enabled = edit && heading.Checked;
                numbers.Enabled = edit && number.Checked;
                Template.ReadOnly = edit;
                if (edit) Template.Text = Compose();
                Preview();
            }

            void Preview()
            {
                bool missing = false;
                string value = Template.Text;
                Ok.Enabled = Numbers.Valid(value) && (!simple.Checked || separator.Text.Length <= 50);
                example.Text = !Ok.Enabled ? "" : Numbers.Token.Replace(value, delegate(Match m) {
                    string key = m.Groups[1].Value;
                    if (key.Length == 0) return m.Groups[2].Value;
                    int mode = Array.IndexOf(Suffix, key.Substring(1));
                    if (mode >= 0)
                    {
                        int n = key[0] == 'c' ? Numbers.Advance(context.PreviousChapter, chapterValue()) :
                            key[0] == 's' ? Numbers.Advance(context.PreviousSection, sectionValue()) :
                            startValue() > 0 ? startValue() : context.PreviousNumber + 1;
                        return Sample(n, mode);
                    }
                    string sample;
                    if (!samples.TryGetValue(key, out sample))
                        samples[key] = sample = Numbers.FirstHeading(doc, Numbers.HeadingName(doc, key));
                    missing = sample.Length == 0;
                    return missing ? "…" : sample;
                });
                note.ForeColor = !Ok.Enabled || missing ? Color.Firebrick : SystemColors.GrayText;
                note.Text = !Ok.Enabled ? "Выберите хотя бы одну часть номера. Не повторяйте поля и не смешивайте заголовок с главой или параграфом."
                    : missing ? "В документе не найден пронумерованный заголовок этого стиля."
                    : !simple.Checked ? "{c} — глава, {s} — параграф, {n} — номер, {h1} — заголовок. Для цифр и букв используйте :I, :i, :A или :a."
                    : heading.Checked && !restart.Checked ? "Заголовок меняет только префикс. Отсчёт задают разделы нумерации."
                    : "Выберите главу и параграф или используйте номер заголовка Word.";
            }
        }

        internal static Form MarkerTable(Word.Document doc)
        {
            var form = new Form { Text = "Разделы нумерации документа — index", ShowIcon = false, ShowInTaskbar = false,
                StartPosition = FormStartPosition.CenterParent, Font = SystemFonts.MessageBoxFont };
            form.FormClosing += ReturnToOwner;
            form.SuspendLayout();
            form.ClientSize = new Size(460, 290);
            var view = new ListView { View = View.Details, FullRowSelect = true, GridLines = true,
                HeaderStyle = ColumnHeaderStyle.Nonclickable, Dock = DockStyle.Fill, MultiSelect = false };
            string[] titles = { "Раздел", "Страница", "Глава", "Параграф", "Заголовок", "Шаблон", "Первая формула" };
            foreach (string title in titles) view.Columns.Add(title);
            foreach (var marker in Numbers.Boundaries(doc, true))
            {
                var point = marker.Field == null ? doc.Range(0, 0) : marker.Field.Result;
                object page = point.get_Information(Word.WdInformation.wdActiveEndAdjustedPageNumber);
                view.Items.Add(new ListViewItem(new[] { (view.Items.Count + 1).ToString(), page.ToString(),
                    marker.Chapter.ToString(), marker.Section.ToString(), marker.Heading, marker.Pattern, marker.Example }));
            }
            form.Controls.Add(view);
            var close = new Button { Text = "Закрыть", DialogResult = DialogResult.Cancel,
                Bounds = new Rectangle(354, 10, 90, 27), Anchor = AnchorStyles.Right | AnchorStyles.Top };
            var footer = new Panel { Dock = DockStyle.Bottom, Size = new Size(460, 48) };
            close.Click += delegate { form.Close(); };
            footer.Controls.Add(close);
            form.Controls.Add(footer);
            form.CancelButton = close;
            form.AutoScaleDimensions = new SizeF(96, 96);
            form.AutoScaleMode = AutoScaleMode.Dpi;
            form.ResumeLayout(true);
            form.Load += delegate {
                int width = 0;
                foreach (ColumnHeader column in view.Columns)
                {
                    // AutoResize(HeaderSize) stretches the last column to fill the window.
                    column.Width = TextRenderer.MeasureText(column.Text, view.Font).Width + view.Font.Height;
                    if (column.Index == 5) column.Width = view.Font.Height * 12;
                    width += column.Width;
                }
                form.ClientSize = new Size(width + view.Width - view.ClientSize.Width, form.ClientSize.Height);
                // Preserve manual proportions without accumulating rounding errors during a drag.
                var weights = new int[view.Columns.Count];
                int total = 0;
                bool fitting = false;
                Action remember = delegate {
                    if (fitting) return;
                    total = 0;
                    foreach (ColumnHeader column in view.Columns)
                    {
                        total += column.Width;
                        weights[column.Index] = total;
                    }
                };
                remember();
                view.ColumnWidthChanged += delegate { remember(); };
                view.SizeChanged += delegate {
                    if (fitting || total == 0 || view.ClientSize.Width <= 0) return;
                    fitting = true;
                    view.BeginUpdate();
                    try
                    {
                        int available = view.ClientSize.Width, left = 0;
                        for (int i = 0; i < weights.Length; ++i)
                        {
                            int edge = (int)Math.Round((double)weights[i] * available / total);
                            view.Columns[i].Width = edge - left;
                            left = edge;
                        }
                    }
                    finally { view.EndUpdate(); fitting = false; }
                };
            };
            return form;
        }
    }
}
