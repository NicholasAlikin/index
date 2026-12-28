using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace IndexWord
{
    internal sealed class BreakSpec
    {
        // Chapter and Section use -1 for no change and 0 for the next value.
        // Start is the first equation number, or 0 to continue numbering.
        public int Chapter, Section, Start;
    }

    internal static class Dialogs
    {
        // Lay out the whole form in 96-dpi units before scaling it once in Word.
        private sealed class Prompt : Form
        {
            internal readonly Button Ok = new Button { DialogResult = DialogResult.OK };

            internal Prompt(string title, int height)
            {
                SuspendLayout();
                Text = title + " — index";
                Font = SystemFonts.MessageBoxFont;
                FormBorderStyle = FormBorderStyle.FixedDialog;
                StartPosition = FormStartPosition.CenterParent;
                ShowInTaskbar = ShowIcon = MaximizeBox = MinimizeBox = false;
                ClientSize = new Size(480, height);
            }

            internal T Place<T>(T control, int x, int y, int width, int height = 24) where T : Control
            {
                control.SetBounds(x, y, width, height);
                Controls.Add(control);
                return control;
            }

            internal Label Caption(string text, int y, int height = 23)
            {
                return Place(new Label { Text = text, UseMnemonic = false }, 16, y, 448, height);
            }

            internal ComboBox Choose(string title, int y, int width, params string[] choices)
            {
                Place(new Label { Text = title }, 16, y + 3, 92);
                ComboBox box = Place(new ComboBox {
                    AccessibleName = title, DropDownStyle = ComboBoxStyle.DropDownList
                }, 110, y, width);
                box.Items.AddRange(choices);
                return box;
            }

            internal bool Confirm(IWin32Window owner, string action)
            {
                int y = ClientSize.Height - 42;
                Ok.Text = action;
                AcceptButton = Place(Ok, 274, y, 90, 27);
                CancelButton = Place(new Button { Text = "Отмена", DialogResult = DialogResult.Cancel },
                                     374, y, 90, 27);
                AutoScaleDimensions = new SizeF(96, 96);
                AutoScaleMode = AutoScaleMode.Dpi;
                ResumeLayout(false);
                PerformLayout();
                return ShowDialog(owner) == DialogResult.OK;
            }
        }

        private static readonly Regex Heading = new Regex(@"\{(?:h[1-9]|style:[^{}]+)\}");
        private static readonly Regex Marker = new Regex(@"\{[cs](?::[IiAa])?\}");

        private static string Sample(string pattern)
        {
            string[] roman = { "II", "III", "IV" };
            for (int i = 0; i < 3; ++i)
            {
                string key = "{" + "csn"[i];
                pattern = pattern.Replace(key + "}", (i + 2).ToString())
                    .Replace(key + ":I}", roman[i]).Replace(key + ":i}", roman[i].ToLowerInvariant())
                    .Replace(key + ":A}", "BCD"[i].ToString()).Replace(key + ":a}", "bcd"[i].ToString());
            }
            return Heading.Replace(pattern, m => m.Value[1] == 'h'
                ? "2.3.1.1.1.1.1.1.1".Substring(0, 2 * (m.Value[2] - '0') - 1) : "2");
        }

        // Remove a delimiter only when it separates two fields. Keep brackets,
        // custom prefixes and the user's choice of separator next to {n}.
        private static string RemovePart(string pattern, Match part)
        {
            const string separators = ".-–—,:/ \u00a0";
            int start = part.Index, end = start + part.Length;
            int before = start, after = end;
            while (before > 0 && separators.IndexOf(pattern[before - 1]) >= 0) --before;
            while (after < pattern.Length && separators.IndexOf(pattern[after]) >= 0) ++after;
            if (before > 0 && pattern[before - 1] == '}') start = before;
            else if (after < pattern.Length && pattern[after] == '{') end = after;
            return pattern.Remove(start, end - start);
        }

        private static string WithHeading(string pattern, string token)
        {
            Match previous = Heading.Match(pattern);
            if (previous.Success && token.Length == 0) return RemovePart(pattern, previous);
            if (token.Length == 0) return pattern;
            if (!previous.Success)
            {
                MatchCollection markers = Marker.Matches(pattern);
                for (int i = markers.Count - 1; i > 0; --i) pattern = RemovePart(pattern, markers[i]);
                if (markers.Count > 0) previous = markers[0];
            }
            if (previous.Success) return pattern.Remove(previous.Index, previous.Length).Insert(previous.Index, token);
            int number = pattern.IndexOf("{n", StringComparison.Ordinal);
            return number >= 0 ? pattern.Insert(number, token + ".") : pattern + token + ".{n}";
        }

        internal static string Format(IWin32Window owner, string pattern, bool hasSelection, string[] styles, out int scope)
        {
            using (var form = new Prompt("Формат номеров формул", 375))
            {
                var presets = new[] {
                    new { Name = "Номер формулы", Pattern = "({n})" },
                    new { Name = "Без скобок", Pattern = "{n}" },
                    new { Name = "Глава index", Pattern = "({c}.{n})" },
                    new { Name = "Раздел index", Pattern = "({s}.{n})" },
                    new { Name = "Глава и раздел index", Pattern = "({c}.{s}.{n})" },
                    new { Name = "Глава римскими цифрами", Pattern = "({c:I}.{n})" },
                    new { Name = "Заголовок 1", Pattern = "({h1}.{n})" },
                    new { Name = "Заголовок 2", Pattern = "({h2}.{n})" },
                    new { Name = "Заголовок 3", Pattern = "({h3}.{n})" },
                    new { Name = "Приложение", Pattern = "(А.{n})" }
                };
                ComboBox preset = form.Choose("Вид номера", 16, 354);
                foreach (var item in presets) preset.Items.Add(item.Name + "     " + Sample(item.Pattern));
                preset.Items.Add("Свой формат");
                ComboBox heading = form.Choose("Заголовок", 51, 354, "Без привязки");
                var tokens = new List<string> { "" };
                for (int level = 1; level <= 9; ++level)
                {
                    heading.Items.Add("Заголовок " + level);
                    tokens.Add("{h" + level + "}");
                }
                foreach (string style in styles)
                {
                    heading.Items.Add(style);
                    tokens.Add("{style:" + style + "}");
                }
                form.Place(new Label { Text = "Шаблон" }, 16, 89, 92);
                var edit = form.Place(new TextBox { AccessibleName = "Шаблон", Text = pattern }, 110, 86, 354);
                form.Caption("{n} — номер формулы, {c} — глава, {s} — раздел по меткам index.", 119);
                form.Caption("Для римских цифр добавьте :I или :i, для букв — :A или :a.", 140);
                form.Caption("Для привязки к Word выберите уровень заголовка или стиль.", 161);
                form.Place(new Label { Text = "Пример" }, 16, 195, 92);
                var preview = form.Place(new TextBox {
                    AccessibleName = "Пример", ReadOnly = true, TabStop = false
                }, 110, 192, 354);
                Label note = form.Caption("", 225, 38);
                ComboBox target = form.Choose("Применить", 280, 354, "Только к новым номерам",
                                             "Ко всем номерам index и к новым");
                if (hasSelection) target.Items.Add("Только к выделенным номерам index");
                target.SelectedIndex = 1;

                int knownStyles = tokens.Count;
                bool syncing = false;
                Action refresh = delegate {
                    string value = edit.Text;
                    syncing = true;
                    int match = Array.FindIndex(presets, p => p.Pattern == value);
                    preset.SelectedIndex = match < 0 ? presets.Length : match;
                    string token = Heading.Match(value).Value;
                    if (tokens.Count > knownStyles && tokens[knownStyles] != token)
                    {
                        tokens.RemoveAt(knownStyles);
                        heading.Items.RemoveAt(knownStyles);
                    }
                    if (!tokens.Contains(token))
                    {
                        tokens.Add(token);
                        heading.Items.Add(token.Substring(7, token.Length - 8) + " (нет в списке)");
                    }
                    heading.SelectedIndex = tokens.IndexOf(token);
                    syncing = false;
                    bool valid = Numbers.Valid(value);
                    form.Ok.Enabled = valid;
                    preview.Text = valid ? Sample(value) : "";
                    note.ForeColor = valid ? SystemColors.ControlText : Color.Firebrick;
                    if (!valid)
                    {
                        note.Text = value.Length > 100 || value.Contains("\"") || value.Contains("\\")
                            ? "Шаблон допускает до 100 знаков без \" и \\."
                            : "Укажите {n} один раз. Добавьте главу и раздел либо один заголовок. Не повторяйте поля.";
                    }
                    else if (value.Contains("{h"))
                        note.Text = "Используйте пронумерованные заголовки Word. Под каждым новым заголовком этого уровня отсчёт начнётся с 1.";
                    else if (value.Contains("{style:"))
                        note.Text = "Дайте каждому заголовку этого стиля уникальный номер. При совпадении номеров Word продолжит ту же серию.";
                    else if (Marker.IsMatch(value))
                        note.Text = "Отметьте начало главы или раздела в меню «Главы и разделы».";
                    else
                        note.Text = "Чтобы получить (Б.4), введите (Б.{n}). При смене приложения задайте начало отсчёта в меню «Главы и разделы».";
                };
                preset.SelectedIndexChanged += delegate {
                    if (syncing) return;
                    int index = preset.SelectedIndex;
                    if (index >= 0 && index < presets.Length) edit.Text = presets[index].Pattern;
                    else edit.Focus();
                };
                heading.SelectedIndexChanged += delegate {
                    if (!syncing && heading.SelectedIndex >= 0)
                        edit.Text = WithHeading(edit.Text, tokens[heading.SelectedIndex]);
                };
                edit.TextChanged += delegate { refresh(); };
                refresh();
                bool accepted = form.Confirm(owner, "Применить");
                scope = target.SelectedIndex;
                return accepted ? edit.Text : null;
            }
        }

        private static Func<int> Counter(Prompt form, string name, int y, int value, params string[] modes)
        {
            ComboBox mode = form.Choose(name, y, 238, modes);
            var number = form.Place(new NumericUpDown {
                AccessibleName = name + " — номер", Minimum = 1, Maximum = 999999,
                Value = Math.Max(1, value)
            }, 360, y, 104);
            int zero = modes.Length - 2;
            mode.SelectedIndex = zero + Math.Min(value, 1);
            number.Enabled = value > 0;
            mode.SelectedIndexChanged += delegate { number.Enabled = mode.SelectedIndex == modes.Length - 1; };
            return () => mode.SelectedIndex > zero ? (int)number.Value : mode.SelectedIndex - zero;
        }

        internal static BreakSpec Break(IWin32Window owner, BreakSpec current)
        {
            bool insert = current == null;
            using (var form = new Prompt(insert ? "Начало главы или раздела" : "Изменение начала главы или раздела", 223))
            {
                var spec = current ?? new BreakSpec { Chapter = 0, Section = 1, Start = 1 };
                var chapter = Counter(form, "Глава", 16, spec.Chapter, "Текущая", "Следующая", "Задать номер");
                var section = Counter(form, "Раздел", 52, spec.Section, "Текущий", "Следующий", "Задать номер");
                var start = Counter(form, "Формулы", 88, spec.Start, "Продолжить нумерацию", "Начать с номера");
                form.Caption("В новой главе разделы обычно нумеруют с 1. Для смены только номера формулы оставьте текущие главу и раздел.", 127, 42);
                form.FormClosing += delegate(object sender, FormClosingEventArgs e) {
                    if (form.DialogResult == DialogResult.OK && chapter() < 0 && section() < 0 && start() == 0)
                    {
                        e.Cancel = true;
                        MessageBox.Show(form, "Выберите новую главу, раздел или первый номер формулы.",
                                        "Нумерация формул", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                };
                return form.Confirm(owner, insert ? "Вставить" : "Изменить")
                    ? new BreakSpec { Chapter = chapter(), Section = section(), Start = start() } : null;
            }
        }

        internal static int Reference(IWin32Window owner, string[] items)
        {
            using (var form = new Prompt("Ссылка на формулу", 349))
            {
                form.Caption("Поиск по номерам и тексту", 15);
                var search = form.Place(new TextBox { AccessibleName = "Поиск" }, 16, 36, 448);
                var list = form.Place(new ListBox {
                    AccessibleName = "Номера формул", IntegralHeight = false, HorizontalScrollbar = true
                }, 16, 70, 448, 207);
                Label count = form.Caption("", 282);
                // Identical displayed numbers can point to distinct fields.
                var indices = new List<int>();
                Action filter = delegate {
                    string query = search.Text.Trim();
                    list.BeginUpdate();
                    indices.Clear();
                    list.Items.Clear();
                    for (int i = 0; i < items.Length; ++i)
                    {
                        if (items[i].IndexOf(query, StringComparison.CurrentCultureIgnoreCase) < 0) continue;
                        list.Items.Add(items[i]);
                        indices.Add(i);
                    }
                    list.EndUpdate();
                    count.Text = "Найдено " + indices.Count + " из " + items.Length;
                    if (indices.Count > 0) list.SelectedIndex = 0;
                    form.Ok.Enabled = indices.Count > 0;
                };
                search.TextChanged += delegate { filter(); };
                list.MouseDoubleClick += delegate(object sender, MouseEventArgs e) {
                    if (list.IndexFromPoint(e.Location) >= 0) form.Ok.PerformClick();
                };
                filter();
                return form.Confirm(owner, "Вставить") && list.SelectedIndex >= 0 ? indices[list.SelectedIndex] : -1;
            }
        }
    }
}
