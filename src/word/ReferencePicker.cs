using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    // Keep a live, collapsed Range. Word moves it with edits before the
    // insertion point. No placeholder can leak into a saved or printed DOCX.
    internal sealed class ReferencePicker : Form
    {
        readonly Word.Application app;
        readonly Word.Range point;
        readonly Action<bool> setMode;
        readonly RadioButton numbers = new RadioButton { Text = "Номера", Appearance = Appearance.Button };
        readonly RadioButton tags = new RadioButton { Text = "Теги", Appearance = Appearance.Button };
        readonly TextBox search = new TextBox();
        readonly ListView list = new ListView { View = View.Details, MultiSelect = false, FullRowSelect = true,
            HideSelection = false, HeaderStyle = ColumnHeaderStyle.Nonclickable, AccessibleName = "Формулы" };
        readonly Label count = new Label();
        readonly Button edit = new Button { Text = "Задать тег…" };
        readonly Button insert = new Button { Text = "Вставить" };
        readonly Button compact = new Button { Text = "Скрыть список" };
        readonly List<ListViewItem> rows = new List<ListViewItem>();
        int expandedHeight;
        bool changing, finishing;

        internal Word.Document Document { get; private set; }

        internal ReferencePicker(Word.Application application, Action<bool> switchMode, Action<Word.Field> editTag)
        {
            app = application;
            point = app.Selection.Range.Duplicate;
            if (point.StoryType != Word.WdStoryType.wdMainTextStory)
                throw new InvalidOperationException("Установите курсор в основном тексте документа.");
            point.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            Document = point.Document;
            setMode = switchMode;
            SuspendLayout();
            Text = "Ссылка на формулу — index";
            Font = SystemFonts.MessageBoxFont;
            ShowInTaskbar = ShowIcon = MaximizeBox = MinimizeBox = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.Manual;
            ClientSize = new Size(432, 369);
            Place(new Label { Text = "Дважды щёлкните номер в документе", AutoEllipsis = true }, 12, 14, 283, 24);
            Place(compact, 298, 8, 122, 27);
            numbers.TextAlign = tags.TextAlign = ContentAlignment.MiddleCenter;
            Place(numbers, 12, 46, 74, 27);
            Place(tags, 85, 46, 63, 27);
            Place(search, 158, 48, 262, 25);
            Place(list, 12, 84, 408, 208);
            Place(count, 12, 299, 405, 23);
            Place(edit, 12, 329, 125, 28);
            Place(insert, 220, 329, 95, 28);
            var cancel = new Button { Text = "Отмена" };
            Place(cancel, 325, 329, 95, 28);
            AcceptButton = insert;
            CancelButton = cancel;
            cancel.Click += delegate { Close(); };
            insert.Click += delegate { if (Selected != null) Complete(Selected); };
            list.ItemActivate += delegate { insert.PerformClick(); };
            list.SelectedIndexChanged += delegate { Buttons(); };
            search.TextChanged += delegate { Filter(); };
            search.KeyDown += delegate(object sender, KeyEventArgs e) {
                if (e.KeyCode == Keys.Down && list.Items.Count != 0) { list.Focus(); e.SuppressKeyPress = true; }
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; insert.PerformClick(); }
                if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; Close(); }
            };
            numbers.CheckedChanged += delegate { if (!changing && numbers.Checked) ChangeMode(false); };
            tags.CheckedChanged += delegate { if (!changing && tags.Checked) ChangeMode(true); };
            edit.Click += delegate {
                try { if (Selected != null) editTag(Selected); }
                catch (Exception ex) { Fail(ex); }
            };
            compact.Click += delegate {
                bool hide = ClientSize.Height == expandedHeight;
                ClientSize = new Size(ClientSize.Width, hide ? numbers.Top - 1 : expandedHeight);
                compact.Text = hide ? "Показать список" : "Скрыть список";
                if (hide)
                {
                    try { app.ActiveWindow.Activate(); }
                    catch (COMException) { Close(); }
                }
                else search.Focus();
            };
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            ResumeLayout(true);
        }

        void Place(Control control, int x, int y, int width, int height)
        {
            control.SetBounds(x, y, width, height);
            Controls.Add(control);
        }

        internal void Open(IWin32Window owner)
        {
            LoadRows(null);
            if (rows.Count == 0) throw new InvalidOperationException("Сначала вставьте номер формулы index.");
            // Anchor the prompt near the original caret. Leave room above or
            // below it, even on a snapped Word window on a secondary monitor.
            int x, y, w, h;
            try { app.ActiveWindow.GetPoint(out x, out y, out w, out h, point); }
            catch (COMException) { x = Cursor.Position.X; y = Cursor.Position.Y; h = 0; }
            Rectangle area = Screen.FromPoint(new Point(x, y)).WorkingArea;
            Location = new Point(Math.Max(area.Left, Math.Min(x, area.Right - Width)),
                Math.Max(area.Top, y + h + Height + 8 < area.Bottom ? y + h + 8 : y - Height - 8));
            Show(owner);
            expandedHeight = ClientSize.Height;
            search.Focus();
            app.WindowBeforeDoubleClick += DoubleClickNumber;
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            try { app.WindowBeforeDoubleClick -= DoubleClickNumber; }
            catch (COMException) { }
            base.OnFormClosed(e);
        }

        void ChangeMode(bool useTags)
        {
            try { setMode(useTags); LoadRows(null); }
            catch (Exception ex) { Fail(ex); }
        }

        internal void LoadRows(Word.Field selected)
        {
            bool useTags = Tags.Enabled(Document);
            changing = true;
            numbers.Checked = !useTags;
            tags.Checked = useTags;
            changing = false;
            edit.Visible = useTags;
            search.AccessibleName = useTags ? "Поиск по тегу" : "Поиск по номеру";
            var map = useTags ? Tags.Read(Document) : null;
            rows.Clear();
            list.Columns.Clear();
            int col = list.ClientSize.Width / 6;
            if (useTags) list.Columns.Add("Тег", 3 * col);
            list.Columns.Add("Номер", (useTags ? 2 : 5) * col);
            list.Columns.Add("Стр.", col - SystemInformation.VerticalScrollBarWidth);
            int focus = selected == null ? -1 : selected.Code.Start;
            ListViewItem current = null;
            var fields = Numbers.List(Document);
            var pages = new PageMap(app.ActiveWindow, Document, fields.Count);
            foreach (var field in fields)
            {
                Word.Range result = field.Result;
                string tag = Tags.For(field, map);
                var item = new ListViewItem(useTags ? tag : result.Text) { Tag = field };
                if (useTags) item.SubItems.Add(result.Text);
                item.SubItems.Add(pages.Read(result));
                rows.Add(item);
                if (focus >= 0 && focus == field.Code.Start) current = item;
            }
            if (search.TextLength == 0) Filter();
            else search.Clear();
            if (current != null) { current.Selected = current.Focused = true; current.EnsureVisible(); }
        }

        // Use the print layout Word already has. Asking Information for
        // every field can paginate the same page many times. Keep only the
        // start offsets during this single, ordered pass through the list.
        sealed class PageMap
        {
            readonly List<int> starts = new List<int>();
            readonly bool sections;
            int page = 1, section, offset;

            internal PageMap(Word.Window window, Word.Document document, int count)
            {
                if (count < 2) return;
                try
                {
                    if (window.View.Type != Word.WdViewType.wdPrintView) return;
                    var pages = window.ActivePane.Pages;
                    int total = pages.Count;
                    if (total < 1 || total > 4 * count) return;
                    sections = document.Sections.Count > 1;
                    starts.Add(0);
                    for (int i = 2; i <= total; ++i)
                    {
                        int start = FirstText(pages[i]);
                        if (start <= starts[starts.Count - 1]) { starts.Clear(); return; }
                        starts.Add(start);
                    }
                }
                catch (COMException) { starts.Clear(); }
            }

            static int FirstText(Word.Page page)
            {
                foreach (Word.Rectangle rect in page.Rectangles)
                {
                    if (rect.RectangleType != Word.WdRectangleType.wdTextRectangle) continue;
                    Word.Range range = rect.Range;
                    if (range != null && range.StoryType == Word.WdStoryType.wdMainTextStory)
                        return range.Start;
                }
                return -1;
            }

            internal string Read(Word.Range result)
            {
                try
                {
                    var adjusted = Word.WdInformation.wdActiveEndAdjustedPageNumber;
                    if (starts.Count == 0) return result.Information[adjusted].ToString();
                    int end = result.End;
                    while (page < starts.Count && end > starts[page]) ++page;
                    // A section may restart page numbering at any value.
                    int current = sections ? result.Sections[1].Index : 1;
                    if (section != current)
                    {
                        offset = (int)result.Information[adjusted] - page;
                        section = current;
                    }
                    return (page + offset).ToString();
                }
                catch (COMException) { return "—"; }
            }
        }

        void Filter()
        {
            string query = search.Text.Trim();
            list.BeginUpdate();
            list.Items.Clear();
            foreach (var row in rows)
                if (row.Text.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0) list.Items.Add(row);
            if (list.Items.Count != 0) list.Items[0].Focused = list.Items[0].Selected = true;
            list.EndUpdate();
            count.Text = search.AccessibleName + "   ·   Найдено " + list.Items.Count + " из " + rows.Count;
            Buttons();
        }

        Word.Field Selected
        {
            get { return list.SelectedItems.Count == 1 ? (Word.Field)list.SelectedItems[0].Tag : null; }
        }

        void Buttons()
        {
            insert.Enabled = edit.Enabled = Selected != null;
            if (edit.Enabled) edit.Text = list.SelectedItems[0].Text.Length == 0 ? "Задать тег…" : "Изменить тег…";
        }

        void DoubleClickNumber(Word.Selection selection, ref bool cancel)
        {
            if (cancel || finishing || !Enabled) return;
            try
            {
                if (selection.Document != Document) return;
                var field = Numbers.At(selection.Range);
                if (field == null) return;
                cancel = true;
                finishing = true;
                BeginInvoke(new Action(delegate { if (!IsDisposed) Complete(field); }));
            }
            catch (Exception ex) { Fail(ex); }
        }

        void Complete(Word.Field field)
        {
            try
            {
                if (app.ActiveDocument != Document) { Close(); return; }
                Word.UndoRecord undo = app.UndoRecord;
                undo.StartCustomRecord("index — ссылка на формулу");
                try { Numbers.Reference(point, field); }
                finally { undo.EndCustomRecord(); }
                Close();
            }
            catch (Exception ex) { Fail(ex); }
        }

        void Fail(Exception ex)
        {
            MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            Close();
        }
    }
}
