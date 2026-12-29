using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    // Keep a live, collapsed Range. Word moves it with edits before the
    // insertion point. No placeholder can leak into a saved or printed DOCX.
    internal sealed class ReferencePicker : Form
    {
        readonly Word.Application app;
        readonly Word.Range point;
        readonly TextBox search = new TextBox();
        readonly ListView list = new FormulaList { View = View.Details, MultiSelect = false, FullRowSelect = true,
            HideSelection = false, OwnerDraw = true, AccessibleName = "Формулы" };
        readonly Button insert = new Button { Text = "Вставить" };
        readonly Button compact = new Button { Text = "Скрыть список" };
        readonly List<ListViewItem> rows = new List<ListViewItem>();
        readonly string settings;
        Size expandedMinimum;
        Size expandedSize;
        bool collapsed;
        int sortColumn = 1;
        bool descending, finishing;

        internal Word.Document Document { get; private set; }

        // Scroll whole rows immediately, keeping partial high-resolution wheel ticks.
        sealed class FormulaList : ListView
        {
            const int WM_MOUSEWHEEL = 0x020A, LVM_SCROLL = 0x1014;
            int remainder;

            internal FormulaList() { DoubleBuffered = true; }

            protected override void WndProc(ref Message m)
            {
                if (m.Msg != WM_MOUSEWHEEL || Items.Count == 0 || (m.WParam.ToInt64() & 12) != 0)
                {
                    base.WndProc(ref m);
                    return;
                }
                var top = TopItem;
                if (top == null) return;
                int height = top.Bounds.Height;
                if (height <= 0) return;
                int lines = SystemInformation.MouseWheelScrollLines;
                int page = Math.Max(1, (ClientSize.Height - top.Bounds.Top) / height);
                if (lines < 0 || lines > page) lines = page;
                int delta = (short)(m.WParam.ToInt64() >> 16);
                remainder += delta * lines;
                int rows = remainder / SystemInformation.MouseWheelScrollDelta;
                remainder %= SystemInformation.MouseWheelScrollDelta;
                if (rows != 0)
                {
                    var scroll = Message.Create(Handle, LVM_SCROLL, IntPtr.Zero, new IntPtr(-rows * height));
                    base.WndProc(ref scroll);
                }
                m.Result = IntPtr.Zero;
            }
        }

        internal ReferencePicker(Word.Application application) : this(@"HKEY_CURRENT_USER\Software\index\Word")
        {
            app = application;
            point = app.Selection.Range.Duplicate;
            if (point.StoryType != Word.WdStoryType.wdMainTextStory)
                throw new InvalidOperationException("Установите курсор в основном тексте документа.");
            point.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            Document = point.Document;
        }

        internal ReferencePicker(string settingsKey)
        {
            settings = settingsKey;
            SuspendLayout();
            Text = "Ссылка на формулу — index";
            Font = SystemFonts.MessageBoxFont;
            ShowInTaskbar = ShowIcon = MaximizeBox = MinimizeBox = false;
            FormBorderStyle = FormBorderStyle.Sizable;
            StartPosition = FormStartPosition.Manual;
            ClientSize = new Size(432, 344);
            Place(new Label { Text = "Дважды щелкните номер в документе", AutoEllipsis = true }, 12, 14, 283, 24);
            Place(compact, 298, 8, 122, 27);
            search.AccessibleName = "Поиск по тегу";
            Place(search, 12, 48, 408, 25);
            Place(list, 12, 84, 408, 208);
            Place(insert, 220, 304, 95, 28);
            var cancel = new Button { Text = "Отмена" };
            Place(cancel, 325, 304, 95, 28);
            compact.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            search.Anchor |= AnchorStyles.Right;
            list.Anchor |= AnchorStyles.Right | AnchorStyles.Bottom;
            insert.Anchor = cancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            list.SizeChanged += delegate { FitColumns(); };
            AcceptButton = insert;
            CancelButton = cancel;
            cancel.Click += delegate { Close(); };
            insert.Click += delegate { if (Selected != null) Complete(Selected); };
            list.DrawColumnHeader += DrawHeader;
            list.DrawItem += (sender, e) => e.DrawDefault = true;
            list.DrawSubItem += (sender, e) => e.DrawDefault = true;
            list.ColumnClick += delegate(object sender, ColumnClickEventArgs e) {
                descending = sortColumn == e.Column && !descending;
                sortColumn = e.Column;
                Filter();
                list.Refresh();
            };
            // Use the event coordinates even when the first cell has no text.
            list.MouseDown += delegate(object sender, MouseEventArgs e) {
                if (e.Clicks != 2 || e.Button != MouseButtons.Left) return;
                var hit = list.HitTest(e.Location);
                if (hit.Item == null) return;
                var field = (Word.Field)hit.Item.Tag;
                bool tag = hit.SubItem == hit.Item.SubItems[0];
                BeginInvoke(new Action(delegate {
                    if (IsDisposed) return;
                    if (!tag) { Complete(field); return; }
                    try { EditCell(hit.Item); }
                    catch (Exception ex) { Fail(ex); }
                }));
            };
            list.KeyDown += delegate(object sender, KeyEventArgs e) {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; insert.PerformClick(); }
            };
            list.SelectedIndexChanged += delegate { Buttons(); };
            search.TextChanged += delegate { Filter(); };
            search.KeyDown += delegate(object sender, KeyEventArgs e) {
                if (e.KeyCode == Keys.Down && list.Items.Count != 0) { list.Focus(); e.SuppressKeyPress = true; }
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; insert.PerformClick(); }
                if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; Close(); }
            };
            compact.Click += delegate {
                ToggleList();
                FocusInput();
            };
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            ResumeLayout(true);
            MinimumSize = expandedMinimum = expandedSize = Size;
        }

        internal void ToggleList()
        {
            collapsed = !collapsed;
            compact.Text = collapsed ? "Показать список" : "Скрыть список";
            if (collapsed)
            {
                expandedSize = Size;
                search.Visible = list.Visible = insert.Visible = ((Control)CancelButton).Visible = false;
                int small = Height - ClientSize.Height + search.Top - 1;
                MinimumSize = new Size(expandedMinimum.Width, small);
                MaximumSize = MinimumSize;
                Size = MinimumSize;
            }
            else
            {
                MaximumSize = Size.Empty;
                MinimumSize = expandedMinimum;
                Size = expandedSize;
                search.Visible = list.Visible = insert.Visible = ((Control)CancelButton).Visible = true;
                Location = Clamp(Location, Screen.FromControl(this).WorkingArea);
            }
        }

        Point Clamp(Point p, Rectangle area)
        {
            return new Point(Math.Max(area.Left, Math.Min(p.X, area.Right - Width)),
                Math.Max(area.Top, Math.Min(p.Y, area.Bottom - Height)));
        }

        void FocusInput()
        {
            if (!collapsed) { search.Focus(); return; }
            try { app.ActiveWindow.Activate(); }
            catch (COMException) { Close(); }
        }

        internal void RestoreWindow(Rectangle area)
        {
            try
            {
                var saved = Registry.GetValue(settings, "ReferenceSize", null) as string;
                if (saved != null)
                {
                    var size = (Size)new SizeConverter().ConvertFromInvariantString(saved);
                    Size = new Size(Math.Min(size.Width, area.Width), Math.Min(size.Height, area.Height));
                    expandedSize = Size;
                }
            }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex); }
            try
            {
                bool hidden = Equals(Registry.GetValue(settings, "ReferenceListHidden", 0), 1);
                if (hidden != collapsed) ToggleList();
            }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex); }
        }

        protected override void OnResizeEnd(EventArgs e)
        {
            base.OnResizeEnd(e);
            SaveSize();
        }

        internal void SaveSize()
        {
            if (collapsed || Size == expandedSize) return;
            expandedSize = Size;
            try
            {
                Registry.SetValue(settings, "ReferenceSize", new SizeConverter().ConvertToInvariantString(Size));
            }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex); }
        }

        void EditCell(ListViewItem row)
        {
            if (row.ListView != list) return;
            row.EnsureVisible();
            var bounds = row.Bounds;
            var input = new TextBox { Text = row.Text, MaxLength = Tags.Limit, AccessibleName = "Тег",
                AutoSize = false, Bounds = new Rectangle(bounds.Left, bounds.Top, list.Columns[0].Width, bounds.Height) };
            bool done = false;
            Action<bool> finish = save => {
                if (done) return;
                done = true;
                string tag = input.Text.Trim();
                input.Dispose();
                if (!save || tag == row.Text) return;
                try
                {
                    if (!Tags.Valid(tag)) throw new InvalidOperationException(TagPopup.Rules);
                    Tags.Assign((Word.Field)row.Tag, tag);
                    row.Text = tag;
                    Filter();
                }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
            };
            input.PreviewKeyDown += (sender, e) => {
                if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Escape) e.IsInputKey = true;
            };
            input.KeyDown += (sender, e) => {
                if (e.KeyCode != Keys.Enter && e.KeyCode != Keys.Escape) return;
                e.SuppressKeyPress = true;
                finish(e.KeyCode == Keys.Enter);
                list.Focus();
            };
            input.LostFocus += delegate { finish(true); };
            list.Controls.Add(input);
            input.BringToFront();
            input.Focus();
            input.SelectAll();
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
            RestoreWindow(area);
            Location = Clamp(new Point(x, y + h + Height + 8 < area.Bottom ? y + h + 8 : y - Height - 8), area);
            Show(owner);
            app.WindowBeforeDoubleClick += DoubleClickNumber;
            FocusInput();
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            try { Registry.SetValue(settings, "ReferenceListHidden", collapsed ? 1 : 0); }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex); }
            try { if (app != null) app.WindowBeforeDoubleClick -= DoubleClickNumber; }
            catch (COMException) { }
            base.OnFormClosed(e);
        }

        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        static extern int StrCmpLogicalW(string left, string right);

        void DrawHeader(object sender, DrawListViewColumnHeaderEventArgs e)
        {
            e.DrawBackground();
            int gap = Math.Max(2, e.Bounds.Height / 6);
            var label = Rectangle.Inflate(e.Bounds, -gap, 0);
            label.Width = Math.Max(0, label.Width - 3 * gap);
            TextRenderer.DrawText(e.Graphics, e.Header.Text, list.Font, label, SystemColors.ControlText,
                TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
            if (e.Bounds.Width < 4 * gap) return;
            int x = e.Bounds.Right - 2 * gap, y = e.Bounds.Top + e.Bounds.Height / 2;
            bool active = e.ColumnIndex == sortColumn;
            var brush = active ? SystemBrushes.ControlText : SystemBrushes.GrayText;
            if (!active || !descending) Arrow(e.Graphics, brush, x, active ? y + gap / 2 : y - 1, -gap);
            if (!active || descending) Arrow(e.Graphics, brush, x, active ? y - gap / 2 : y + 1, gap);
        }

        static void Arrow(Graphics graphics, Brush brush, int x, int y, int delta)
        {
            graphics.FillPolygon(brush, new[] {
                new Point(x - delta, y), new Point(x + delta, y), new Point(x, y + delta) });
        }

        void FitColumns()
        {
            if (list.Columns.Count != 3 || collapsed) return;
            int width = list.Width - 2 * SystemInformation.Border3DSize.Width - SystemInformation.VerticalScrollBarWidth;
            list.Columns[0].Width = width / 2;
            list.Columns[1].Width = width / 3;
            list.Columns[2].Width = width / 6;
        }

        internal void LoadRows(Word.Field selected)
        {
            var map = Tags.Read(Document);
            rows.Clear();
            if (list.Columns.Count == 0)
            {
                list.Columns.Add("Тег");
                list.Columns.Add("Номер");
                list.Columns.Add("Стр.");
                FitColumns();
            }
            int focus = selected == null ? -1 : selected.Code.Start;
            ListViewItem current = null;
            var fields = Numbers.List(Document);
            var pages = new PageMap(app.ActiveWindow, Document, fields.Count);
            foreach (var field in fields)
            {
                Word.Range result = field.Result;
                string tag = Tags.For(field, map);
                var item = new ListViewItem(tag) { Tag = field };
                item.SubItems.Add(result.Text);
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
            var previous = list.SelectedItems.Count == 1 ? list.SelectedItems[0] : null;
            var matches = rows.Where(row => row.Text.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0);
            var comparer = Comparer<string>.Create(StrCmpLogicalW);
            Func<ListViewItem, string> key = row => row.SubItems[sortColumn].Text;
            var sorted = descending ? matches.OrderByDescending(key, comparer) : matches.OrderBy(key, comparer);
            list.BeginUpdate();
            try
            {
                list.Items.Clear();
                list.Items.AddRange(sorted.ToArray());
            }
            finally { list.EndUpdate(); }
            if (list.Items.Count != 0)
            {
                var current = previous != null && previous.ListView == list ? previous : list.Items[0];
                current.Focused = current.Selected = true;
                current.EnsureVisible();
            }
            Buttons();
        }

        Word.Field Selected
        {
            get { return list.SelectedItems.Count == 1 ? (Word.Field)list.SelectedItems[0].Tag : null; }
        }

        void Buttons()
        {
            insert.Enabled = Selected != null;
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
