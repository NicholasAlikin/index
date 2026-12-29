using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    // The form belongs to Word. On a new display it stays inactive until the
    // corresponding OLE editor closes. Manual edits activate it immediately.
    internal sealed class TagPopup : Form
    {
        const string NameKey = "index.TagPopup.68D31A42";
        static readonly int EditorClosed = RegisterWindowMessage(NameKey);
        internal const string Rules = "Начните с буквы или цифры. До 48 знаков.\nБуквы, цифры, пробел и знаки , : _ . -";
        readonly Word.Field field;
        readonly TextBox edit = new TextBox { AccessibleName = "Тег формулы", BorderStyle = BorderStyle.None };
        readonly ToolTip tip = new ToolTip { ShowAlways = true };
        readonly MessageHook messages;
        IntPtr word, hook;
        bool waiting, closing;

        internal Word.Document Document { get; private set; }
        internal event Action Saved;
        protected override bool ShowWithoutActivation { get { return waiting; } }

        internal TagPopup(Word.Field number, bool waitForEditor)
        {
            field = number;
            Document = field.Result.Document;
            waiting = waitForEditor;
            messages = OutsideClick;
            var tags = Tags.Read(Document);
            string current = Tags.For(field, tags);
            edit.Text = current.Length == 0
                ? Tags.Suggest(new HashSet<string>(tags.Values, StringComparer.OrdinalIgnoreCase)) : current;

            SuspendLayout();
            Text = "Тег формулы — index";
            Font = SystemFonts.MessageBoxFont;
            BackColor = SystemColors.Window;
            ForeColor = SystemColors.WindowText;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = ShowIcon = MaximizeBox = MinimizeBox = false;
            ClientSize = new Size(218, 60);
            var label = new Label { Text = "Тег формулы", AutoSize = true, Location = new Point(10, 7) };
            tip.SetToolTip(label, Rules + "\nEnter или F9 сохраняет тег. Esc отменяет ввод.");
            edit.AutoSize = false;
            edit.SetBounds(12, 29, 194, 18);
            Controls.Add(label);
            Controls.Add(edit);
            edit.TextChanged += delegate { tip.Hide(edit); Invalidate(); };
            edit.KeyDown += OnInput;
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            ResumeLayout(true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            ControlPaint.DrawBorder(e.Graphics, ClientRectangle, SystemColors.WindowFrame, ButtonBorderStyle.Solid);
            Color line = !Tags.Valid(edit.Text) ? Color.Firebrick :
                ContainsFocus ? SystemColors.Highlight : SystemColors.GrayText;
            int y = ClientSize.Height - edit.Left * 2 / 3;
            using (var pen = new Pen(line, Math.Max(1, edit.Left / 10)))
                e.Graphics.DrawLine(pen, edit.Left, y, edit.Right, y);
        }

        void Position()
        {
            int x, y, w, h;
            try { Document.ActiveWindow.GetPoint(out x, out y, out w, out h, field.Result); }
            catch (COMException) { x = Cursor.Position.X; y = Cursor.Position.Y; w = h = 0; }
            Rectangle area = Screen.FromPoint(new Point(x, y)).WorkingArea;
            if (x + Width > area.Right) x += w - Width;
            int gap = Math.Max(3, edit.Left / 3);
            y = y + h + gap + Height <= area.Bottom ? y + h + gap : y - gap - Height;
            Location = new Point(Math.Max(area.Left, Math.Min(x, area.Right - Width)), Math.Max(area.Top, y));
        }

        internal void Open(IWin32Window owner)
        {
            word = GetAncestor(owner.Handle, 2);
            Position();
            Show(owner);
            if (waiting)
            {
                SetProp(word, NameKey, Handle);
                // This window has never had focus, so Deactivate alone cannot
                // observe a click back into the document while index is open.
                hook = SetWindowsHookEx(WH_GETMESSAGE, messages, IntPtr.Zero, GetCurrentThreadId());
            }
            else FocusInput();
        }

        internal void EndInsertion()
        {
            if (IsHandleCreated && GetProp(word, NameKey) == Handle) RemoveProp(word, NameKey);
        }

        void FocusInput()
        {
            Activate();
            edit.Focus();
            edit.SelectAll();
            Invalidate();
        }

        void StopWaiting()
        {
            waiting = false;
            if (hook != IntPtr.Zero && UnhookWindowsHookEx(hook)) hook = IntPtr.Zero;
        }

        IntPtr OutsideClick(int code, IntPtr remove, ref MessageHeader message)
        {
            int id = message.Id;
            // Button down on client/non-client areas, or scrolling the page.
            if (code >= 0 && remove == (IntPtr)PM_REMOVE && !closing &&
                (id == 0x201 || id == 0x204 || id == 0x207 || id == 0xA1 ||
                 id == 0xA4 || id == 0xA7 || id == 0x20A) && GetAncestor(message.Window, 2) != Handle)
            {
                closing = true;
                BeginInvoke(new Action(Close));
            }
            return CallNextHookEx(hook, code, remove, ref message);
        }

        protected override void WndProc(ref Message m)
        {
            if (waiting && !closing && m.Msg == EditorClosed)
            {
                StopWaiting();
                if (m.WParam == IntPtr.Zero || GetForegroundWindow() != word) { Close(); return; }
                Position();
                FocusInput();
                return;
            }
            base.WndProc(ref m);
        }

        protected override void OnActivated(EventArgs e)
        {
            base.OnActivated(e);
            StopWaiting();
            Invalidate();
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (!closing) Close();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            closing = true;
            StopWaiting();
            EndInsertion();
            base.OnFormClosing(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) tip.Dispose();
            base.Dispose(disposing);
        }

        void OnInput(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter && e.KeyCode != Keys.F9) return;
            e.SuppressKeyPress = true;
            if (e.KeyCode == Keys.Escape) { Close(); return; }
            try
            {
                if (!Tags.Valid(edit.Text)) { tip.Show(Rules, edit, 0, edit.Height + 4, 5000); return; }
                Tags.Assign(field, edit.Text);
                if (Saved != null) Saved();
                Close();
            }
            catch (Exception ex) { tip.Show(ex.Message, edit, 0, edit.Height + 4, 5000); }
        }

        const int WH_GETMESSAGE = 3, PM_REMOVE = 1;
        [StructLayout(LayoutKind.Sequential)]
        struct MessageHeader { internal IntPtr Window; internal int Id; }
        delegate IntPtr MessageHook(int code, IntPtr remove, ref MessageHeader message);
        [DllImport("kernel32")] static extern uint GetCurrentThreadId();
        [DllImport("user32")] static extern IntPtr GetAncestor(IntPtr hwnd, int flags);
        [DllImport("user32")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern bool SetProp(IntPtr hwnd, string key, IntPtr value);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern IntPtr GetProp(IntPtr hwnd, string key);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern IntPtr RemoveProp(IntPtr hwnd, string key);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern int RegisterWindowMessage(string name);
        [DllImport("user32")] static extern IntPtr SetWindowsHookEx(int type, MessageHook proc, IntPtr module, uint thread);
        [DllImport("user32")] static extern bool UnhookWindowsHookEx(IntPtr handle);
        [DllImport("user32")] static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr remove, ref MessageHeader message);
    }
}
