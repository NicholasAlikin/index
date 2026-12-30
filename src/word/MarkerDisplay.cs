using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    // Word's Hidden attribute also responds to "Hidden text" and print options.
    // These labels are owned by the active frame and never enter the document.
    internal sealed class MarkerDisplay : IDisposable
    {
        readonly Word.Application app;
        readonly Timer timer = new Timer { Interval = 250 };
        readonly List<Badge> badges = new List<Badge>();
        List<Numbers.BoundaryInfo> rows;
        Word.Document document;
        IntPtr frame;
        int count;
        bool busy;

        [DllImport("user32.dll")]
        static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")]
        static extern bool IsWindowEnabled(IntPtr hwnd);

        sealed class Badge : Form
        {
            internal Badge()
            {
                Font = SystemFonts.MessageBoxFont;
                FormBorderStyle = FormBorderStyle.None;
                ShowInTaskbar = false;
                StartPosition = FormStartPosition.Manual;
                BackColor = Color.FromArgb(255, 246, 245);
                ForeColor = Color.FromArgb(186, 28, 27);
                DoubleBuffered = true;
                Opacity = 0.97;
            }

            protected override bool ShowWithoutActivation { get { return true; } }
            protected override CreateParams CreateParams
            {
                get
                {
                    var p = base.CreateParams;
                    p.ExStyle |= 0x08080020; // NOACTIVATE | LAYERED | TRANSPARENT (click through)
                    return p;
                }
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                TextRenderer.DrawText(e.Graphics, Text, Font, ClientRectangle, ForeColor,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                using (var brush = new SolidBrush(ForeColor))
                    e.Graphics.FillRectangle(brush, Width - 2, 0, 2, Height);
            }

            internal void Position(IWin32Window owner, string label, int x, int y, int height)
            {
                if (Text != label)
                {
                    Text = label;
                    var size = TextRenderer.MeasureText(label, Font);
                    Size = new Size(size.Width + 10, size.Height + 2);
                    Invalidate();
                }
                Location = new Point(x - Width, y + Math.Max(0, (height - Height) / 2));
                if (!Visible) Show(owner);
            }
        }

        internal MarkerDisplay(Word.Application application)
        {
            app = application;
            timer.Tick += Tick;
            timer.Start();
        }

        internal void Reset()
        {
            foreach (var badge in badges) badge.Dispose();
            badges.Clear();
            rows = null;
            document = null;
            frame = IntPtr.Zero;
        }

        void Tick(object sender, EventArgs args)
        {
            if (busy) return;
            busy = true;
            try
            {
                if (!app.Visible || app.Documents.Count == 0 || !app.ScreenUpdating)
                {
                    Reset();
                    return;
                }
                var window = app.ActiveWindow;
                IntPtr handle = (IntPtr)window.Hwnd;
                if (frame != handle) Reset();
                if (IsIconic(handle) || !IsWindowEnabled(handle) || !window.Visible ||
                    !window.View.ShowAll || window.View.ShowFieldCodes)
                {
                    Reset();
                    return;
                }
                frame = handle;
                Word.Document doc = app.ActiveDocument;
                int total = doc.Fields.Count;
                if (document != doc || rows == null || total != count)
                {
                    document = doc;
                    count = total;
                    rows = Numbers.Boundaries(doc, false);
                }
                int visible = 0;
                foreach (var marker in rows)
                {
                    if (marker.Field == null) continue;
                    int x, y, w, h;
                    var point = marker.Field.Result;
                    try { window.GetPoint(out x, out y, out w, out h, point); }
                    catch (COMException) { continue; } // Off screen
                    if (visible == badges.Count) badges.Add(new Badge());
                    badges[visible++].Position(Commands.OwnerOf(app), marker.Label, x, y, h);
                }
                for (int i = visible; i < badges.Count; ++i) badges[i].Hide();
            }
            catch (COMException) { Reset(); }
            catch (InvalidComObjectException) { Reset(); }
            finally { busy = false; }
        }

        public void Dispose()
        {
            timer.Dispose();
            Reset();
        }
    }
}
