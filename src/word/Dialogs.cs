using System;
using System.Drawing;
using System.Windows.Forms;

namespace IndexWord
{
    internal sealed class BreakSpec
    {
        // Chapter and Section use -1 for no change and 0 for the next value.
        // Start is the first equation number, or 0 to continue numbering.
        public int Chapter, Section, Start;
        internal bool Empty { get { return Chapter < 0 && Section < 0 && Start == 0; } }
    }

    internal static partial class Dialogs
    {
        // Lay out the whole form in 96-dpi units before scaling it once in Word.
        private class Prompt : Form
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
        }
    }
}
