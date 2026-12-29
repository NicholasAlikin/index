using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace IndexWord
{
    internal sealed class ExportProgress : Form
    {
        readonly Label status = new Label { AutoEllipsis = true };
        readonly ProgressBar bar = new ProgressBar();
        readonly Button cancel = new Button { Text = "Отмена" };
        readonly Stopwatch timer = Stopwatch.StartNew();
        bool cancelled, running;

        internal ExportProgress(string editor)
        {
            Text = "Сохранить как — " + editor;
            Font = SystemFonts.MessageBoxFont;
            ShowInTaskbar = ShowIcon = MaximizeBox = MinimizeBox = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(398, 117);
            status.SetBounds(14, 14, 370, 23);
            bar.SetBounds(14, 42, 370, 18);
            cancel.SetBounds(284, 75, 100, 28);
            Controls.AddRange(new Control[] { status, bar, cancel });
            CancelButton = cancel;
            cancel.Click += delegate { Cancel(); };
            FormClosing += delegate(object sender, FormClosingEventArgs e) {
                if (running) { e.Cancel = true; Cancel(); }
            };
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
        }

        void Cancel()
        {
            cancelled = true;
            cancel.Enabled = false;
            status.Text = "Отмена сохранения…";
        }

        internal bool Run(IWin32Window owner, Action<Action<int,int,string>> work)
        {
            Exception failure = null;
            Shown += delegate {
                running = true;
                try { work(Report); }
                catch (OperationCanceledException) { cancelled = true; }
                catch (Exception ex) { failure = ex; }
                finally { running = false; Close(); }
            };
            ShowDialog(owner);
            if (failure != null) throw failure;
            return !cancelled;
        }

        void Report(int done, int total, string step)
        {
            if (done == 0 || (step == null && done == total) || timer.ElapsedMilliseconds >= 80)
            {
                if (total > 0) { bar.Maximum = total; bar.Value = done; }
                status.Text = step ?? String.Format("Готово   {0} / {1}", done, total);
                // Pump messages between operations while the modal owner is disabled.
                Application.DoEvents();
                timer.Restart();
            }
            if (cancelled) throw new OperationCanceledException();
        }
    }
}
