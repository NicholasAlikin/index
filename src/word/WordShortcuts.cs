using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    // Word.KeyBindings cannot call these COM ribbon callbacks directly.
    // Leave the template bindings intact and handle Q only in the document pane.
    internal sealed class WordShortcuts : IDisposable
    {
        const string Variable = "IndexEquationShortcuts";
        readonly Word.Application app;
        readonly Action<string> execute;
        readonly MessageHook callback;
        Control dispatcher;
        IntPtr hook, frame;
        bool pending;

        internal WordShortcuts(Word.Application application, Action<string> run)
        {
            app = application;
            execute = run;
            callback = Filter;
        }

        internal bool CanSwitch { get; private set; }
        internal bool Enabled { get { return hook != IntPtr.Zero && frame != IntPtr.Zero; } }

        bool HasMathType()
        {
            foreach (Word.AddIn addon in app.AddIns)
                if (addon.Installed && addon.Name.StartsWith("MathType Commands", StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        static Word.Variable Preference(Word.Document document)
        {
            foreach (Word.Variable v in document.Variables)
                if (v.Name == Variable) return v;
            return null;
        }

        internal void Set(bool index)
        {
            var doc = app.ActiveDocument;
            var preference = Preference(doc);
            if (index)
            {
                if (preference == null) doc.Variables.Add(Variable, "index");
                else preference.Value = "index";
            }
            else if (preference != null) preference.Delete();
            else return;
            doc.Saved = false;
        }

        internal void Refresh()
        {
            frame = IntPtr.Zero;
            CanSwitch = false;
            try
            {
                if (app.Documents.Count == 0) return;
                CanSwitch = HasMathType();
                if (CanSwitch)
                {
                    var preference = Preference(app.ActiveDocument);
                    if (preference == null || preference.Value != "index") return;
                }
                frame = GetAncestor((IntPtr)app.ActiveWindow.Hwnd, GA_ROOT);
                if (frame == IntPtr.Zero || hook != IntPtr.Zero) return;
                if (dispatcher == null)
                {
                    dispatcher = new Control();
                    dispatcher.CreateControl();
                }
                hook = SetWindowsHookEx(WH_GETMESSAGE, callback, IntPtr.Zero, GetCurrentThreadId());
            }
            catch (COMException) { frame = IntPtr.Zero; }
            finally { if (frame == IntPtr.Zero) Stop(); }
        }

        internal static string Command(bool ctrl, bool shift, bool alt)
        {
            if (!alt || (ctrl && shift)) return null;
            return ctrl ? "inline" : shift ? "right" : "display";
        }

        bool IsDocumentPane(IntPtr hwnd)
        {
            if (!Enabled || hwnd == IntPtr.Zero || GetFocus() != hwnd || GetForegroundWindow() != frame ||
                GetAncestor(hwnd, GA_ROOT) != frame) return false;
            var name = new StringBuilder(32);
            GetClassName(hwnd, name, name.Capacity);
            return name.ToString() == "_WwG";
        }

        // The hook belongs to the Word UI thread alone. Never enter Office
        // from the hook or execute a deferred command after focus changes.
        IntPtr Filter(int code, IntPtr remove, ref MessageHeader msg)
        {
            if (code >= 0 && remove == (IntPtr)PM_REMOVE && msg.Key == (IntPtr)'Q' &&
                (msg.Id == WM_KEYDOWN || msg.Id == WM_SYSKEYDOWN) && IsDocumentPane(msg.Window))
            {
                string command = Command(GetKeyState(Keys.ControlKey) < 0, GetKeyState(Keys.ShiftKey) < 0,
                                         GetKeyState(Keys.Menu) < 0);
                if (command != null && GetKeyState(Keys.LWin) >= 0 && GetKeyState(Keys.RWin) >= 0)
                {
                    if (!pending && (msg.Flags.ToInt64() & (1L << 30)) == 0)
                    {
                        IntPtr pane = msg.Window;
                        pending = true;
                        try
                        {
                            dispatcher.BeginInvoke((Action)delegate {
                                try { if (IsDocumentPane(pane)) execute(command); }
                                finally { pending = false; }
                            });
                        }
                        catch (InvalidOperationException)
                        {
                            pending = false; // Dispatcher closed during Word shutdown.
                            return CallNextHookEx(hook, code, remove, ref msg);
                        }
                    }
                    msg.Id = WM_NULL;
                }
            }
            return CallNextHookEx(hook, code, remove, ref msg);
        }

        void Stop()
        {
            if (hook != IntPtr.Zero && UnhookWindowsHookEx(hook)) hook = IntPtr.Zero;
        }

        public void Dispose()
        {
            frame = IntPtr.Zero;
            Stop();
            if (dispatcher != null) dispatcher.Dispose();
        }

        const int WH_GETMESSAGE = 3, PM_REMOVE = 1, GA_ROOT = 2;
        const int WM_NULL = 0, WM_KEYDOWN = 0x100, WM_SYSKEYDOWN = 0x104;
        [StructLayout(LayoutKind.Sequential)]
        struct MessageHeader
        {
            internal IntPtr Window;
            internal int Id;
            internal IntPtr Key, Flags;
        }
        delegate IntPtr MessageHook(int code, IntPtr remove, ref MessageHeader msg);
        [DllImport("kernel32")] static extern uint GetCurrentThreadId();
        [DllImport("user32")] static extern IntPtr SetWindowsHookEx(int type, MessageHook proc, IntPtr module, uint thread);
        [DllImport("user32")] static extern bool UnhookWindowsHookEx(IntPtr handle);
        [DllImport("user32")] static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr remove, ref MessageHeader msg);
        [DllImport("user32")] static extern short GetKeyState(Keys key);
        [DllImport("user32")] static extern IntPtr GetFocus();
        [DllImport("user32")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32")] static extern IntPtr GetAncestor(IntPtr hwnd, int flags);
        [DllImport("user32", CharSet = CharSet.Unicode)]
        static extern int GetClassName(IntPtr hwnd, StringBuilder name, int capacity);
    }
}
