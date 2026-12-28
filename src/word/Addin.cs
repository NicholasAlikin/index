using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

[assembly: ComVisible(false)]

namespace IndexWord
{
    [ComVisible(true), Guid("BEF16521-DB91-46C9-91BE-810190542D81")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCommands
    {
        [DispId(1)] void Run(Office.IRibbonControl control);
        [DispId(2)] object Icon(Office.IRibbonControl control);
        [DispId(3)] void Loaded(Office.IRibbonUI ribbon);
        [DispId(4)] bool CanSwitch(Office.IRibbonControl control);
        [DispId(5)] string KeysLabel(Office.IRibbonControl control);
        [DispId(6)] void SwitchKeys(Office.IRibbonControl control);
        [DispId(7)] string KeysTip(Office.IRibbonControl control);
    }

    [ComVisible(true), Guid("F1BF13B0-A688-45D6-87C1-706FBEF4D22A")]
    [ProgId("Index.WordAddin"), ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IRibbonCommands))]
    public sealed class Addin : IDTExtensibility2, Office.IRibbonExtensibility, IRibbonCommands
    {
        Word.Application app;
        Office.IRibbonUI ribbon;
        WordShortcuts shortcuts;

        public void OnConnection(object application, ext_ConnectMode mode, object addin, ref Array custom)
        {
            app = (Word.Application)application;
            shortcuts = new WordShortcuts(app, Execute);
            app.WindowActivate += Activated;
        }

        void Disconnect()
        {
            if (shortcuts == null) return;
            shortcuts.Dispose();
            shortcuts = null;
            ribbon = null;
            try { app.WindowActivate -= Activated; }
            catch (COMException) { }
            app = null;
        }

        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom) { Disconnect(); }
        public void OnStartupComplete(ref Array custom) { RefreshKeys(); }
        public void OnAddInsUpdate(ref Array custom) { RefreshKeys(); }
        public void OnBeginShutdown(ref Array custom) { Disconnect(); }

        public void Loaded(Office.IRibbonUI ui) { ribbon = ui; RefreshKeys(); }
        void Activated(Word.Document doc, Word.Window window) { RefreshKeys(); }

        void RefreshKeys()
        {
            if (shortcuts == null) return;
            shortcuts.Refresh();
            if (ribbon == null) return;
            try
            {
                ribbon.InvalidateControl("keysIndex");
                ribbon.InvalidateControl("shortcutOwner");
                ribbon.InvalidateControl("keysMathType");
            }
            catch (COMException) { }
        }

        public bool CanSwitch(Office.IRibbonControl control) { return shortcuts != null && shortcuts.CanSwitch; }
        bool ForIndex { get { return shortcuts != null && shortcuts.Enabled; } }
        public string KeysLabel(Office.IRibbonControl control)
        {
            return ForIndex ? "Сочетания клавиш — index" : "Сочетания клавиш — MathType";
        }
        public string KeysTip(Office.IRibbonControl control)
        {
            return (CanSwitch(control)
                ? "Выберите index слева или MathType справа. Нажатие на переключатель меняет редактор. Выбор сохраняется в документе."
                : "Переключение доступно при совместной работе с надстройкой MathType для Word. Без неё клавиши работают в index.") +
                "\nCtrl+Alt+Q — в строку\nAlt+Q — отдельной строкой\nAlt+Shift+Q — с номером справа.";
        }

        public void SwitchKeys(Office.IRibbonControl control)
        {
            if (!CanSwitch(control)) return;
            bool index = control.Id == "shortcutOwner" ? !ForIndex : control.Id == "keysIndex";
            if (index == ForIndex) return;
            try { shortcuts.Set(index); }
            catch (Exception ex) { Warn(ex); }
            finally { RefreshKeys(); }
        }

        public string GetCustomUI(string ribbonID)
        {
            using (var stream = typeof(Addin).Assembly.GetManifestResourceStream("IndexWord.Ribbon.xml"))
            using (var reader = new StreamReader(stream)) return reader.ReadToEnd();
        }

        public object Icon(Office.IRibbonControl control)
        {
            return control.Id == "shortcutOwner" ? Icons.Switch(ForIndex) : Icons.Get(control.Id);
        }

        public void Run(Office.IRibbonControl control) { Execute(control.Id); }

        void Execute(string id)
        {
            try { Commands.Execute(app, id); }
            catch (Exception ex) { Warn(ex); }
        }

        static void Warn(Exception ex)
        {
            MessageBox.Show(ex.Message, "index — формулы в Word", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    internal static class Commands
    {
        sealed class Owner : IWin32Window
        {
            public IntPtr Handle { get; set; }
        }

        internal static string[] Styles(Word.Document doc)
        {
            var names = new List<string>();
            var headings = new HashSet<string>();
            for (int i = 1; i <= 9; ++i) headings.Add(doc.Styles[-1 - i].NameLocal);
            foreach (Word.Style style in doc.Styles)
            {
                if (style.Type != Word.WdStyleType.wdStyleTypeParagraph || (style.BuiltIn && !style.InUse)) continue;
                string name = style.NameLocal;
                if (!headings.Contains(name) && Numbers.Valid("({style:" + name + "}.{n})")) names.Add(name);
            }
            names.Sort(StringComparer.CurrentCultureIgnoreCase);
            return names.ToArray();
        }

        static string ContextText(Word.Range range)
        {
            range.TextRetrievalMode.IncludeFieldCodes = false;
            range.TextRetrievalMode.IncludeHiddenText = false;
            return (range.Text ?? "").Replace("\x01", " ").Replace("\t", " ").Replace("\a", " ").Trim();
        }

        static void Reference(Word.Range point, IWin32Window owner)
        {
            Word.Document doc = point.Document;
            Numbers.Update(doc);
            var fields = Numbers.List(doc);
            if (fields.Count == 0) throw new InvalidOperationException("Сначала вставьте номер формулы index.");
            var items = new string[fields.Count];
            for (int i = 0; i < fields.Count; ++i)
            {
                Word.Range result = fields[i].Result;
                Word.Range context = result.Paragraphs.First.Range;
                string text = ContextText(context);
                if (text == result.Text)
                    text = context.Start == 0 ? "" : ContextText(doc.Range(context.Start - 1, context.Start - 1).Paragraphs.First.Range);
                if (text.Length > 80) text = text.Substring(0, 80) + "…";
                items[i] = String.Format("{0}    стр. {1}    {2}", result.Text,
                    result.Information[Word.WdInformation.wdActiveEndAdjustedPageNumber], text);
            }
            int selected = Dialogs.Reference(owner, items);
            if (selected >= 0) Numbers.Reference(point, fields[selected]);
        }

        internal static void Execute(Word.Application app, string id)
        {
            if (app == null || app.Documents.Count == 0) throw new InvalidOperationException("Откройте документ Word.");
            Word.Range range = app.Selection.Range;
            if (range.StoryType != Word.WdStoryType.wdMainTextStory)
                throw new InvalidOperationException("Установите курсор в основном тексте документа.");
            Word.Document doc = range.Document;
            var owner = new Owner { Handle = (IntPtr)app.ActiveWindow.Hwnd };
            Word.UndoRecord undo = app.UndoRecord;
            undo.StartCustomRecord("index — формулы");
            try
            {
                switch (id)
                {
                    case "inline": case "display": case "right": case "left":
                        Equations.Insert(app, id);
                        break;
                    case "number":
                        range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                        Word.Range caret = Numbers.Insert(range);
                        caret.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                        caret.Select();
                        Numbers.Update(doc);
                        break;
                    case "reference":
                        Reference(range, owner);
                        break;
                    case "format":
                        int scope;
                        string pattern = Dialogs.Format(owner, Numbers.Pattern(doc), range.Start != range.End, Styles(doc), out scope);
                        if (pattern != null) Numbers.Format(range, pattern, scope);
                        break;
                    case "update":
                        Numbers.Update(doc);
                        break;
                    case "chapter":
                        Numbers.SetBreak(range, null, new BreakSpec { Chapter = 0, Section = 1, Start = 1 });
                        break;
                    case "section":
                        Numbers.SetBreak(range, null, new BreakSpec { Chapter = -1, Section = 0, Start = 1 });
                        break;
                    case "custom": case "modify":
                        Word.Field previous = id == "modify" ? Numbers.PreviousBreak(range) : null;
                        if (id == "modify" && previous == null)
                            throw new InvalidOperationException("Перед курсором нет метки главы или раздела index.");
                        BreakSpec spec = Dialogs.Break(owner, previous == null ? null : Numbers.ReadBreak(previous));
                        if (spec != null) Numbers.SetBreak(range, previous, spec);
                        break;
                }
            }
            finally { undo.EndCustomRecord(); }
        }
    }
}
