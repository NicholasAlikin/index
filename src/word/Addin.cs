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
    }

    [ComVisible(true), Guid("F1BF13B0-A688-45D6-87C1-706FBEF4D22A")]
    [ProgId("Index.WordAddin"), ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IRibbonCommands))]
    public sealed class Addin : IDTExtensibility2, Office.IRibbonExtensibility, IRibbonCommands
    {
        Word.Application app;

        public void OnConnection(object application, ext_ConnectMode mode, object addin, ref Array custom)
        {
            app = (Word.Application)application;
        }

        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom) { app = null; }
        public void OnStartupComplete(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string ribbonID)
        {
            using (var stream = typeof(Addin).Assembly.GetManifestResourceStream("IndexWord.Ribbon.xml"))
            using (var reader = new StreamReader(stream)) return reader.ReadToEnd();
        }

        public object Icon(Office.IRibbonControl control) { return Icons.Get(control.Id); }

        public void Run(Office.IRibbonControl control)
        {
            try { Commands.Execute(app, control.Id); }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "index — формулы в Word", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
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
