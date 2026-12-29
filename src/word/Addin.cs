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
        [DispId(8)] string ReferenceLabel(Office.IRibbonControl control);
    }

    [ComVisible(true), Guid("F1BF13B0-A688-45D6-87C1-706FBEF4D22A")]
    [ProgId("Index.WordAddin"), ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IRibbonCommands))]
    public sealed class Addin : IDTExtensibility2, Office.IRibbonExtensibility, IRibbonCommands
    {
        Word.Application app;
        Office.IRibbonUI ribbon;
        WordShortcuts shortcuts;
        ReferencePicker picker;
        TagPopup tagPopup;
        bool useTags;

        public void OnConnection(object application, ext_ConnectMode mode, object addin, ref Array custom)
        {
            app = (Word.Application)application;
            shortcuts = new WordShortcuts(app, Execute);
            app.WindowActivate += Activated;
            app.WindowBeforeRightClick += RightClick;
            app.DocumentBeforeClose += Closing;
        }

        void Disconnect()
        {
            if (shortcuts == null) return;
            CloseTag();
            ClosePicker();
            shortcuts.Dispose();
            shortcuts = null;
            ribbon = null;
            try
            {
                app.WindowActivate -= Activated;
                app.WindowBeforeRightClick -= RightClick;
                app.DocumentBeforeClose -= Closing;
            }
            catch (COMException) { }
            app = null;
        }

        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom) { Disconnect(); }
        public void OnStartupComplete(ref Array custom) { RefreshRibbon(); }
        public void OnAddInsUpdate(ref Array custom) { RefreshRibbon(); }
        public void OnBeginShutdown(ref Array custom) { Disconnect(); }

        public void Loaded(Office.IRibbonUI ui) { ribbon = ui; RefreshRibbon(); }
        void Activated(Word.Document doc, Word.Window window)
        {
            if (tagPopup != null && tagPopup.Document != doc) CloseTag();
            if (picker != null && picker.Document != doc) ClosePicker();
            RefreshRibbon();
        }

        void Closing(Word.Document doc, ref bool cancel)
        {
            if (tagPopup != null && tagPopup.Document == doc) CloseTag();
            if (picker != null && picker.Document == doc) ClosePicker();
        }

        void ClosePicker()
        {
            if (picker != null) picker.Close();
            picker = null;
        }

        void CloseTag()
        {
            if (tagPopup != null) tagPopup.Close();
        }

        void ShowTag(Word.Field field, bool waitForEditor)
        {
            if (Tags.Enabled(field.Result.Document)) OpenTag(field, waitForEditor);
        }

        void OpenTag(Word.Field field, bool waitForEditor)
        {
            CloseTag();
            var popup = new TagPopup(field, waitForEditor);
            tagPopup = popup;
            popup.FormClosed += delegate { if (tagPopup == popup) tagPopup = null; };
            popup.Saved += delegate { if (picker != null) picker.LoadRows(field); };
            popup.Open(Commands.OwnerOf(app));
        }

        void RightClick(Word.Selection selection, ref bool cancel)
        {
            if (cancel || !useTags || (Control.ModifierKeys & Keys.Shift) != 0) return;
            try
            {
                var doc = selection.Document;
                if (!Tags.Enabled(doc)) return;
                var number = Numbers.At(selection.Range);
                if (number == null) return;
                cancel = true;
                ShowTag(number, false);
            }
            catch (Exception ex) { Warn(ex); }
        }

        void RefreshRibbon()
        {
            if (shortcuts == null) return;
            shortcuts.Refresh();
            if (ribbon == null) return;
            try
            {
                useTags = app.Documents.Count > 0 && Tags.Enabled(app.ActiveDocument);
                ribbon.InvalidateControl("referenceMode");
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
                : "Переключение доступно при совместной работе с надстройкой MathType для Word. Без нее клавиши работают в index.") +
                "\nCtrl+Alt+Q — в строку\nAlt+Q — отдельной строкой\nAlt+Shift+Q — с номером справа.";
        }

        public void SwitchKeys(Office.IRibbonControl control)
        {
            if (!CanSwitch(control)) return;
            bool index = control.Id == "shortcutOwner" ? !ForIndex : control.Id == "keysIndex";
            if (index == ForIndex) return;
            try { shortcuts.Set(index); }
            catch (Exception ex) { Warn(ex); }
            finally { RefreshRibbon(); }
        }

        public string GetCustomUI(string ribbonID)
        {
            using (var stream = typeof(Addin).Assembly.GetManifestResourceStream("IndexWord.Ribbon.xml"))
            using (var reader = new StreamReader(stream)) return reader.ReadToEnd();
        }

        public object Icon(Office.IRibbonControl control)
        {
            if (control.Id == "referenceMode") return Icons.Switch(!useTags);
            return control.Id == "shortcutOwner" ? Icons.Switch(ForIndex) : Icons.Get(control.Id);
        }

        public string ReferenceLabel(Office.IRibbonControl control)
        {
            return useTags ? "Режим «Теги»" : "Режим «Номера»";
        }

        void SetMode(bool enabled)
        {
            CloseTag();
            Tags.Enable(app.ActiveDocument, enabled);
            RefreshRibbon();
        }

        public void Run(Office.IRibbonControl control) { Execute(control.Id); }

        void Execute(string id)
        {
            try
            {
                if (app.Documents.Count == 0) throw new InvalidOperationException("Откройте документ Word.");
                CloseTag();
                if (id == "byNumber" || id == "byTag" || id == "referenceMode")
                {
                    SetMode(id == "referenceMode" ? !Tags.Enabled(app.ActiveDocument) : id == "byTag");
                    return;
                }
                ClosePicker();
                if (id == "reference")
                {
                    picker = new ReferencePicker(app, field => OpenTag(field, false));
                    picker.FormClosed += delegate { picker = null; };
                    picker.Open(Commands.OwnerOf(app));
                }
                else Commands.Execute(app, id, ShowTag);
            }
            catch (Exception ex) { CloseTag(); ClosePicker(); Warn(ex); }
            finally { if (tagPopup != null) tagPopup.EndInsertion(); }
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

        internal static IWin32Window OwnerOf(Word.Application app)
        {
            return new Owner { Handle = (IntPtr)app.ActiveWindow.Hwnd };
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

        internal static void Execute(Word.Application app, string id, Action<Word.Field, bool> showTag = null)
        {
            if (app == null || app.Documents.Count == 0) throw new InvalidOperationException("Откройте документ Word.");
            Word.Range range = app.Selection.Range;
            if (range.StoryType != Word.WdStoryType.wdMainTextStory)
                throw new InvalidOperationException("Установите курсор в основном тексте документа.");
            Word.Document doc = range.Document;
            var owner = OwnerOf(app);
            if (id == "saveIndex" || id == "saveMathType")
            {
                MathTypeExchange.Export(doc, owner, id == "saveIndex");
                return;
            }
            if (id == "toIndex" || id == "toMathType")
            {
                MathTypeExchange.Open(range, id == "toIndex");
                return;
            }
            Word.UndoRecord undo = app.UndoRecord;
            undo.StartCustomRecord("index — формулы");
            try
            {
                switch (id)
                {
                    case "inline": case "display": case "right": case "left":
                        Equations.Insert(app, id, showTag);
                        break;
                    case "number":
                        range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                        Word.Field number = Numbers.Insert(range);
                        Word.Range caret = Numbers.Whole(number);
                        caret.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                        caret.Select();
                        Numbers.Update(doc);
                        if (showTag != null) showTag(number, false);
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
