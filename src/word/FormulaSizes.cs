using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    // Word changes the character formatting of an inline object without
    // necessarily firing WindowSelectionChange. Watch only selected equations.
    internal sealed class FormulaSizes : IDisposable
    {
        readonly Word.Application app;
        readonly Timer timer = new Timer { Interval = 150 };
        Word.Range selected;
        float size;
        bool busy;

        internal FormulaSizes(Word.Application app)
        {
            this.app = app;
            timer.Tick += Check;
            app.WindowSelectionChange += Track;
            app.WindowBeforeRightClick += RightClick;
        }

        public void Dispose()
        {
            timer.Dispose();
            try
            {
                app.WindowSelectionChange -= Track;
                app.WindowBeforeRightClick -= RightClick;
            }
            catch (COMException) { }
        }

        void RightClick(Word.Selection selection, ref bool cancel)
        {
            if (!cancel) Track(selection);
        }

        void Track(Word.Selection selection)
        {
            if (busy) return;
            try
            {
                var range = selection.Range;
                if (selected != null && selected.Document == range.Document && selected.IsEqual(range)) return;
                timer.Stop();
                selected = null;
                if (range.Start == range.End || range.StoryType != Word.WdStoryType.wdMainTextStory ||
                    range.InlineShapes.Count == 0) return;
                foreach (Word.InlineShape shape in range.InlineShapes)
                {
                    if (!MathTypeExchange.IsIndex(shape)) continue;
                    size = range.Font.Size;
                    selected = range;
                    timer.Start();
                    break;
                }
            }
            catch (COMException) { Reset(); }
        }

        void Reset()
        {
            timer.Stop();
            selected = null;
        }

        void Check(object sender, EventArgs args)
        {
            if (busy || selected == null) return;
            busy = true;
            try
            {
                var active = app.Selection.Range;
                if (selected.Document != active.Document || !selected.IsEqual(active))
                {
                    Reset();
                    return;
                }
                float current = selected.Font.Size;
                if (current == size) return;
                size = current;
                if (current == (float)Word.WdConstants.wdUndefined) return;
                if (current < 1 || current > 144)
                {
                    app.StatusBar = "Размер выходит за пределы профиля формулы index.";
                    return;
                }
                var range = selected;
                Reset();
                MathTypeExchange.Resize(range, current);
            }
            catch (COMException) { Reset(); }
            catch (Exception ex) { MessageBox.Show(ex.Message, "index", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
            finally
            {
                busy = false;
                if (selected == null)
                {
                    try { if (app.Documents.Count != 0) Track(app.Selection); }
                    catch (COMException) { Reset(); }
                }
            }
        }
    }

    internal static partial class MathTypeExchange
    {
        internal static bool IsIndex(Word.InlineShape shape) { return Is(shape, Index); }

        internal static void Resize(Word.Range range, float points)
        {
            var doc = range.Document;
            if (doc.ReadOnly || doc.TrackRevisions || doc.ProtectionType != Word.WdProtectionType.wdNoProtection) return;
            var shapes = new List<Word.InlineShape>();
            foreach (Word.InlineShape shape in range.InlineShapes)
                if (IsIndex(shape)) shapes.Add(shape);
            if (shapes.Count == 0) return;
            int start = range.Start, end = range.End;
            var undo = range.Application.UndoRecord;
            undo.StartCustomRecord("Размер формул index");
            try
            {
                using (var converter = new Converter(true, (int)Math.Round(points * 2)))
                {
                    for (int i = shapes.Count - 1; i >= 0; --i)
                    {
                        int oldEnd = shapes[i].Range.End;
                        var result = Replace(shapes[i], true, converter);
                        end += result.Range.End - oldEnd;
                    }
                }
                doc.Range(start, end).Select();
            }
            finally { undo.EndCustomRecord(); }
        }
    }
}
