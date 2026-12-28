using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    internal static class Equations
    {
        private const string DisplayStyle = "index — формула";

        private static Word.Style EquationStyle(Word.Document document)
        {
            Word.Styles styles = document.Styles;
            Word.Style style;
            try { style = styles[DisplayStyle]; }
            catch (COMException ex)
            {
                if ((ex.ErrorCode & 0xffff) != 5941) throw; // No such member of the collection.
                style = styles.Add(DisplayStyle, Word.WdStyleType.wdStyleTypeParagraph);
                style.set_BaseStyle(Word.WdBuiltinStyle.wdStyleNormal);
                style.set_NextParagraphStyle(Word.WdBuiltinStyle.wdStyleNormal);
                Word.ParagraphFormat format = style.ParagraphFormat;
                format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                format.LeftIndent = format.RightIndent = format.FirstLineIndent = 0;
                format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
            }
            return style;
        }

        private static float LineWidth(Word.Range range)
        {
            if (!(bool)range.Information[Word.WdInformation.wdWithInTable])
                return range.Sections[1].PageSetup.TextColumns[1].Width;
            Word.Cell cell = range.Cells[1];
            return cell.Width - cell.LeftPadding - cell.RightPadding;
        }

        // Keep the entire display (including its fields) in one copyable paragraph.
        private static void PrepareDisplay(Word.Range point, string mode)
        {
            Word.Style style = EquationStyle(point.Document);
            int position = point.Start;
            Word.Range original = point.Paragraphs.First.Range;
            string before = position > original.Start ? "\r" : "";
            string after = position < original.End - 1 ? "\r" : "";
            string tabs = mode == "right" ? "\t\t" : "\t";
            point.Text = before + tabs + after;
            int start = position + before.Length;
            point.SetRange(start, start + tabs.Length);
            Word.Paragraph line = point.Paragraphs.First;
            line.set_Style(style);
            line.Reset();
            line.Range.Font.Reset();

            float width = LineWidth(point);
            Word.TabStops stops = line.TabStops;
            stops.ClearAll();
            stops.Add(width / 2, Word.WdTabAlignment.wdAlignTabCenter);
            stops.Add(width, Word.WdTabAlignment.wdAlignTabRight);

            if (mode == "right")
            {
                point.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                Numbers.Insert(point);
            }
            else if (mode == "left")
            {
                point.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                start = Numbers.Insert(point).End;
            }
            point.SetRange(start + 1, start + 1);
        }

        internal static void Insert(Word.Application app, string mode)
        {
            Word.Range point = app.Selection.Range;
            point.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            if (mode != "inline") PrepareDisplay(point, mode);
            if (mode == "right" || mode == "left") Numbers.Update(point.Document);

            Word.InlineShape shape = point.InlineShapes.AddOLEObject(
                ClassType: "Equation.index.1", LinkToFile: false, DisplayAsIcon: false, Range: point);
            Word.Range caret = shape.Range;
            if (mode == "right") caret.End = caret.Paragraphs.First.Range.End - 1;
            caret.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            caret.Select();
            shape.OLEFormat.DoVerb(0);
        }
    }
}
