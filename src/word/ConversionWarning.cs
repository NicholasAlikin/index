using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    internal static partial class MathTypeExchange
    {
        sealed class ConversionFailure : InvalidOperationException
        {
            internal readonly int Ordinal;
            internal ConversionFailure(int ordinal, Exception cause)
                : base("Объект по порядку — " + ordinal + ". " + cause.Message, cause) { Ordinal = ordinal; }
        }

        static Word.Range SourceRange(Word.Document source, bool toIndex, int ordinal)
        {
            foreach (Word.InlineShape shape in source.InlineShapes)
            {
                if (shape.Type != Word.WdInlineShapeType.wdInlineShapeEmbeddedOLEObject) continue;
                string id = shape.OLEFormat.ProgID;
                if (String.IsNullOrEmpty(id)) id = Only(ObjectXml(shape), "OLEObject", Office).GetAttribute("ProgID");
                if (String.Equals(id, toIndex ? MathType : Index, StringComparison.OrdinalIgnoreCase) && --ordinal == 0)
                    return shape.Range;
            }
            return null;
        }

        static string NumberIn(Word.Range paragraph)
        {
            string number = "";
            foreach (Word.Field field in paragraph.Fields)
            {
                string value;
                if (Numbers.IsNumber(field)) value = field.Result.Text;
                else if (field.Type == Word.WdFieldType.wdFieldMacroButton)
                {
                    var code = field.Code;
                    code.TextRetrievalMode.IncludeFieldCodes = false;
                    code.TextRetrievalMode.IncludeHiddenText = true;
                    // Keep the cached results of nested chapter, section and equation SEQs.
                    string label = code.Text ?? "";
                    var match = Regex.Match(label, @"^\s*MACROBUTTON\s+MTPlaceRef\s+(?:\\\*\s*MERGEFORMAT\s*)?(.+)$",
                        RegexOptions.IgnoreCase);
                    if (!match.Success) continue;
                    value = match.Groups[1].Value;
                }
                else continue;
                if (number.Length != 0) return "";
                number = (value ?? "").Trim();
            }
            return number;
        }

        static void ShowFailure(IWin32Window owner, Word.Document source, bool toIndex, ConversionFailure error)
        {
            string location = "", context = "Абзац недоступен";
            byte[] picture = null;
            try
            {
                var range = SourceRange(source, toIndex, error.Ordinal);
                if (range != null)
                {
                    try { picture = range.EnhMetaFileBits as byte[]; } catch (COMException) { }
                    try
                    {
                        int page = (int)range.Information[Word.WdInformation.wdActiveEndAdjustedPageNumber];
                        if (page > 0) location = "Страница " + page;
                    }
                    catch (COMException) { }
                    var paragraph = range.Paragraphs[1].Range;
                    string number = NumberIn(paragraph);
                    if (number.Length != 0) location = ("Формула " + number + "     " + location).Trim();
                    var before = paragraph.Duplicate;
                    var after = paragraph.Duplicate;
                    before.End = range.Start;
                    after.Start = range.End;
                    before.TextRetrievalMode.IncludeFieldCodes = after.TextRetrievalMode.IncludeFieldCodes = false;
                    context = Regex.Replace((before.Text + "⟦формула⟧" + after.Text).Replace("\x01", "◇"),
                        @"[\x07\x13-\x15]", "").Trim();
                    if (number.Length != 0 && context.Trim(' ', '\t', '.', ',', ';') == "⟦формула⟧")
                        context = "";
                }
            }
            catch (Exception) { /* Always preserve the original diagnostic if Word cannot supply context. */ }
            string ordinal = "Объект " + (toIndex ? "MathType" : "index") + " по порядку в тексте — " + error.Ordinal;
            using (var dialog = new Form { Text = "Не удалось сохранить копию — index", Font = SystemFonts.MessageBoxFont,
                StartPosition = FormStartPosition.CenterParent, ShowInTaskbar = false, MinimizeBox = false,
                MaximizeBox = false })
            using (var stream = new MemoryStream(picture ?? new byte[0]))
            {
                dialog.SuspendLayout();
                bool showContext = context.Length != 0;
                dialog.ClientSize = new Size(630, showContext ? 383 : 305);
                var title = new Label { Text = location.Length == 0 ? "Формула в основном тексте" : location, AutoEllipsis = true, Font = new Font(dialog.Font, FontStyle.Bold) };
                title.SetBounds(16, 14, 296, 23);
                var info = new Label { Text = ordinal, ForeColor = SystemColors.GrayText,
                    TextAlign = ContentAlignment.MiddleRight };
                info.SetBounds(315, 12, 299, 23);
                var preview = new PictureBox { SizeMode = PictureBoxSizeMode.Zoom, BackColor = Color.White };
                preview.SetBounds(16, 44, 598, 134);
                string diagnostic = error.InnerException.Message;
                var sign = Regex.Match(diagnostic, @"• Знак \[U\+[0-9A-F]+\] [^\n]*?⟦([^⟧]+)⟧");
                int inset = 0;
                if (sign.Success)
                {
                    diagnostic = Regex.Replace(diagnostic, @"• Знак \[U\+[0-9A-F]+\] ", "    ");
                    diagnostic = Regex.Replace(diagnostic, @"\[U\+[0-9A-F]+\]", "?");
                    diagnostic = diagnostic.Replace("В index пока нельзя перенести следующие фрагменты.",
                        diagnostic.IndexOf('⟦') == diagnostic.LastIndexOf('⟦')
                            ? "Не удалось перенести знак MathType в этом фрагменте."
                            : "Не удалось перенести отмеченные знаки MathType.");
                    string glyph = sign.Groups[1].Value;
                    if (glyph.Length == 1 && glyph != "?")
                    {
                        var symbol = new Label { Text = glyph, Font = new Font("Cambria Math", 32),
                            BackColor = Color.White, TextAlign = ContentAlignment.MiddleCenter, UseMnemonic = false };
                        symbol.SetBounds(16, 189, 94, 64);
                        dialog.Controls.Add(symbol);
                        inset = 104;
                    }
                    if (diagnostic.Contains("⟦?⟧"))
                        diagnostic += "\nВопросительный знак отмечает место, где не удалось прочитать символ.";
                }
                var detail = new TextBox { ReadOnly = true, Multiline = true, BorderStyle = BorderStyle.None,
                    ScrollBars = ScrollBars.Vertical,
                    Text = diagnostic.Replace("\r\n","\n").Replace("\n","\r\n") };
                detail.SetBounds(16 + inset, 193, 598 - inset, 62);
                if (detail.GetPreferredSize(new Size(detail.Width - SystemInformation.VerticalScrollBarWidth, 0)).Height < detail.Height)
                    detail.ScrollBars = ScrollBars.None;
                var text = new TextBox { ReadOnly = true, Multiline = true, ScrollBars = ScrollBars.Vertical, Text = context };
                text.SetBounds(16, 262, 598, 65);
                text.Visible = showContext;
                if (context.Length < 70) text.ScrollBars = ScrollBars.None;
                var copy = new Button { Text = "Копировать сведения об ошибке" };
                copy.SetBounds(16, dialog.ClientSize.Height - 44, 263, 30);
                copy.Click += delegate {
                    try { Clipboard.SetText(location + "\r\n" + ordinal + "\r\n" + error.InnerException.Message); }
                    catch (ExternalException) { MessageBox.Show(dialog, "Буфер обмена занят."); }
                };
                dialog.Controls.Add(copy);
                var ok = new Button { Text = "Закрыть", DialogResult = DialogResult.OK };
                ok.SetBounds(504, dialog.ClientSize.Height - 44, 110, 30);
                dialog.Controls.AddRange(new Control[] { title, info, preview, detail, text, ok });
                dialog.AcceptButton = dialog.CancelButton = ok;
                dialog.ActiveControl = ok;
                dialog.AutoScaleDimensions = new SizeF(96, 96);
                dialog.AutoScaleMode = AutoScaleMode.Dpi;
                dialog.ResumeLayout(true);
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                try { if (picture != null) preview.Image = Image.FromStream(stream); }
                catch (ArgumentException) { }
                catch (OutOfMemoryException) { }
                if (preview.Image == null) preview.Controls.Add(new Label { Dock = DockStyle.Fill,
                    TextAlign = ContentAlignment.MiddleCenter, Text = "Word не вернул изображение формулы" });
                using (preview.Image) dialog.ShowDialog(owner);
            }
        }
    }
}
