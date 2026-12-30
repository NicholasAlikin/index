using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    internal static partial class MathTypeExchange
    {
        const string Index = "Equation.index.1", MathType = "Equation.DSMT4";
        const string Package = "http://schemas.microsoft.com/office/2006/xmlPackage";
        const string WordXml = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string Vml = "urn:schemas-microsoft-com:vml", Office = "urn:schemas-microsoft-com:office:office";

        static bool Is(Word.InlineShape shape, string progId)
        {
            return shape.Type == Word.WdInlineShapeType.wdInlineShapeEmbeddedOLEObject &&
                   String.Equals(shape.OLEFormat.ProgID, progId, StringComparison.OrdinalIgnoreCase);
        }

        sealed class Converter : IDisposable
        {
            readonly Process process;
            readonly BinaryWriter input;
            readonly BinaryReader output;
            readonly Task<string> error;

            internal readonly bool Resize;

            internal Converter(bool toIndex, int halfPoints = 0)
            {
                string editor = Path.Combine(Path.GetDirectoryName(typeof(MathTypeExchange).Assembly.Location), "index.exe");
                Resize = halfPoints != 0;
                string command = Resize ? "-batch-size:" + halfPoints.ToString(CultureInfo.InvariantCulture)
                                        : toIndex ? "-batch-to-index" : "-batch-to-mathtype";
                process = Process.Start(new ProcessStartInfo(editor, command) {
                    CreateNoWindow = true, UseShellExecute = false, RedirectStandardInput = true,
                    RedirectStandardOutput = true, RedirectStandardError = true, StandardErrorEncoding = Encoding.Unicode
                });
                error = process.StandardError.ReadToEndAsync();
                input = new BinaryWriter(process.StandardInput.BaseStream);
                output = new BinaryReader(process.StandardOutput.BaseStream);
            }

            internal Result Convert(byte[] bytes)
            {
                // One request at a time. Bound both pipe writes and reads, including
                // the case where the installed EXE does not understand batch mode.
                var reply = Task.Run(delegate {
                    input.Write(bytes.Length);
                    input.Write(bytes);
                    input.Flush();
                    int x = output.ReadInt32(), y = output.ReadInt32();
                    int length = output.ReadInt32(), picture = output.ReadInt32();
                    if (length <= 0 || length > Limit || picture <= 18 || picture > Limit)
                        throw new InvalidDataException("Неверный размер данных формулы.");
                    var result = new Result { X = x, Y = y, Storage = output.ReadBytes(length), Wmf = output.ReadBytes(picture) };
                    if (result.Storage.Length != length || result.Wmf.Length != picture) throw new EndOfStreamException();
                    return result;
                });
                try
                {
                    if (!reply.Wait(30000))
                    {
                        process.Kill();
                        throw new InvalidOperationException("Редактор не ответил за 30 секунд. Проверьте открытые окна MathType.");
                    }
                    return reply.Result;
                }
                catch (AggregateException ex)
                {
                    string why = process.WaitForExit(1000) ? error.Result : null;
                    throw new InvalidOperationException(String.IsNullOrEmpty(why)
                        ? "Не удалось преобразовать формулу. Проверьте версию index.exe рядом с надстройкой." : why, ex.InnerException);
                }
            }

            public void Dispose()
            {
                using (process)
                using (output)
                {
                    input.Dispose();
                    if (!process.WaitForExit(2000)) process.Kill();
                }
            }
        }

        const int Limit = 4 * 1024 * 1024;
        sealed class Result
        {
            internal int X, Y;
            internal byte[] Storage, Wmf;
        }

        static XmlElement Only(XmlDocument xml, string name, string ns)
        {
            var elements = xml.GetElementsByTagName(name, ns);
            if (elements.Count != 1) throw new InvalidOperationException(
                String.Format("Word вернул некорректные данные формулы. Элементов {0} найдено {1}, ожидался один.", name, elements.Count));
            return (XmlElement)elements[0];
        }

        // Ole metafile data is a raw WMF. Word packages a placeable WMF.
        static byte[] Picture(byte[] wmf, bool fromMathType, ref int x, ref int y, out int baseline)
        {
            baseline = 0;
            for (int p = 18; p + 6 <= wmf.Length; )
            {
                int words = BitConverter.ToInt32(wmf, p);
                if (words < 3 || words > (wmf.Length - p) / 2) throw new InvalidDataException("Ошибка чтения WMF.");
                int kind = BitConverter.ToUInt16(wmf, p + 4);
                // MathType reports a minimum OLE width of one inch for a new
                // object. Its own WMF uses 32 units per point for the true size.
                if (fromMathType && kind == 0x020c && words == 5)
                {
                    x = (int)Math.Round(BitConverter.ToInt16(wmf, p + 8) * 2540.0 / 2304);
                    y = (int)Math.Round(BitConverter.ToInt16(wmf, p + 6) * 2540.0 / 2304);
                }
                if (kind == 0x0626 && words == 11 && Encoding.ASCII.GetString(wmf, p + 10, 8) == "MathType")
                    baseline = -BitConverter.ToInt16(wmf, p + 20) / 8;
                p += words * 2;
            }
            if (x <= 0 || y <= 0) throw new InvalidDataException("Некорректный размер формулы.");
            using (var bytes = new MemoryStream())
            using (var writer = new BinaryWriter(bytes))
            {
                int units = 2540;
                while (Math.Max(x,y) * (double)units / 2540 > 32767 && units > 1) units /= 2;
                ushort[] header = { 0xcdd7, 0x9ac6, 0, 0, 0, (ushort)Math.Round(x * (double)units/2540),
                    (ushort)Math.Round(y * (double)units/2540), (ushort)units, 0, 0 };
                ushort sum = 0;
                foreach (ushort value in header) { writer.Write(value); sum ^= value; }
                writer.Write(sum);
                writer.Write(wmf);
                return bytes.ToArray();
            }
        }

        // Work only with the selected shape's flat OPC fragment. Retain the
        // surrounding paragraph, its tabs, bookmarks, number and field codes.
        static XmlDocument ObjectXml(Word.InlineShape shape)
        {
            var xml = new XmlDocument { XmlResolver = null, PreserveWhitespace = true };
            xml.LoadXml(shape.Range.WordOpenXML);
            if (xml.GetElementsByTagName("OLEObject", Office).Count == 1 &&
                xml.GetElementsByTagName("shape", Vml).Count == 1 &&
                xml.GetElementsByTagName("object", WordXml).Count == 1) return xml;

            // Ask Word to serialize the object outside its original paragraph.
            var scratch = shape.Application.Documents.Add(Visible: false);
            try
            {
                scratch.Range(0,0).FormattedText = shape.Range.FormattedText;
                if (scratch.InlineShapes.Count != 1)
                    throw new InvalidOperationException("Word не смог извлечь встроенную формулу.");
                xml.LoadXml(scratch.InlineShapes[1].Range.WordOpenXML);
                return xml;
            }
            finally { ((Word._Document)scratch).Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
        }

        static string ConvertXml(Word.InlineShape shape, bool toIndex, Converter converter)
        {
            var xml = ObjectXml(shape);
            var ole = Only(xml, "OLEObject", Office);
            var vml = Only(xml, "shape", Vml);
            var obj = Only(xml, "object", WordXml);
            XmlElement binary = null, image = null;
            foreach (XmlElement part in xml.GetElementsByTagName("part", Package))
            {
                string name = part.GetAttribute("name", Package);
                if (name.StartsWith("/word/embeddings/", StringComparison.Ordinal) && binary == null)
                    binary = part["binaryData", Package];
                if (name.StartsWith("/word/media/", StringComparison.Ordinal) && image == null)
                    image = part["binaryData", Package];
            }
            if (binary == null || image == null || binary.InnerText.Length > 6 * 1024 * 1024)
                throw new InvalidOperationException("Не удалось прочитать встроенную формулу или ее изображение.");

            var result = converter.Convert(Convert.FromBase64String(binary.InnerText));
            binary.InnerText = Convert.ToBase64String(result.Storage);
            image.InnerText = Convert.ToBase64String(Apply(result, toIndex, obj, ole, vml));
            var picturePart = (XmlElement)image.ParentNode;
            picturePart.SetAttribute("contentType", Package, "image/x-wmf");
            string old = picturePart.GetAttribute("name", Package);
            string updated = Path.ChangeExtension(old, ".wmf");
            picturePart.SetAttribute("name", Package, updated);
            foreach (XmlElement rel in xml.GetElementsByTagName("Relationship",
                "http://schemas.openxmlformats.org/package/2006/relationships"))
                if (rel.GetAttribute("Target") == old.Substring(6)) rel.SetAttribute("Target", updated.Substring(6));
            return xml.OuterXml;
        }

        static byte[] Apply(Result result, bool toIndex, XmlElement obj, XmlElement ole, XmlElement vml)
        {
            int x = result.X, y = result.Y, baseline;
            byte[] picture = Picture(result.Wmf, !toIndex, ref x, ref y, out baseline);
            var xml = obj.OwnerDocument;
            ole.SetAttribute("ProgID", toIndex ? Index : MathType);
            double width = x * 72.0 / 2540, height = y * 72.0 / 2540;
            vml.SetAttribute("style", String.Format(CultureInfo.InvariantCulture,
                "width:{0:0.##}pt;height:{1:0.##}pt", width, height));
            obj.SetAttribute("dxaOrig", WordXml, Math.Round(width*20).ToString(CultureInfo.InvariantCulture));
            obj.SetAttribute("dyaOrig", WordXml, Math.Round(height*20).ToString(CultureInfo.InvariantCulture));
            var run = obj.ParentNode;
            var props = run["rPr", WordXml] ?? (XmlElement)run.PrependChild(xml.CreateElement("w","rPr",WordXml));
            var position = props["position", WordXml] ?? (XmlElement)props.AppendChild(xml.CreateElement("w","position",WordXml));
            position.SetAttribute("val", WordXml, baseline.ToString(CultureInfo.InvariantCulture));
            return picture;
        }

        static Word.InlineShape Replace(Word.InlineShape shape, bool toIndex, Converter converter)
        {
            // Without the MathType server Word may report an empty ProgID.
            // The converter also checks the actual class in the OLE storage.
            if (!Is(shape, toIndex && !converter.Resize ? MathType : Index) &&
                !(toIndex && !converter.Resize && shape.Type == Word.WdInlineShapeType.wdInlineShapeEmbeddedOLEObject &&
                  String.IsNullOrEmpty(shape.OLEFormat.ProgID)))
                throw new InvalidOperationException(toIndex ? "Выделите встроенную формулу MathType." : "Выделите формулу index.");
            var range = shape.Range;
            var doc = range.Document;
            if (doc.TrackRevisions || doc.ReadOnly || doc.ProtectionType != Word.WdProtectionType.wdNoProtection)
                throw new InvalidOperationException("Для преобразования нужен доступный для правки документ без записи исправлений.");
            int start = range.Start, end = range.End;
            // FormattedText can grow the next bookmark backwards across
            // the new EMBED field if there is no intervening tab.
            var adjacent = new List<Tuple<string,int,int>>();
            foreach (Word.Bookmark bookmark in range.Paragraphs.First.Range.Bookmarks)
                if (bookmark.Start == end || bookmark.End == start ||
                    (bookmark.Start == start && bookmark.End == end))
                    adjacent.Add(Tuple.Create(bookmark.Name, bookmark.Start, bookmark.End));
            string xml = ConvertXml(shape, toIndex, converter);
            // InsertXML includes the terminating paragraph mark. Import into a
            // scratch document, then move only the verified inline object.
            var scratch = doc.Application.Documents.Add(Visible: false);
            try
            {
                scratch.Range(0,0).InsertXML(xml);
                var shapes = scratch.InlineShapes;
                if (shapes.Count != 1 || !Is(shapes[1], toIndex ? Index : MathType))
                    throw new InvalidOperationException("Word не принял преобразованную формулу.");
                range.FormattedText = shapes[1].Range.FormattedText;
            }
            finally { ((Word._Document)scratch).Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
            foreach (Word.InlineShape result in doc.Range(start, start).Paragraphs.First.Range.InlineShapes)
            {
                if (result.Range.Start != start || !Is(result, toIndex ? Index : MathType)) continue;
                int shift = result.Range.End - end;
                foreach (var b in adjacent)
                    doc.Bookmarks.Add(b.Item1, doc.Range(b.Item2 >= end ? b.Item2 + shift : b.Item2,
                                                       b.Item3 >= end ? b.Item3 + shift : b.Item3));
                return result;
            }
            throw new InvalidOperationException("Word не подтвердил замену объекта. Проверьте формулу и отмените замену через Ctrl+Z.");
        }

        internal static void Open(Word.Range range, bool toIndex)
        {
            if (range.InlineShapes.Count != 1) throw new InvalidOperationException("Выделите одну формулу в основном тексте.");
            var shape = range.InlineShapes[1];
            if (Is(shape, toIndex ? Index : MathType))
            {
                shape.Select();
                shape.OLEFormat.DoVerb(0);
                return;
            }
            Word.InlineShape result;
            var undo = range.Application.UndoRecord;
            undo.StartCustomRecord(toIndex ? "MathType → index" : "index → MathType");
            try
            {
                using (var converter = new Converter(toIndex))
                    result = Replace(shape, toIndex, converter);
            }
            finally { undo.EndCustomRecord(); }
            result.Select();
            result.OLEFormat.DoVerb(0);
        }

        internal static void Export(Word.Document source, IWin32Window owner, bool toIndex)
        {
            string editor = toIndex ? "index" : "MathType";
            using (var dialog = new SaveFileDialog { Filter = "Документ Word (*.docx)|*.docx", OverwritePrompt = false,
                Title = "Сохранить как — " + editor, FileName = Path.GetFileNameWithoutExtension(source.Name) + " — " + editor + ".docx" })
            {
                if (dialog.ShowDialog(owner) != DialogResult.OK) return;
                string warning = null;
                int count = 0;
                try
                {
                    using (var window = new ExportProgress(editor))
                        if (!window.Run(owner, report => count = SaveCopy(source, dialog.FileName, toIndex, out warning, report))) return;
                }
                catch (ConversionFailure error)
                {
                    ShowFailure(owner, source, toIndex, error);
                    return;
                }
                MessageBox.Show(owner, "Формул преобразовано в " + editor + " — " + count + ".\n" +
                                warning + dialog.FileName, "Сохранить как — " + editor, MessageBoxButtons.OK,
                                warning == null ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
        }

        internal static int ExportCopy(Word.Document source, string destination, bool toIndex)
        {
            string warning;
            return SaveCopy(source, destination, toIndex, out warning, delegate { });
        }

        static int SaveCopy(Word.Document source, string destination, bool toIndex, out string warning, Action<int,int,string> progress)
        {
            warning = null;
            if (!source.Saved || !File.Exists(source.FullName) || !source.Name.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Сначала сохраните исходный документ как локальный DOCX.");
            if (!destination.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Выберите имя с расширением .docx.");
            if (File.Exists(destination)) throw new InvalidOperationException("Выберите новое имя копии. Существующий файл сохранен.");
            string temp = Path.Combine(Path.GetDirectoryName(destination), "index-" + Guid.NewGuid().ToString("N") + ".docx");
            int count = 0;
            if (source.TrackRevisions || source.ProtectionType != Word.WdProtectionType.wdNoProtection)
                throw new InvalidOperationException("Для преобразования нужен документ без защиты и записи исправлений.");
            var app = source.Application;
            bool updating = app.ScreenUpdating;
            try
            {
                progress(0, 0, "Подготовка копии…");
                File.Copy(source.FullName, temp);
                string pattern;
                int? converted = ConvertPackage(temp, toIndex, progress, out pattern);
                app.ScreenUpdating = false;
                progress(0, 0, "Открытие копии в Word…");
                Word.Document copy = app.Documents.Open(temp, ReadOnly: false, AddToRecentFiles: false, Visible: false);
                try
                {
                    count = converted ?? ReplaceInWord(copy, toIndex, progress);
                    if (pattern != null)
                    {
                        progress(count, count, "Сохранение копии…");
                        Numbers.Format(copy.Content, pattern, 0);
                        MathTypeNumbers.ClearProperties(copy);
                        copy.Save();
                    }
                    else if (toIndex)
                    {
                        // Keep a complete DOCX before editing nested fields. Closing
                        // without saving discards every partial numbering change.
                        if (!converted.HasValue) copy.Save();
                        string step = null;
                        try
                        {
                            if (!MathTypeNumbers.Import(copy, value => { step = value; progress(count, count, value); }))
                                warning = "Из-за настроек разделов номера и ссылки оставлены в формате MathType.\n";
                        }
                        catch (COMException ex)
                        {
                            warning = step + ". " + ex.Message + " (0x" + ex.ErrorCode.ToString("X8") +
                                ").\nФормулы сохранены. Номера и ссылки оставлены в формате MathType.\n";
                        }
                        if (warning == null && !copy.Saved) copy.Save();
                    }
                    else
                    {
                        MathTypeNumbers.Convert(copy, value => progress(count, count, value));
                        copy.Save();
                    }
                }
                finally { ((Word._Document)copy).Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                progress(0, 0, "Завершение сохранения…");
                File.Move(temp, destination);
            }
            finally
            {
                try { app.ScreenUpdating = updating; }
                finally { if (File.Exists(temp)) File.Delete(temp); }
            }
            return count;
        }

        static int ReplaceInWord(Word.Document copy, bool toIndex, Action<int,int,string> progress)
        {
            var pending = new List<Word.InlineShape>();
            foreach (Word.InlineShape shape in copy.InlineShapes)
            {
                if (!Is(shape, toIndex ? MathType : Index))
                {
                    if (!toIndex || shape.Type != Word.WdInlineShapeType.wdInlineShapeEmbeddedOLEObject ||
                        !String.IsNullOrEmpty(shape.OLEFormat.ProgID)) continue;
                    if (Only(ObjectXml(shape), "OLEObject", Office).GetAttribute("ProgID") != MathType) continue;
                }
                pending.Add(shape);
            }
            progress(0, pending.Count, null);
            if (pending.Count == 0) return 0;
            using (var converter = new Converter(toIndex))
            {
                for (int i = pending.Count - 1; i >= 0; --i)
                {
                    try { Replace(pending[i], toIndex, converter); }
                    catch (Exception ex) { throw new ConversionFailure(i + 1, ex); }
                    progress(pending.Count - i, pending.Count, null);
                }
            }
            return pending.Count;
        }
    }
}
