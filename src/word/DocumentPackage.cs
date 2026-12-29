using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Packaging;
using System.Xml;
using Opc = System.IO.Packaging.Package;

namespace IndexWord
{
    internal static partial class MathTypeExchange
    {
        const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        sealed class Embedded
        {
            internal XmlElement Object, Ole, Shape, Image;
            internal PackagePart Storage;
        }

        static bool InMainText(XmlElement obj)
        {
            for (var parent = obj.ParentNode; parent != null; parent = parent.ParentNode)
            {
                if (parent.NamespaceURI != WordXml) continue;
                switch (parent.LocalName)
                {
                    case "body": return true;
                    case "txbxContent": case "del": case "moveFrom": return false;
                }
            }
            return false;
        }

        static PackagePart Related(PackagePart part, XmlElement element, string type)
        {
            var id = element.GetAttribute("id", Relationships);
            if (id.Length == 0 || !part.RelationshipExists(id)) return null;
            var rel = part.GetRelationship(id);
            if (rel.TargetMode != TargetMode.Internal || rel.RelationshipType != Relationships + "/" + type) return null;
            return part.Package.GetPart(PackUriHelper.ResolvePartUri(part.Uri, rel.TargetUri));
        }

        static XmlDocument ReadXml(PackagePart part)
        {
            var xml = new XmlDocument { XmlResolver = null, PreserveWhitespace = true };
            using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
            using (var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit }))
                xml.Load(reader);
            return xml;
        }

        static void WritePart(PackagePart part, byte[] bytes)
        {
            using (var stream = part.GetStream(FileMode.Create, FileAccess.Write))
                stream.Write(bytes, 0, bytes.Length);
        }

        // Validate the entire set before changing anything. For nonstandard
        // layouts Word can still extract each object as a flat OPC fragment.
        static int? ConvertPackage(string path, bool toIndex, Action<int,int,string> progress, out string pattern)
        {
            pattern = null;
            using (var file = Opc.Open(path, FileMode.Open, FileAccess.ReadWrite))
            {
                var uri = new Uri("/word/document.xml", UriKind.Relative);
                if (!file.PartExists(uri)) return null;
                var main = file.GetPart(uri);
                var xml = ReadXml(main);
                if (xml.DocumentElement.NamespaceURI != WordXml) return null;
                var items = new List<Embedded>();
                var targets = new HashSet<Uri>();
                foreach (XmlElement ole in xml.GetElementsByTagName("OLEObject", Office))
                {
                    if (!String.Equals(ole.GetAttribute("ProgID"), toIndex ? MathType : Index, StringComparison.OrdinalIgnoreCase)
                        || ole.GetAttribute("Type") != "Embed" || !InMainText(ole)) continue;
                    var obj = (XmlElement)ole.ParentNode;
                    if (obj.LocalName != "object" || obj.NamespaceURI != WordXml) continue;
                    var shape = obj["shape", Vml];
                    var image = shape == null ? null : shape["imagedata", Vml];
                    if (image == null || obj.ParentNode.LocalName != "r" || shape.GetAttribute("style").Contains("position:absolute"))
                        return null;
                    var storage = Related(main, ole, "oleObject");
                    if (storage == null || !storage.Uri.OriginalString.StartsWith("/word/embeddings/", StringComparison.Ordinal)
                        || !targets.Add(storage.Uri) || Related(main, image, "image") == null) return null;
                    items.Add(new Embedded { Object = obj, Ole = ole, Image = image, Shape = shape, Storage = storage });
                }
                if (items.Count == 0) return 0;
                progress(0, items.Count, null);
                var buffer = new byte[8192];
                using (var converter = new Converter(toIndex))
                {
                    int done = 0;
                    foreach (var item in items)
                    {
                        try
                        {
                            Result result;
                            using (var stream = item.Storage.GetStream(FileMode.Open, FileAccess.Read))
                            using (var data = new MemoryStream())
                            {
                                int n;
                                while ((n = stream.Read(buffer, 0, buffer.Length)) != 0)
                                {
                                    if (data.Length + n > Limit) throw new InvalidDataException("Слишком большой объект OLE.");
                                    data.Write(buffer, 0, n);
                                }
                                result = converter.Convert(data.ToArray());
                            }
                            var picture = Apply(result, toIndex, item.Object, item.Ole, item.Shape);
                            WritePart(item.Storage, result.Storage);
                            // Several shapes, including unrelated objects, can share
                            // a single preview. Never overwrite the original image.
                            var target = new Uri("media/index-" + Guid.NewGuid().ToString("N") + ".wmf", UriKind.Relative);
                            var preview = file.CreatePart(PackUriHelper.ResolvePartUri(uri, target), "image/x-wmf", CompressionOption.Normal);
                            WritePart(preview, picture);
                            var rel = main.CreateRelationship(target, TargetMode.Internal, Relationships + "/image");
                            item.Image.SetAttribute("id", Relationships, rel.Id);
                        }
                        catch (Exception ex)
                        {
                            throw new InvalidOperationException("Формула № " + (done + 1) + ". " + ex.Message, ex);
                        }
                        progress(++done, items.Count, null);
                    }
                }
                if (toIndex)
                {
                    progress(items.Count, items.Count, "Перенос номеров и ссылок…");
                    pattern = MathTypeNumbers.ImportXml(xml);
                }
                using (var stream = main.GetStream(FileMode.Create, FileAccess.Write)) xml.Save(stream);
                return items.Count;
            }
        }
    }
}
