using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace IndexWord
{
    internal static partial class MathTypeNumbers
    {
        const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        // Only replace complete, unambiguous groups of sibling runs. In
        // particular do not swallow proofing marks, revisions or other bookmarks.
        sealed class Button
        {
            internal XmlElement First, Last, Start, End;
            internal string Name, Identity, Value;
            internal int Id;

            internal bool Check()
            {
                if (First.ParentNode != Last.ParentNode || First.ParentNode.LocalName != "p") return false;
                for (XmlNode node = First; node != null; node = node.NextSibling)
                {
                    if (node.NamespaceURI != W) return false;
                    switch (node.LocalName)
                    {
                        case "bookmarkStart":
                            if (Start != null) return false;
                            Start = (XmlElement)node;
                            Name = Start.GetAttribute("name", W);
                            if (!Regex.IsMatch(Name, @"^ZEqnNum\d+$", Options)) return false;
                            break;
                        case "bookmarkEnd":
                            if (End != null) return false;
                            End = (XmlElement)node;
                            if (Start == null || Start.GetAttribute("id", W) != End.GetAttribute("id", W)) return false;
                            break;
                        case "fldSimple":
                            foreach (XmlNode child in node.ChildNodes)
                                if (!PlainRun(child)) return false;
                            break;
                        default:
                            if (!PlainRun(node)) return false;
                            break;
                    }
                    if (node == Last) return (Start == null) == (End == null);
                }
                return false;
            }

            static bool PlainRun(XmlNode run)
            {
                if (run.NamespaceURI != W || run.LocalName != "r") return false;
                int count = 0;
                foreach (XmlNode child in run.ChildNodes)
                {
                    if (child.NamespaceURI != W) return false;
                    if (child.LocalName == "rPr") continue;
                    if (child.LocalName != "fldChar" && child.LocalName != "instrText") return false;
                    ++count;
                }
                return count == 1;
            }

            XmlElement Element(string name)
            {
                return First.OwnerDocument.CreateElement("w", name, W);
            }

            void Run(string kind, string text)
            {
                XmlElement run = Element("r"), content = Element(kind);
                if (kind == "fldChar") content.SetAttribute("fldCharType", W, text);
                else
                {
                    content.InnerText = text;
                    if (kind == "instrText") content.SetAttribute("xml:space", "preserve");
                }
                run.AppendChild(content);
                First.ParentNode.InsertBefore(run, First);
            }

            // Nested results inside an instruction use instrText, not w:t.
            // ImportPlan only accepts a continuous sequence starting at 1.1.1.
            void Field(Numbers.Code code, string ordinal, bool nested)
            {
                Run("fldChar", "begin");
                string[] chunks = (" " + code.Text + " ").Split('◊');
                for (int i = 0; i < chunks.Length; ++i)
                {
                    if (i > 0) Field(code.Parts[i - 1], ordinal, true);
                    if (chunks[i].Length != 0) Run("instrText", chunks[i]);
                }
                Run("fldChar", "separate");
                if (!nested) Run("t", Value);
                else Run("instrText", code.Text == "SEQ IndexEquation" ? ordinal : code.Text.StartsWith("=") ? "1" : "0");
                Run("fldChar", "end");
            }

            void Bookmark(bool start)
            {
                var tag = Element(start ? "bookmarkStart" : "bookmarkEnd");
                tag.SetAttribute("id", W, Id.ToString(CultureInfo.InvariantCulture));
                if (start) tag.SetAttribute("name", W, Identity);
                First.ParentNode.InsertBefore(tag, First);
            }

            internal void Replace(Numbers.Code code, string ordinal)
            {
                var parent = First.ParentNode;
                if (Start != null)
                {
                    parent.InsertBefore(Start.CloneNode(true), First);
                    Bookmark(true);
                }
                if (code != null) Field(code, ordinal, false);
                if (End != null)
                {
                    Bookmark(false);
                    parent.InsertBefore(End.CloneNode(true), First);
                }
                var stop = Last.NextSibling;
                for (XmlNode run = First; run != stop; )
                {
                    var next = run.NextSibling;
                    parent.RemoveChild(run);
                    run = next;
                }
            }
        }

        // Returning null leaves all fields intact for the Word importer.
        internal static string ImportXml(XmlDocument xml)
        {
            var ns = new XmlNamespaceManager(xml.NameTable);
            ns.AddNamespace("w", W);
            ns.AddNamespace("o", "urn:schemas-microsoft-com:office:office");
            if (xml.SelectSingleNode("//w:txbxContent|//w:del|//w:moveFrom|//w:ins", ns) != null) return null;
            var plan = new ImportPlan<Button>();
            var raw = new StringBuilder();
            int depth = 0, id = 0;
            Button button = null;
            foreach (XmlElement element in xml.SelectNodes("//w:fldChar|//w:instrText|//w:fldSimple|//w:bookmarkStart", ns))
            {
                if (element.HasAttribute("fldLock", W)) return null;
                if (element.LocalName == "bookmarkStart")
                {
                    int key;
                    if (!Int32.TryParse(element.GetAttribute("id", W), out key) || key > 1000000000) return null;
                    id = Math.Max(id, key);
                    continue;
                }
                if (element.LocalName == "fldSimple")
                {
                    if (depth == 0)
                    {
                        string simple = element.GetAttribute("instr", W);
                        if (Counter.IsMatch(simple) || MathType.IsMatch(simple) || IsButton(Normalise(simple))) return null;
                        continue;
                    }
                    raw.Append('\x13').Append(element.GetAttribute("instr", W)).Append('\x15');
                    continue;
                }
                if (element.LocalName == "instrText")
                {
                    if (element.ParentNode.ParentNode.LocalName != "fldSimple") raw.Append(element.InnerText);
                    continue;
                }
                switch (element.GetAttribute("fldCharType", W))
                {
                    case "begin":
                        if (depth++ == 0)
                        {
                            raw.Clear();
                            button = new Button { First = (XmlElement)element.ParentNode };
                        }
                        else raw.Append('\x13');
                        break;
                    case "separate": raw.Append('\x14'); break;
                    case "end":
                        if (--depth < 0) return null;
                        if (depth != 0) { raw.Append('\x15'); break; }
                        string instructions = raw.ToString();
                        string code = Normalise(instructions);
                        if (Counter.IsMatch(instructions)) return null;
                        if (!IsButton(code))
                        {
                            if (MathType.IsMatch(instructions)) return null;
                            break;
                        }
                        button.Last = (XmlElement)element.ParentNode;
                        if (!button.Check() || !plan.Add(button, code, instructions) ||
                            plan.boundaries.Count != 0 || plan.custom.Count != 0) return null;
                        break;
                    default: return null;
                }
            }
            if (depth != 0 || plan.pattern == null) return null;
            var names = new Dictionary<string,Button>(StringComparer.OrdinalIgnoreCase);
            foreach (var marker in plan.markers) if (marker.Start != null) return null;
            foreach (var number in plan.numbers)
            {
                if (number.Start == null) continue;
                if (names.ContainsKey(number.Name)) return null;
                bool display = number.First.ParentNode.SelectSingleNode(
                    ".//w:object/o:OLEObject[@ProgID='Equation.index.1' or @ProgID='Equation.DSMT4']", ns) != null;
                number.Identity = (display ? "IndexEqF" : "IndexEq") + Guid.NewGuid().ToString("N");
                number.Id = ++id;
                names.Add(number.Name, number);
            }
            foreach (var link in plan.links)
                if (link.Key.Start != null || !names.ContainsKey(link.Value)) return null;

            // All validation precedes the first mutation. Forward REF targets
            // are known before we start replacing the buttons.
            foreach (var marker in plan.markers) marker.Replace(null, null);
            int next = 0;
            var template = Numbers.Number(plan.pattern);
            foreach (var number in plan.numbers)
            {
                string ordinal = (++next).ToString(CultureInfo.InvariantCulture);
                number.Value = plan.pattern.Replace("{c}", "1").Replace("{s}", "1").Replace("{n}", ordinal);
                number.Replace(template, ordinal);
            }
            foreach (var link in plan.links)
            {
                var target = names[link.Value];
                link.Key.Value = target.Value;
                link.Key.Replace(new Numbers.Code("REF " + target.Identity + @" \h"), null);
            }
            return plan.pattern;
        }
    }
}
