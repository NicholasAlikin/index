using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace IndexWord
{
    // A name belongs to the same bookmark as REF. Editing or disabling tags
    // never changes the field code, the displayed number or an incoming link.
    internal static class Tags
    {
        const string Mode = "IndexEquationTags";
        const string Prefix = "IndexTag_";
        internal const int Limit = 48;
        static readonly Regex Allowed = new Regex(@"\A[\p{L}0-9][\p{L}0-9:_.-]*\z");

        static Word.Variable Find(Word.Document doc, string key)
        {
            foreach (Word.Variable v in doc.Variables)
                if (String.Equals(v.Name, key, StringComparison.OrdinalIgnoreCase)) return v;
            return null;
        }

        static void Set(Word.Document doc, string key, string value)
        {
            Word.Variable v = Find(doc, key);
            if (v == null && value != null) doc.Variables.Add(key, value);
            else if (v == null) return;
            else if (value == null) v.Delete();
            else if (v.Value == value) return;
            else v.Value = value;
            doc.Saved = false;
        }

        internal static bool Enabled(Word.Document doc)
        {
            var v = Find(doc, Mode);
            return v != null && v.Value == "1";
        }

        internal static void Enable(Word.Document doc, bool enabled)
        {
            Set(doc, Mode, enabled ? "1" : null);
        }

        internal static bool Valid(string value)
        {
            return !String.IsNullOrEmpty(value) && value.Length <= Limit && Allowed.IsMatch(value);
        }

        internal static Dictionary<string, string> Read(Word.Document doc)
        {
            var tags = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (Word.Variable v in doc.Variables)
            {
                if (!v.Name.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase)) continue;
                string name = v.Name.Substring(Prefix.Length);
                if (Valid(v.Value) && doc.Bookmarks.Exists(name)) tags[name] = v.Value;
            }
            return tags;
        }

        internal static string For(Word.Field field, Dictionary<string, string> tags)
        {
            if (tags == null || tags.Count == 0) return "";
            string name = Numbers.Identity(field, false), tag;
            return name != null && tags.TryGetValue(name, out tag) ? tag : "";
        }

        internal static string Suggest(HashSet<string> used)
        {
            int n = 1;
            while (used.Contains("eq:" + n)) ++n;
            return "eq:" + n;
        }

        internal static void Assign(Word.Field field, string tag)
        {
            Word.Document doc = field.Result.Document;
            if (!Enabled(doc) || !Numbers.IsNumber(field) || !Valid(tag))
                throw new InvalidOperationException("Проверьте номер формулы и тег.");
            var tags = Read(doc);
            string id = Numbers.Identity(field, false);
            if (id != null) tags.Remove(id);
            if (new HashSet<string>(tags.Values, StringComparer.OrdinalIgnoreCase).Contains(tag))
                throw new InvalidOperationException("Этот тег уже занят другой формулой.");
            Set(doc, Prefix + (id ?? Numbers.Identity(field, true)), tag);
        }
    }
}
