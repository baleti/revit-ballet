using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Xml.Linq;

namespace RevitBalletRemote
{
    /// <summary>One key sequence and what it runs: a Revit command by its internal id ("ID_EDIT_TYPE"), or one of our add-in commands by class name.</summary>
    internal sealed class Shortcut
    {
        public string Sequence;          // "FS", "WD": letters and digits as typed, upper case
        public string Command;           // internal id, or class name
        public bool Revit;               // true: posted Revit command; false: add-in command
    }

    /// <summary>
    /// The key sequences of Revit Ballet's own commands (KeyboardShortcuts-custom.xml + the add-in manifest), carried out by the launcher (the file ships inside
    /// the program, so there is one source). Only plain letter/digit/bracket sequences are used: entries with Ctrl/Alt, Fn keys or the backtick are left to
    /// Revit or to the pickers.
    /// </summary>
    internal sealed class ShortcutTable
    {
        private readonly Dictionary<string, Shortcut> exact = new Dictionary<string, Shortcut>(StringComparer.Ordinal);
        private readonly HashSet<string> prefixes = new HashSet<string>(StringComparer.Ordinal);   // every proper prefix of every sequence
        private readonly HashSet<string> ambiguous = new HashSet<string>(StringComparer.Ordinal);
        public int Count { get { return exact.Count; } }

        public static ShortcutTable LoadEmbedded()
        {
            var t = new ShortcutTable();
            string shortcuts = Resource("KeyboardShortcuts.xml"), manifest = Resource("revit-ballet.addin");
            if (shortcuts != null && manifest != null) t.Parse(shortcuts, manifest);
            return t;
        }

        private static string Resource(string name)
        {
            using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
            {
                if (s == null) return null;
                using (var r = new StreamReader(s)) return r.ReadToEnd();
            }
        }

        /// <summary>The manifest says which add-in id is which command class; the shortcut file says which keys go with which id.</summary>
        public void Parse(string xml, string addinManifest)
        {
            var classOf = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var a in XDocument.Parse(addinManifest).Descendants("AddIn"))
            {
                string id = (string)a.Element("AddInId"), cls = (string)a.Element("FullClassName");
                if (id != null && cls != null) classOf[id.Trim()] = cls.Substring(cls.LastIndexOf('.') + 1);
            }
            Parse(xml, classOf);
        }

        private void Parse(string xml, Dictionary<string, string> classOf)
        {
            // the file is a list of ShortcutItem lines without a root element (the installer merges it into Revit's own file)
            int decl = xml.IndexOf("?>", StringComparison.Ordinal);
            if (xml.TrimStart().StartsWith("<?xml", StringComparison.Ordinal) && decl >= 0) xml = xml.Substring(decl + 2);
            var doc = XDocument.Parse("<items>" + xml + "</items>");
            foreach (var item in doc.Descendants("ShortcutItem"))
            {
                string id = (string)item.Attribute("CommandId"), name = (string)item.Attribute("CommandName"), keys = (string)item.Attribute("Shortcuts");
                if (keys == null) continue;
                // Only Revit Ballet's own commands: a shortcut for one of Revit's built-in commands is the user's own business and stays with Revit.
                string command; bool revit = false;
                if (name != null && name.Contains(":")) command = name.Substring(name.LastIndexOf(':') + 1).Trim();   // External Tools:<class>
                else if (id != null && classOf.TryGetValue(id, out command)) { }
                else continue;
                if (command == "InvokeAddinCommand" || command == "InvokeRevitCommand") continue;                      // the pickers have their own keys
                foreach (var alt in keys.Split('#'))
                {
                    var seq = alt.Trim().ToUpperInvariant();
                    if (!IsPlain(seq)) continue;
                    Shortcut other;
                    if (exact.TryGetValue(seq, out other)) { if (other.Command != command) ambiguous.Add(seq); continue; }
                    exact[seq] = new Shortcut { Sequence = seq, Command = command, Revit = revit };
                }
            }
            // one sequence for several commands ("FS" finishes whatever sketch is open): which one applies depends on Revit's mode, so Revit keeps deciding those
            foreach (var seq in ambiguous) exact.Remove(seq);
            foreach (var seq in exact.Keys)
                for (int n = 1; n < seq.Length; n++) prefixes.Add(seq.Substring(0, n));
        }

        public static bool IsPlainChar(char c) { return (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '[' || c == ']'; }

        private static bool IsPlain(string seq)
        {
            if (seq.Length == 0 || seq.Contains("+") || seq.StartsWith("FN")) return false;
            foreach (char c in seq) if (!IsPlainChar(c)) return false;
            return true;
        }

        /// <summary>Is the typed text the start of a sequence, or a whole one?</summary>
        public bool IsPrefixOrExact(string typed) { return prefixes.Contains(typed) || exact.ContainsKey(typed); }
        public bool IsPrefix(string typed) { return prefixes.Contains(typed); }
        public Shortcut Find(string typed) { Shortcut s; return exact.TryGetValue(typed, out s) ? s : null; }
    }
}
