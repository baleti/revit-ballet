using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;

namespace RevitBalletInstaller
{
    public partial class BalletInstaller
    {
        /// <summary>
        /// CommandIds of Revit Ballet commands and shortcuts that existed in earlier versions and no longer do (taken from the history of
        /// revit-ballet.addin and KeyboardShortcuts-custom.xml, minus everything current). An upgrade removes their entries from the user's
        /// KeyboardShortcuts.xml, so old versions do not leave dead shortcuts behind. Only these ids are touched; every other entry stays.
        /// </summary>
        private static readonly string[] RetiredCommandIds =
        {
            "1122f53e-a176-46d3-bde9-f88ba550e792",
            "11ba2669-8553-4c1e-9102-6ea40cc495a7",
            "3c8e2f9a-7d4b-4e1a-9f8e-4c2d1a7b3e9f",
            "4b9e7a3f-2d6c-4e1a-8b9e-3f7d2a4c1e8f",
            "6d9f2a3e-7c4b-4e1a-8d9f-3c2e4b7a9d1f",
            "7a900755-ca93-4173-9bf6-3d59e06384fb",
            "8e2f9a4b-7c3d-4a6e-9f8e-1d2c4b7a9e3f",
            "9f3a7e2b-6d4c-4a1e-8f9e-3c2d4a7b1e9f",
            "ba55743a-9c5c-4911-becb-0bac54b6bde3",
            "ba99a07d-da3f-4038-91c1-0b62ea28480c",
            "ddf2704f-de95-442b-b0d1-6960a3df8186"
        };

        private void RemoveRetiredShortcuts(RevitInstallation installation, bool quietMode)
        {
            try
            {
                string kbPath = Path.Combine(installation.RevitDataPath, "KeyboardShortcuts.xml");
                if (!File.Exists(kbPath)) return;
                var doc = XDocument.Load(kbPath);
                var root = doc.Element("Shortcuts");
                if (root == null) return;
                var retired = new System.Collections.Generic.HashSet<string>(RetiredCommandIds, StringComparer.OrdinalIgnoreCase);
                var dead = root.Descendants("ShortcutItem").Where(e => retired.Contains((string)e.Attribute("CommandId") ?? "")).ToList();
                if (dead.Count == 0) return;
                foreach (var e in dead) e.Remove();
                doc.Save(kbPath);
                Log(2, $"Removed {dead.Count} retired Revit Ballet shortcut(s) from Revit {installation.Year}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Warning: could not clean retired shortcuts for Revit {installation.Year}: {ex.Message}");
            }
        }
    }
}
