using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Media;

namespace RevitBallet.Commands.GridUi
{
    /// <summary>Colours of the grid, one palette per theme. Dark is the default; light follows the same roles.</summary>
    internal sealed class GridTheme
    {
        public Brush Surface, SurfaceAlt, Header, Text, TextDim, TextFaint, Primary, Selection, SelectionCell, Outline, Editable, EditableHeader, Danger, Scrim;
        public Pen OutlinePen, CursorPen;

        static Brush B(string hex) { var b = new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex)); b.Freeze(); return b; }

        static GridTheme Make(string surface, string alt, string header, string text, string dim, string faint, string primary, string selection, string cell, string outline, string editable, string danger)
        {
            var t = new GridTheme
            {
                Surface = B(surface), SurfaceAlt = B(alt), Header = B(header), Text = B(text), TextDim = B(dim), TextFaint = B(faint),
                Primary = B(primary), Selection = B(selection), SelectionCell = B(cell), Outline = B(outline), Editable = B(editable),
                EditableHeader = B(editable), Danger = B(danger), Scrim = B("#99000000")
            };
            t.OutlinePen = new Pen(t.Outline, 1); t.OutlinePen.Freeze();
            t.CursorPen = new Pen(t.Primary, 1.5); t.CursorPen.Freeze();
            return t;
        }

        public static readonly GridTheme Dark = Make("#201a17", "#261f1b", "#2c2420", "#ece0da", "#d6c3b7", "#8f8077", "#ffb77f", "#4a3526", "#5a3f2a", "#51443b", "#a5d6a7", "#ffb4ab");
        public static readonly GridTheme Light = Make("#fffbff", "#f7f0ed", "#efe7e2", "#201a17", "#51443b", "#8f8077", "#8f4c00", "#ffdcc2", "#ffc89a", "#d6c3b7", "#1b6d2f", "#ba1a1a");

        /// <summary>The theme named by the setting: dark, light or auto (Windows apps theme).</summary>
        public static GridTheme For(string setting)
        {
            switch ((setting ?? "").Trim().ToLowerInvariant())
            {
                case "light": return Light;
                case "auto": return WindowsUsesLightApps() ? Light : Dark;
                default: return Dark;
            }
        }

        static bool WindowsUsesLightApps()
        {
            try
            {
                using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                {
                    object v = k == null ? null : k.GetValue("AppsUseLightTheme");
                    return v is int && (int)v != 0;
                }
            }
            catch { return false; }
        }
    }

    /// <summary>The monospace face the grid draws with: JetBrains Mono (embedded), else Consolas, else whatever WPF resolves.</summary>
    internal sealed class GridFont
    {
        public readonly GlyphTypeface Glyphs;
        public readonly Dictionary<char, ushort> Map;
        public readonly double AdvanceEm;
        public readonly Typeface Fallback = new Typeface("Segoe UI");
        public readonly string Name;

        static GridFont shared;
        public static GridFont Shared { get { return shared ?? (shared = new GridFont()); } }

        GridFont()
        {
            GlyphTypeface gt = null; string name = null;
            try
            {
                string dir = Path.Combine(PathHelper.RuntimeDirectory, "fonts");
                string file = Path.Combine(dir, "JetBrainsMono-Regular.ttf");
                if (!File.Exists(file))
                {
                    Directory.CreateDirectory(dir);
                    using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream("RevitBallet.Fonts.JetBrainsMono-Regular.ttf"))
                    using (var f = File.Create(file)) { if (s != null) s.CopyTo(f); }
                }
                if (new FileInfo(file).Length > 1000) { gt = new GlyphTypeface(new Uri(file)); name = "JetBrains Mono"; }
            }
            catch { gt = null; }
            if (gt == null)
            {
                foreach (var family in new[] { "Consolas", "Courier New" })
                {
                    GlyphTypeface g;
                    if (new Typeface(family).TryGetGlyphTypeface(out g)) { gt = g; name = family; break; }
                }
            }
            Glyphs = gt;
            Name = name;
            Map = gt == null ? new Dictionary<char, ushort>() : gt.CharacterToGlyphMap.ToDictionary(k => (char)k.Key, k => k.Value);
            AdvanceEm = gt != null && Map.ContainsKey('0') ? gt.AdvanceWidths[Map['0']] : 0.6;
        }
    }
}
