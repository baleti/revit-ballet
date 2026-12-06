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

        // Revit's own colours. Light: sampled from a Revit 2022 window (white canvas, #eeeeee panels, #cccccc borders, blue accent).
        // Dark: Revit 2024.1+ dark theme, approximated (cool grey-blue surfaces, same accent family); there is no API to read Revit's brushes.
        public static readonly GridTheme RevitLight = Make("#ffffff", "#f6f6f6", "#eeeeee", "#1e1e1e", "#4a4a4a", "#8a8a8a", "#2b7bb3", "#d6e9f8", "#b9d7ee", "#cccccc", "#1b6d2f", "#c42b1c");
        public static readonly GridTheme RevitDark = Make("#2b2f36", "#30343c", "#383d47", "#e6e8eb", "#b8bec7", "#7d8590", "#66b6ff", "#3d5368", "#486785", "#454b56", "#8fd49a", "#ff8a80");

        /// <summary>The theme named by the setting: revit (default: follow Revit's light or dark theme), dark, light, or auto (Windows apps theme).</summary>
        public static GridTheme For(string setting)
        {
            switch ((setting ?? "").Trim().ToLowerInvariant())
            {
                case "light": return Light;
                case "dark": return Dark;
                case "auto": return WindowsUsesLightApps() ? Light : Dark;
                default: return RevitUsesDarkTheme() ? RevitDark : RevitLight;
            }
        }

        /// <summary>"dark" or "light": Revit's own UI theme (Revit 2024.1+ can be dark; earlier versions are always light).</summary>
        public static string RevitThemeName() { return RevitUsesDarkTheme() ? "dark" : "light"; }

        /// <summary>Revit's palette for a theme name ("dark" / anything else = light); used by programs outside Revit that read the theme from the agent.</summary>
        public static GridTheme ForRevitTheme(string name) { return string.Equals(name, "dark", StringComparison.OrdinalIgnoreCase) ? RevitDark : RevitLight; }

        /// <summary>The Windows "apps" theme as a palette: the Revit palettes, dark or light.</summary>
        public static GridTheme ForWindows() { return WindowsUsesLightApps() ? RevitLight : RevitDark; }

        /// <summary>Revit 2024.1+ has a light and a dark UI theme (UIThemeManager.CurrentTheme); earlier versions are always light. Read by reflection so one build serves every year.</summary>
        static bool RevitUsesDarkTheme()
        {
            try
            {
                var t = AppDomain.CurrentDomain.GetAssemblies().Select(a => { try { return a.GetType("Autodesk.Revit.UI.UIThemeManager"); } catch { return null; } }).FirstOrDefault(x => x != null);
                var prop = t == null ? null : t.GetProperty("CurrentTheme", BindingFlags.Public | BindingFlags.Static);
                var v = prop == null ? null : prop.GetValue(null, null);
                return v != null && v.ToString().IndexOf("dark", StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch { return false; }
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

    /// <summary>The face the grid draws with: Segoe UI, the same as the search box and the status line (Arial if it is missing).
    /// Glyph advances are the font's own, so text is proportional; <see cref="AdvanceEm"/> is only the average used to size columns.</summary>
    internal sealed class GridFont
    {
        public readonly GlyphTypeface Glyphs;
        public readonly Dictionary<char, ushort> Map;
        public readonly double AdvanceEm = 0.57;
        public readonly Typeface Fallback = new Typeface("Segoe UI");
        public readonly string Name;

        static GridFont shared;
        public static GridFont Shared { get { return shared ?? (shared = new GridFont()); } }

        GridFont()
        {
            GlyphTypeface gt = null; string name = null;
            foreach (var family in new[] { "Segoe UI", "Arial" })
            {
                GlyphTypeface g;
                try { if (new Typeface(family).TryGetGlyphTypeface(out g)) { gt = g; name = family; break; } } catch { }
            }
            Glyphs = gt;
            Name = name;
            Map = gt == null ? new Dictionary<char, ushort>() : gt.CharacterToGlyphMap.ToDictionary(k => (char)k.Key, k => k.Value);
        }
    }
}
