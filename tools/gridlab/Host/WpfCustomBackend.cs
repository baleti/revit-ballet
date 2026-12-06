using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;

namespace GridLab
{
    /// <summary>WPF: one FrameworkElement, rows drawn with GlyphRuns (monospace font, so truncation is arithmetic), rounded selection, theme colours.</summary>
    internal sealed class WpfCustomBackend : IGridBackend
    {
        public string Name { get { return "wpf-custom"; } }
        public long ExternalMemoryBytes { get { return 0; } }
        readonly WpfThread ui = new WpfThread();
        Window win; GridElement el; System.Windows.Controls.TextBox search;

        static Color C(string hex) { return (Color)ColorConverter.ConvertFromString(hex); }
        static Brush B(string hex) { var b = new SolidColorBrush(C(hex)); b.Freeze(); return b; }

        sealed class GridElement : FrameworkElement
        {
            public Action RenderDone; public GridModel M; readonly GlyphTypeface gt; readonly double size = 12.5; readonly double adv;
            readonly Brush bg = B(Theme.Surface), alt = B(Theme.SurfaceAlt), head = B(Theme.Header), sel = B(Theme.Selection), txt = B(Theme.Text), dim = B(Theme.TextDim), prim = B(Theme.Primary);
            readonly Pen line = new Pen(B(Theme.Outline), 1);
            readonly Dictionary<char, ushort> map;
            public GridElement()
            {
                var f = Path.Combine(LabPaths.BaseDir, "fonts", "JetBrainsMono-Regular.ttf");
                gt = new GlyphTypeface(new Uri(f)); map = gt.CharacterToGlyphMap.ToDictionary(k => (char)k.Key, k => k.Value);
                adv = gt.AdvanceWidths[map['0']] * size;
                SnapsToDevicePixels = true; ClipToBounds = true;
                RenderOptions.SetEdgeMode(this, EdgeMode.Aliased);
            }
            public double CharWidth { get { return adv; } }
            GlyphRun Run(string s, double x, double y, int maxChars)
            {
                if (s.Length > maxChars) s = s.Substring(0, Math.Max(0, maxChars - 1)) + "…";
                if (s.Length == 0) return null;
                var idx = new ushort[s.Length]; var adv2 = new double[s.Length];
                for (int i = 0; i < s.Length; i++) { ushort gi; idx[i] = map.TryGetValue(s[i], out gi) ? gi : map[' ']; adv2[i] = adv; }
                return new GlyphRun(gt, 0, false, size, 1.0f, idx, new Point(x, y), adv2, null, null, null, null, null, null);
            }
            protected override void OnMouseWheel(MouseWheelEventArgs e) { M.ScrollY = (int)Math.Max(0, Math.Min(M.ScrollY - e.Delta / 120.0 * M.RowHeight * 3, Math.Max(0, M.ContentHeight - (ActualHeight - M.HeaderHeight)))); InvalidateVisual(); }
            protected override void OnRender(DrawingContext dc)
            {
                double W = ActualWidth, H = ActualHeight; dc.DrawRectangle(bg, null, new Rect(0, 0, W, H));
                if (M == null) return;
                int bodyH = (int)H - M.HeaderHeight, first = M.FirstRow(bodyH), last = M.LastRow(bodyH);
                dc.PushClip(new RectangleGeometry(new Rect(0, M.HeaderHeight, W, bodyH)));
                for (int r = first; r <= last; r++)
                {
                    double y = M.HeaderHeight + r * M.RowHeight - M.ScrollY;
                    if ((r & 1) == 1) dc.DrawRectangle(alt, null, new Rect(0, y, W, M.RowHeight));
                    if (M.Selected[r]) { dc.DrawRoundedRectangle(sel, null, new Rect(4, y + 1, W - 8, M.RowHeight - 2), 6, 6); dc.DrawRectangle(prim, null, new Rect(4, y + 5, 3, M.RowHeight - 10)); }
                    double x = 12 - M.ScrollX;
                    for (int c = 0; c < M.ColWidth.Length; c++)
                    {
                        int w = M.ColWidth[c];
                        if (x + w > 0 && x < W) { var run = Run(M.Cell(r, c), x, y + M.RowHeight / 2 + size * 0.35, (int)((w - 8) / adv)); if (run != null) dc.DrawGlyphRun(txt, run); }
                        x += w;
                    }
                }
                dc.Pop();
                dc.DrawRectangle(head, null, new Rect(0, 0, W, M.HeaderHeight)); dc.DrawLine(line, new Point(0, M.HeaderHeight - 0.5), new Point(W, M.HeaderHeight - 0.5));
                double hx = 12 - M.ScrollX;
                for (int c = 0; c < M.ColWidth.Length; c++)
                {
                    if (hx + M.ColWidth[c] > 0 && hx < W) { var run = Run(M.Data.Columns[c].ToLowerInvariant(), hx, M.HeaderHeight / 2 + size * 0.35, (int)((M.ColWidth[c] - 8) / adv)); if (run != null) dc.DrawGlyphRun(dim, run); }
                    hx += M.ColWidth[c];
                }
                var rd = RenderDone; RenderDone = null; if (rd != null) rd();
            }
        }

        Task Painted()
        {
            var tcs = new TaskCompletionSource<bool>();
            el.RenderDone = () =>
            {   // OnRender (the work on the UI thread) is done; the frame counts as painted once the next composition frame went out
                EventHandler h = null; h = (s, e) => { CompositionTarget.Rendering -= h; tcs.TrySetResult(true); };
                CompositionTarget.Rendering += h;
            };
            el.InvalidateVisual();
            return tcs.Task;
        }

        public Task OpenAsync(GridData d, List<Dictionary<string, object>> rows)
        {
            return ui.Run(() =>
            {
                el = new GridElement(); el.M = new GridModel(d, rows, el.CharWidth);
                search = new System.Windows.Controls.TextBox { Background = B(Theme.Header), Foreground = B(Theme.Text), BorderBrush = B(Theme.Outline), Padding = new Thickness(6), FontFamily = new FontFamily("Consolas"), FontSize = 14 };
                var dock = new System.Windows.Controls.DockPanel(); System.Windows.Controls.DockPanel.SetDock(search, System.Windows.Controls.Dock.Top); dock.Children.Add(search); dock.Children.Add(el);
                win = new Window { Left = 50, Top = 50, Width = 1000, Height = 700, Title = "wpf-custom", Content = dock, Background = B(Theme.Surface) };
                if (UiMode.Owner != IntPtr.Zero) new System.Windows.Interop.WindowInteropHelper(win).Owner = UiMode.Owner;
                win.Show();
            }).ContinueWith(_ => ui.Run(() => Painted()).Unwrap()).Unwrap();
        }
        public Task SetRowsAsync(List<Dictionary<string, object>> r) { return ui.Run(() => { el.M.SetRows(r); return Painted(); }).Unwrap(); }
        public Task ScrollToAsync(int first) { return ui.Run(() => { el.M.ScrollToRow(first, (int)el.ActualHeight - el.M.HeaderHeight); return Painted(); }).Unwrap(); }
        public Task SelectAllAsync() { return ui.Run(() => { el.M.SelectAll(); return Painted(); }).Unwrap(); }
        public Task SelectRowsAsync(int[] r) { return ui.Run(() => { el.M.Selected.SetAll(false); foreach (var i in r) if (i < el.M.Selected.Length) el.M.Selected[i] = true; return Painted(); }).Unwrap(); }
        public Task FocusSearchAsync() { return ui.Run(() => { win.Activate(); search.Focus(); Keyboard.Focus(search); }); }
        public Task<string> GetSearchTextAsync() { return ui.Run(() => search.Text); }
        public Task<IntPtr> GetHandleAsync() { return ui.Run(() => new System.Windows.Interop.WindowInteropHelper(win).Handle); }
        public Task CloseAsync() { return ui.Run(() => { win.Close(); }); }
    }
}
