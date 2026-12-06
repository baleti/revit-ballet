using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using SkiaSharp;
using SkiaSharp.Views.Desktop;
using SkiaSharp.Views.WPF;

namespace GridLab
{
    /// <summary>SkiaSharp (software raster) surface in a WPF window: everything drawn by Skia with the theme font; the layout model is shared.</summary>
    internal sealed class SkiaBackend : IGridBackend
    {
        public string Name { get { return "skia"; } }
        public long ExternalMemoryBytes { get { return 0; } }
        readonly WpfThread ui = new WpfThread();
        Action renderDone; Window win; SKElement el; System.Windows.Controls.TextBox search; GridModel M; TaskCompletionSource<bool> pending;

        static SKColor C(string hex) { return SKColor.Parse(hex); }
        SKTypeface tf; SKFont font, bold; SKPaint bg, alt, head, sel, txt, dim, prim, line;
        float adv;

        void Init()
        {
            var f = Path.Combine(LabPaths.BaseDir, "fonts", "JetBrainsMono-Regular.ttf");
            tf = File.Exists(f) ? SKTypeface.FromFile(f) : SKTypeface.FromFamilyName("Consolas");
            font = new SKFont(tf, 16.5f) { Edging = SKFontEdging.SubpixelAntialias, Subpixel = true }; bold = new SKFont(SKTypeface.FromFamilyName(tf.FamilyName, SKFontStyle.Bold), 16.5f);
            adv = new SKPaint { Typeface = tf, TextSize = 16.5f }.MeasureText("0");
            Func<string, SKPaint> P = h => new SKPaint { Color = C(h), IsAntialias = true };
            bg = P(Theme.Surface); alt = P(Theme.SurfaceAlt); head = P(Theme.Header); sel = P(Theme.Selection); txt = P(Theme.Text); dim = P(Theme.TextDim); prim = P(Theme.Primary); line = P(Theme.Outline);
        }

        void Paint(SKCanvas c, int W, int H, float scale)
        {
            c.Scale(scale); W = (int)(W / scale); H = (int)(H / scale);
            c.Clear(C(Theme.Surface)); if (M == null) return;
            int bodyH = H - M.HeaderHeight, first = M.FirstRow(bodyH), last = M.LastRow(bodyH);
            c.Save(); c.ClipRect(new SKRect(0, M.HeaderHeight, W, H));
            for (int r = first; r <= last; r++)
            {
                float y = M.HeaderHeight + r * M.RowHeight - M.ScrollY;
                if ((r & 1) == 1) c.DrawRect(0, y, W, M.RowHeight, alt);
                if (M.Selected[r]) { c.DrawRoundRect(new SKRect(4, y + 1, W - 4, y + M.RowHeight - 1), 6, 6, sel); c.DrawRect(4, y + 5, 3, M.RowHeight - 10, prim); }
                float x = 12 - M.ScrollX;
                for (int col = 0; col < M.ColWidth.Length; col++)
                {
                    int w = M.ColWidth[col];
                    if (x + w > 0 && x < W) { var s = M.Cell(r, col); int max = (int)((w - 8) / adv); if (s.Length > max) s = s.Substring(0, Math.Max(0, max - 1)) + "…"; if (s.Length > 0) c.DrawText(s, x, y + M.RowHeight / 2f + 5.5f, font, txt); }
                    x += w;
                }
            }
            c.Restore();
            c.DrawRect(0, 0, W, M.HeaderHeight, head); c.DrawRect(0, M.HeaderHeight - 1, W, 1, line);
            float hx = 12 - M.ScrollX;
            for (int col = 0; col < M.ColWidth.Length; col++) { if (hx + M.ColWidth[col] > 0 && hx < W) c.DrawText(M.Data.Columns[col].ToLowerInvariant(), hx, M.HeaderHeight / 2f + 5.5f, bold, dim); hx += M.ColWidth[col]; }
        }

        Task Painted()
        {
            var tcs = new TaskCompletionSource<bool>(); pending = tcs;
            renderDone = () => { EventHandler h = null; h = (s, e) => { CompositionTarget.Rendering -= h; tcs.TrySetResult(true); }; CompositionTarget.Rendering += h; };
            el.InvalidateVisual(); return tcs.Task;
        }

        public Task OpenAsync(GridData d, List<Dictionary<string, object>> rows)
        {
            return ui.Run(() =>
            {
                if (tf == null) Init();
                el = new SKElement();
                M = new GridModel(d, rows, adv);
                el.PaintSurface += (s, e) => { Paint(e.Surface.Canvas, e.Info.Width, e.Info.Height, (float)VisualTreeHelper.GetDpi(el).DpiScaleX); var rd = renderDone; renderDone = null; if (rd != null) rd(); };
                el.MouseWheel += (s, e) => { M.ScrollY = (int)Math.Max(0, Math.Min(M.ScrollY - e.Delta / 120.0 * M.RowHeight * 3, Math.Max(0, M.ContentHeight - (el.ActualHeight - M.HeaderHeight)))); el.InvalidateVisual(); };
                search = new System.Windows.Controls.TextBox { Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString(Theme.Header)), Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString(Theme.Text)), Padding = new Thickness(6), FontSize = 14 };
                var dock = new System.Windows.Controls.DockPanel(); System.Windows.Controls.DockPanel.SetDock(search, System.Windows.Controls.Dock.Top); dock.Children.Add(search); dock.Children.Add(el);
                win = new Window { Left = 50, Top = 50, Width = 1000, Height = 700, Title = "skia", Content = dock, Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString(Theme.Surface)) };
                if (UiMode.Owner != IntPtr.Zero) new System.Windows.Interop.WindowInteropHelper(win).Owner = UiMode.Owner;
                win.Show();
                return Painted();
            }).Unwrap();
        }
        public Task SetRowsAsync(List<Dictionary<string, object>> r) { return ui.Run(() => { M.SetRows(r); return Painted(); }).Unwrap(); }
        public Task ScrollToAsync(int first) { return ui.Run(() => { M.ScrollToRow(first, (int)el.ActualHeight - M.HeaderHeight); return Painted(); }).Unwrap(); }
        public Task SelectAllAsync() { return ui.Run(() => { M.SelectAll(); return Painted(); }).Unwrap(); }
        public Task SelectRowsAsync(int[] r) { return ui.Run(() => { M.Selected.SetAll(false); foreach (var i in r) if (i < M.Selected.Length) M.Selected[i] = true; return Painted(); }).Unwrap(); }
        public Task FocusSearchAsync() { return ui.Run(() => { win.Activate(); search.Focus(); Keyboard.Focus(search); }); }
        public Task<string> GetSearchTextAsync() { return ui.Run(() => search.Text); }
        public Task<IntPtr> GetHandleAsync() { return ui.Run(() => new System.Windows.Interop.WindowInteropHelper(win).Handle); }
        public Task CloseAsync() { return ui.Run(() => { win.Close(); }); }
    }
}
