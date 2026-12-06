using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Threading;

namespace GridLab
{
    /// <summary>Avalonia 11 (Skia renderer, Win32 platform) on its own UI thread; a custom control draws the shared grid model.</summary>
    internal sealed class AvaloniaBackend : IGridBackend
    {
        public string Name { get { return "avalonia"; } }
        public long ExternalMemoryBytes { get { return 0; } }
        static bool started; static readonly object gate = new object();
        Window win; GridControl el; TextBox search; Thread uiThread;

        sealed class LabApp : Application { public override void Initialize() { RequestedThemeVariant = Avalonia.Styling.ThemeVariant.Dark; } }

        static void EnsureStarted()
        {
            lock (gate)
            {
                if (started) return; started = true;
                var ready = new ManualResetEventSlim();
                var t = new Thread(() =>
                {
                    AppBuilder.Configure<LabApp>().UseWin32().UseSkia().SetupWithoutStarting();
                    ready.Set();
                    Dispatcher.UIThread.MainLoop(CancellationToken.None);
                }) { IsBackground = true, Name = "gridlab-avalonia-ui" };
                t.SetApartmentState(ApartmentState.STA); t.Start(); ready.Wait();
            }
        }

        static IBrush B(string hex) { return new SolidColorBrush(Color.Parse(hex)); }

        sealed class GridControl : Control
        {
            public GridModel M; public Action RenderDone;
            readonly Typeface tf; readonly IBrush bg = B(GridLab.Theme.Surface), alt = B(GridLab.Theme.SurfaceAlt), head = B(GridLab.Theme.Header), sel = B(GridLab.Theme.Selection), txt = B(GridLab.Theme.Text), dim = B(GridLab.Theme.TextDim), prim = B(GridLab.Theme.Primary);
            readonly Pen line = new Pen(B(GridLab.Theme.Outline), 1);
            readonly Dictionary<string, FormattedText> cache = new Dictionary<string, FormattedText>();
            public GridControl()
            {
                tf = new Typeface(new FontFamily("Consolas"));   // custom font loading skipped in this feasibility run
                ClipToBounds = true;
            }
            FormattedText Ft(string s, IBrush b, int maxChars)
            {
                if (s.Length > maxChars) s = s.Substring(0, Math.Max(0, maxChars - 1)) + "…";
                var key = s + (b == dim ? "|d" : "|t"); FormattedText ft;
                if (!cache.TryGetValue(key, out ft)) { if (cache.Count > 4000) cache.Clear(); ft = new FormattedText(s, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, tf, 12.5, b); cache[key] = ft; }
                return ft;
            }
            protected override void OnPointerWheelChanged(PointerWheelEventArgs e) { M.ScrollY = (int)Math.Max(0, Math.Min(M.ScrollY - e.Delta.Y * M.RowHeight * 3, Math.Max(0, M.ContentHeight - (Bounds.Height - M.HeaderHeight)))); InvalidateVisual(); }
            public override void Render(DrawingContext dc)
            {
                double W = Bounds.Width, H = Bounds.Height; dc.DrawRectangle(bg, null, new Rect(0, 0, W, H));
                if (M == null) return;
                const double adv = 7.5;
                int bodyH = (int)H - M.HeaderHeight, first = M.FirstRow(bodyH), last = M.LastRow(bodyH);
                using (dc.PushClip(new Rect(0, M.HeaderHeight, W, bodyH)))
                    for (int r = first; r <= last; r++)
                    {
                        double y = M.HeaderHeight + r * M.RowHeight - M.ScrollY;
                        if ((r & 1) == 1) dc.DrawRectangle(alt, null, new Rect(0, y, W, M.RowHeight));
                        if (M.Selected[r]) { dc.DrawRectangle(sel, null, new Rect(4, y + 1, W - 8, M.RowHeight - 2), 6, 6); dc.DrawRectangle(prim, null, new Rect(4, y + 5, 3, M.RowHeight - 10)); }
                        double x = 12 - M.ScrollX;
                        for (int c = 0; c < M.ColWidth.Length; c++)
                        {
                            int w = M.ColWidth[c];
                            if (x + w > 0 && x < W) { var s = M.Cell(r, c); if (s.Length > 0) dc.DrawText(Ft(s, txt, (int)((w - 8) / adv)), new Point(x, y + 5)); }
                            x += w;
                        }
                    }
                dc.DrawRectangle(head, null, new Rect(0, 0, W, M.HeaderHeight)); dc.DrawLine(line, new Point(0, M.HeaderHeight - 0.5), new Point(W, M.HeaderHeight - 0.5));
                double hx = 12 - M.ScrollX;
                for (int c = 0; c < M.ColWidth.Length; c++) { if (hx + M.ColWidth[c] > 0 && hx < W) dc.DrawText(Ft(M.Data.Columns[c].ToLowerInvariant(), dim, (int)((M.ColWidth[c] - 8) / adv)), new Point(hx, 8)); hx += M.ColWidth[c]; }
                var rd = RenderDone; RenderDone = null; if (rd != null) Dispatcher.UIThread.Post(rd, DispatcherPriority.Render);
            }
        }

        Task Painted()
        {
            var tcs = new TaskCompletionSource<bool>();
            el.RenderDone = () => Dispatcher.UIThread.Post(() => tcs.TrySetResult(true), DispatcherPriority.Background);
            el.InvalidateVisual(); return tcs.Task;
        }
        Task<T> Ui<T>(Func<T> f) { return Dispatcher.UIThread.InvokeAsync(f).GetTask(); }
        Task Ui(Action a) { return Dispatcher.UIThread.InvokeAsync(a).GetTask(); }

        public Task OpenAsync(GridData d, List<Dictionary<string, object>> rows)
        {
            EnsureStarted();
            return Ui(() =>
            {
                el = new GridControl(); el.M = new GridModel(d, rows, 7.5);
                search = new TextBox { Background = B(GridLab.Theme.Header), Foreground = B(GridLab.Theme.Text), Watermark = "search" };
                var dock = new DockPanel(); DockPanel.SetDock(search, Dock.Top); dock.Children.Add(search); dock.Children.Add(el);
                win = new Window { Width = 1000, Height = 700, Title = "avalonia", Content = dock, Background = B(GridLab.Theme.Surface), Position = new PixelPoint(50, 50), WindowStartupLocation = WindowStartupLocation.Manual };
                win.Show();
            }).ContinueWith(_ => Ui(() => Painted()).Unwrap()).Unwrap();
        }
        public Task SetRowsAsync(List<Dictionary<string, object>> r) { return Ui(() => { el.M.SetRows(r); return Painted(); }).Unwrap(); }
        public Task ScrollToAsync(int first) { return Ui(() => { el.M.ScrollToRow(first, (int)el.Bounds.Height - el.M.HeaderHeight); return Painted(); }).Unwrap(); }
        public Task SelectAllAsync() { return Ui(() => { el.M.SelectAll(); return Painted(); }).Unwrap(); }
        public Task SelectRowsAsync(int[] r) { return Ui(() => { el.M.Selected.SetAll(false); foreach (var i in r) if (i < el.M.Selected.Length) el.M.Selected[i] = true; return Painted(); }).Unwrap(); }
        public Task FocusSearchAsync() { return Ui(() => { win.Activate(); search.Focus(); }); }
        public Task<string> GetSearchTextAsync() { return Ui(() => search.Text ?? ""); }
        public Task<IntPtr> GetHandleAsync() { return Ui(() => win.TryGetPlatformHandle().Handle); }
        public Task CloseAsync() { return Ui(() => win.Close()); }
    }
}
