using System;
using System.Collections.Generic;
using System.Globalization;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using RevitBallet.Core.Grid;

namespace RevitBallet.Commands.GridUi
{
    /// <summary>
    /// The grid: one FrameworkElement that draws the visible rows of a <see cref="GridSession"/> with GlyphRuns and
    /// forwards mouse input to it. No per-cell controls, so it opens and scrolls in a few milliseconds regardless of
    /// row count. Text outside the monospace face (accents are fine, CJK and symbols are not) falls back to FormattedText.
    /// </summary>
    internal sealed class GridControl : FrameworkElement
    {
        public const double MinFont = 8, MaxFont = 32;

        readonly GridSession session;
        readonly GridTheme theme;
        readonly GridFont font = GridFont.Shared;
        double fontSize = 11;
        double charW, rowH, headH, padX = 12;
        double scrollX, scrollY;
        double[] colW;
        readonly double minColW = 64, maxColW = 420;

        // interaction
        enum Drag { None, Cells, ScrollV, ScrollH, ResizeCol }
        Drag drag = Drag.None;
        int resizeCol; double resizeStartX, resizeStartW;
        double scrollDragStart, scrollDragOrigin;
        Point lastMouse;
        readonly DispatcherTimer autoScroll;
        bool hoverV, hoverH;
        int renderedVersion = -1;

        public event Action<int, int> RowActivated;      // double click on a cell: row, column
        public event Action Rendered;
        public long LastRenderTicks { get; private set; }
        public double RowHeight { get { return rowH; } }
        public double HeaderHeight { get { return headH; } }
        public double FontSize2 { get { return fontSize; } }
        public double CharWidth { get { return charW; } }

        public GridControl(GridSession session, GridTheme theme)
        {
            this.session = session; this.theme = theme;
            Focusable = true; ClipToBounds = true; SnapsToDevicePixels = true;
            FocusVisualStyle = null;
            SetFont(fontSize, false);
            colW = new double[session.Columns.Count];
            FitAllColumns();
            session.Changed += OnSessionChanged;
            autoScroll = new DispatcherTimer(DispatcherPriority.Input) { Interval = TimeSpan.FromMilliseconds(40) };
            autoScroll.Tick += (s, e) => AutoScrollTick();
            Cursor = Cursors.Arrow;
        }

        // ------------------------------------------------------------------ metrics

        public void SetFont(double size, bool keepScrollAnchor = true)
        {
            fontSize = Math.Max(MinFont, Math.Min(MaxFont, size));
            charW = font.AdvanceEm * fontSize;
            rowH = Math.Round(fontSize * 1.6);
            headH = rowH;
            if (colW != null) { FitAllColumns(); ClampScroll(); }
            InvalidateVisual();
        }

        public void ZoomBy(double delta) { SetFont(fontSize + delta); }

        /// <summary>Column width from the header and the first rows (never all rows: that is what made the stock grid take seconds).</summary>
        public void FitAllColumns()
        {
            for (int c = 0; c < session.Columns.Count; c++) colW[c] = FitColumn(c);
        }

        /// <summary>Width of the text in the grid's face at the current size (characters the face lacks count as an average one).</summary>
        double TextWidth(string t)
        {
            var gt = font.Glyphs;
            if (gt == null) return t.Length * charW;
            double w = 0;
            for (int i = 0; i < t.Length; i++)
            {
                ushort g;
                w += font.Map.TryGetValue(t[i], out g) ? gt.AdvanceWidths[g] * fontSize : charW;
            }
            return w;
        }

        public double FitColumn(int c, int sample = 300)
        {
            double max = TextWidth(session.Columns[c].Header);
            int n = Math.Min(sample, session.RowCount);
            for (int r = 0; r < n; r++) { double w = TextWidth(session.CellText(r, c)); if (w > max) max = w; }
            return Math.Round(Math.Max(minColW, Math.Min(maxColW, max + 2 * padX + 8)));
        }

        public double ContentWidth
        {
            get { double w = 2 * padX; foreach (int c in session.Display) w += colW[c]; return w; }
        }
        public double ContentHeight { get { return session.RowCount * rowH; } }
        double BodyHeight { get { return Math.Max(0, ActualHeight - headH); } }
        public int VisibleRows { get { return rowH <= 0 ? 1 : Math.Max(1, (int)(BodyHeight / rowH)); } }

        public double PreferredWidth(double max) { return Math.Min(max, ContentWidth + 8); }

        void ClampScroll()
        {
            scrollY = Math.Max(0, Math.Min(scrollY, Math.Max(0, ContentHeight - BodyHeight)));
            scrollX = Math.Max(0, Math.Min(scrollX, Math.Max(0, ContentWidth - ActualWidth)));
        }

        public void ScrollBy(double dx, double dy) { scrollX += dx; scrollY += dy; ClampScroll(); InvalidateVisual(); }

        int pendingCenterRow = -1;

        public void ScrollRowToCenter(int row)
        {
            // before the first layout there is no body height yet: centre once the real size is known
            if (ActualHeight <= headH + rowH) { pendingCenterRow = row; return; }
            pendingCenterRow = -1;
            scrollY = row * rowH - (BodyHeight - rowH) / 2; ClampScroll(); InvalidateVisual();
        }

        public void EnsureCursorVisible()
        {
            int r = session.CursorRow;
            if (r >= 0)
            {
                double top = r * rowH, bottom = top + rowH;
                if (top < scrollY) scrollY = top;
                else if (bottom > scrollY + BodyHeight) scrollY = bottom - BodyHeight;
            }
            int c = session.CursorColumn;
            if (c >= 0 && session.EditMode)
            {
                double x = padX;
                foreach (int d in session.Display) { if (d == c) break; x += colW[d]; }
                if (x < scrollX) scrollX = Math.Max(0, x - padX);
                else if (x + colW[c] > scrollX + ActualWidth) scrollX = x + colW[c] - ActualWidth + padX;
            }
            ClampScroll();
        }

        void OnSessionChanged()
        {
            ClampScroll();
            EnsureCursorVisible();
            InvalidateVisual();
        }

        protected override void OnRenderSizeChanged(SizeChangedInfo sizeInfo)
        {
            base.OnRenderSizeChanged(sizeInfo);
            session.PageRows = VisibleRows;
            if (pendingCenterRow >= 0 && ActualHeight > headH + rowH) { ScrollRowToCenter(pendingCenterRow); return; }
            ClampScroll();
            InvalidateVisual();
        }

        // ------------------------------------------------------------------ drawing

        /// <summary>Glyph run for the text, cut with an ellipsis when it is wider than maxWidth. Null when the face lacks a character.</summary>
        GlyphRun Run(string s, double x, double baseline, double maxWidth, out bool fallback)
        {
            fallback = false;
            if (s.Length == 0) return null;
            var gt = font.Glyphs;
            var idx = new ushort[s.Length];
            var adv = new double[s.Length];
            double total = 0;
            for (int i = 0; i < s.Length; i++)
            {
                char ch = s[i]; if (ch < ' ') ch = ' ';
                ushort g;
                if (!font.Map.TryGetValue(ch, out g)) { fallback = true; return null; }
                idx[i] = g; adv[i] = gt.AdvanceWidths[g] * fontSize; total += adv[i];
            }
            int n = s.Length;
            if (total > maxWidth)
            {
                ushort dot;
                double ell = font.Map.TryGetValue('\u2026', out dot) ? gt.AdvanceWidths[dot] * fontSize : adv[0];
                if (!font.Map.ContainsKey('\u2026')) dot = idx[0];
                double w = 0; n = 0;
                while (n < s.Length && w + adv[n] + ell <= maxWidth) { w += adv[n]; n++; }
                if (n == 0) return null;
                Array.Resize(ref idx, n + 1); Array.Resize(ref adv, n + 1);
                idx[n] = dot; adv[n] = ell; n++;
            }
            return new GlyphRun(gt, 0, false, fontSize, 1.0f, idx, new Point(x, baseline), adv, null, null, null, null, null, null);
        }

        const double TextPad = 8;   // space between a column border and its text

        void DrawText(DrawingContext dc, Brush brush, string s, double x, double w, double rowTop, double height, double dpi)
        {
            if (s.Length == 0) return;
            x += TextPad; w -= TextPad;      // text sits inside its column, never against the border
            x = Math.Round(x);               // whole pixels: fractional origins blur glyphs and make some cells look bolder
            double maxW = w - 8;
            if (maxW < fontSize) return;
            bool fb;
            double baseY = font.Glyphs == null ? 0 : Math.Round(rowTop + (height - fontSize * font.Glyphs.Height) / 2 + fontSize * font.Glyphs.Baseline);
            var run = font.Glyphs == null ? null : Run(s, x, baseY, maxW, out fb);
            if (run != null) { dc.DrawGlyphRun(brush, run); return; }
            // characters the monospace face lacks (CJK, symbols): let WPF pick a face
            var ft = new FormattedText(s.Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' '), CultureInfo.CurrentUICulture, FlowDirection.LeftToRight,
                font.Fallback, fontSize, brush, dpi);
            ft.MaxTextWidth = Math.Max(1, w - 8); ft.MaxLineCount = 1; ft.Trimming = TextTrimming.CharacterEllipsis;
            dc.DrawText(ft, new Point(x, rowTop + (height - ft.Height) / 2));
        }

        protected override void OnRender(DrawingContext dc)
        {
            // an exception escaping a render pass would reach Revit's UI thread as an unhandled one: contain it, show it, log it
            try { Draw(dc); }
            catch (Exception ex)
            {
                try
                {
                    dc.DrawRectangle(theme.Surface, null, new Rect(0, 0, ActualWidth, ActualHeight));
                    var ft = new FormattedText("The grid could not be drawn: " + ex.Message, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, font.Fallback, 13, theme.Danger, 1.0);
                    dc.DrawText(ft, new Point(12, 12));
                }
                catch { }
                Log.Info("DataGrid", "render failed: " + ex);
            }
        }

        void Draw(DrawingContext dc)
        {
            var sw = System.Diagnostics.Stopwatch.StartNew();
            double W = ActualWidth, H = ActualHeight;
            double dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
            dc.DrawRectangle(theme.Surface, null, new Rect(0, 0, W, H));
            var disp = session.Display;
            bool edit = session.EditMode;
            int rows = session.RowCount;

            // column x positions (display order), scrolled
            var xs = new double[disp.Count + 1];
            double x0 = padX - scrollX;
            for (int i = 0; i < disp.Count; i++) { xs[i] = x0; x0 += colW[disp[i]]; }
            xs[disp.Count] = x0;

            ClampScroll();                  // never draw past the last row: the last entry sits at the bottom edge, no blank space under it
            double bodyH = BodyHeight;
            int first = Math.Max(0, (int)(scrollY / rowH));
            int last = Math.Min(rows - 1, (int)((scrollY + bodyH) / rowH));

            dc.PushClip(new RectangleGeometry(new Rect(0, headH, W, bodyH)));
            for (int r = first; r <= last; r++)
            {
                double y = headH + r * rowH - scrollY;
                if ((r & 1) == 1) dc.DrawRectangle(theme.SurfaceAlt, null, new Rect(0, y, W, rowH));
                if (session.IsRowSelected(r))
                {
                    dc.DrawRectangle(theme.Selection, null, new Rect(0, y, W, rowH));
                }
                for (int i = 0; i < disp.Count; i++)
                {
                    double cx = xs[i], cw = colW[disp[i]];
                    if (cx + cw < 0 || cx > W) continue;
                    int c = disp[i];
                    var col = session.Columns[c];
                    if (edit)
                    {
                        if (session.IsCellSelected(r, c)) dc.DrawRoundedRectangle(theme.SelectionCell, null, new Rect(cx + 1, y + 1, cw - 2, rowH - 2), 4, 4);
                        if (r == session.CursorRow && c == session.CursorColumn) dc.DrawRoundedRectangle(null, theme.CursorPen, new Rect(cx + 1, y + 1, cw - 2, rowH - 2), 4, 4);
                    }
                    Brush fg = edit && !col.Editable ? theme.TextFaint : theme.Text;
                    DrawText(dc, fg, session.CellText(r, c), cx, cw, y, rowH, dpi);
                    if (edit && session.IsEdited(r, c)) dc.DrawEllipse(theme.Primary, null, new Point(cx + cw - 7, y + 7), 2.5, 2.5);
                }
            }
            if (rows == 0)
            {
                var ft = new FormattedText("No matching rows", CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, font.Fallback, fontSize + 1, theme.TextFaint, dpi);
                dc.DrawText(ft, new Point(padX, headH + 14));
            }
            dc.Pop();

            // header
            dc.DrawRectangle(theme.Header, null, new Rect(0, 0, W, headH));
            dc.DrawLine(theme.OutlinePen, new Point(0, headH - 0.5), new Point(W, headH - 0.5));
            dc.PushClip(new RectangleGeometry(new Rect(0, 0, W, headH)));
            for (int i = 0; i < disp.Count; i++)
            {
                double cx = xs[i], cw = colW[disp[i]];
                if (cx + cw < 0 || cx > W) continue;
                var col = session.Columns[disp[i]];
                string title = col.Header;
                int rank = SortRank(col.Name);
                string arrow = rank >= 0 ? (session.Sort[rank].Descending ? " ▾" : " ▴") : "";
                Brush fg = edit ? (col.Editable ? theme.Editable : theme.TextFaint) : (rank >= 0 ? theme.Primary : theme.TextDim);
                DrawText(dc, fg, title + arrow, cx, cw, 0, headH, dpi);
                dc.DrawLine(theme.OutlinePen, new Point(cx + cw - 0.5, 8), new Point(cx + cw - 0.5, headH - 8));
            }
            dc.Pop();

            DrawScrollbars(dc, W, H, bodyH);
            sw.Stop();
            LastRenderTicks = sw.ElapsedTicks;
            renderedVersion = session.Version;
            var rd = Rendered; if (rd != null) rd();
        }

        int SortRank(string name)
        {
            for (int i = 0; i < session.Sort.Count; i++) if (session.Sort[i].Column == name) return i;
            return -1;
        }

        // scrollbars: thin rounded thumbs drawn over the content, wider while hovered or dragged
        Rect VThumb(double W, double bodyH)
        {
            double ch = ContentHeight; if (ch <= bodyH || bodyH <= 0) return Rect.Empty;
            double len = Math.Max(24, bodyH * bodyH / ch);
            double top = headH + (bodyH - len) * (scrollY / (ch - bodyH));
            double w = hoverV || drag == Drag.ScrollV ? 10 : 5;
            return new Rect(W - w - 2, top, w, len);
        }

        Rect HThumb(double W, double H)
        {
            double cw = ContentWidth; if (cw <= W || W <= 0) return Rect.Empty;
            double len = Math.Max(24, W * W / cw);
            double left = (W - len) * (scrollX / (cw - W));
            double h = hoverH || drag == Drag.ScrollH ? 10 : 5;
            return new Rect(left, H - h - 2, len, h);
        }

        void DrawScrollbars(DrawingContext dc, double W, double H, double bodyH)
        {
            var thumb = new SolidColorBrush(((SolidColorBrush)theme.TextFaint).Color) { Opacity = 0.55 };
            var v = VThumb(W, bodyH); if (!v.IsEmpty) dc.DrawRoundedRectangle(thumb, null, v, v.Width / 2, v.Width / 2);
            var h = HThumb(W, H); if (!h.IsEmpty) dc.DrawRoundedRectangle(thumb, null, h, h.Height / 2, h.Height / 2);
        }

        // ------------------------------------------------------------------ hit testing

        /// <summary>Display position under x, or -1.</summary>
        int ColumnAt(double x)
        {
            double cx = padX - scrollX;
            var disp = session.Display;
            for (int i = 0; i < disp.Count; i++)
            {
                double w = colW[disp[i]];
                if (x >= cx && x < cx + w) return disp[i];
                cx += w;
            }
            return -1;
        }

        /// <summary>Column whose right border is within a few pixels of x (header resize handle), or -1.</summary>
        int BorderAt(double x)
        {
            double cx = padX - scrollX;
            foreach (int c in session.Display)
            {
                cx += colW[c];
                if (Math.Abs(x - cx) <= 4) return c;
            }
            return -1;
        }

        int RowAt(double y)
        {
            if (y < headH) return -1;
            int r = (int)((y - headH + scrollY) / rowH);
            return r >= 0 && r < session.RowCount ? r : -1;
        }

        // ------------------------------------------------------------------ mouse

        protected override void OnMouseWheel(MouseWheelEventArgs e)
        {
            try { OnMouseWheelCore(e); }
            catch (Exception ex) { Log.Info("DataGrid", "OnMouseWheel failed: " + ex); }
        }

        void OnMouseWheelCore(MouseWheelEventArgs e)
        {
            bool horizontal = (Keyboard.Modifiers & ModifierKeys.Shift) != 0;
            double d = -e.Delta / 120.0 * rowH * 3;
            if (horizontal) ScrollBy(d * 2, 0); else ScrollBy(0, d);
            e.Handled = true;
        }

        protected override void OnMouseDown(MouseButtonEventArgs e)
        {
            try { OnMouseDownCore(e); }
            catch (Exception ex) { Log.Info("DataGrid", "OnMouseDown failed: " + ex); }
        }

        void OnMouseDownCore(MouseButtonEventArgs e)
        {
            Focus();
            if (e.ChangedButton != MouseButton.Left) return;
            var p = e.GetPosition(this); lastMouse = p;
            double W = ActualWidth, H = ActualHeight, bodyH = BodyHeight;
            var vt = VThumb(W, bodyH); var ht = HThumb(W, H);
            if (!vt.IsEmpty && new Rect(vt.X - 4, vt.Y, vt.Width + 6, vt.Height).Contains(p)) { drag = Drag.ScrollV; scrollDragStart = p.Y; scrollDragOrigin = scrollY; CaptureMouse(); e.Handled = true; return; }
            if (!ht.IsEmpty && new Rect(ht.X, ht.Y - 4, ht.Width, ht.Height + 6).Contains(p)) { drag = Drag.ScrollH; scrollDragStart = p.X; scrollDragOrigin = scrollX; CaptureMouse(); e.Handled = true; return; }

            var mods = ToMods(Keyboard.Modifiers);
            if (p.Y < headH)
            {
                int border = BorderAt(p.X);
                if (border >= 0)
                {
                    if (e.ClickCount == 2) { colW[border] = FitColumn(border, session.RowCount); InvalidateVisual(); }
                    else { drag = Drag.ResizeCol; resizeCol = border; resizeStartX = p.X; resizeStartW = colW[border]; CaptureMouse(); }
                    e.Handled = true; return;
                }
                int col = ColumnAt(p.X);
                if (col >= 0) session.ClickHeader(col, (mods & GridMods.Shift) != 0);
                e.Handled = true; return;
            }
            int row = RowAt(p.Y);
            if (row < 0) return;
            int c = ColumnAt(p.X);
            if (e.ClickCount == 2)
            {
                var h = RowActivated; if (h != null) h(row, c);
                e.Handled = true; return;
            }
            session.ClickCell(row, c, mods);
            drag = Drag.Cells; CaptureMouse();
            e.Handled = true;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            try { OnMouseMoveCore(e); }
            catch (Exception ex) { Log.Info("DataGrid", "OnMouseMove failed: " + ex); }
        }

        void OnMouseMoveCore(MouseEventArgs e)
        {
            var p = e.GetPosition(this); lastMouse = p;
            double W = ActualWidth, H = ActualHeight, bodyH = BodyHeight;
            switch (drag)
            {
                case Drag.ResizeCol:
                    colW[resizeCol] = Math.Round(Math.Max(minColW / 2, resizeStartW + p.X - resizeStartX)); ClampScroll(); InvalidateVisual(); return;
                case Drag.ScrollV:
                {
                    double ch = ContentHeight, len = Math.Max(24, bodyH * bodyH / ch);
                    scrollY = scrollDragOrigin + (p.Y - scrollDragStart) * (ch - bodyH) / Math.Max(1, bodyH - len);
                    ClampScroll(); InvalidateVisual(); return;
                }
                case Drag.ScrollH:
                {
                    double cw = ContentWidth, len = Math.Max(24, W * W / cw);
                    scrollX = scrollDragOrigin + (p.X - scrollDragStart) * (cw - W) / Math.Max(1, W - len);
                    ClampScroll(); InvalidateVisual(); return;
                }
                case Drag.Cells:
                    DragSelect(p);
                    autoScroll.IsEnabled = p.Y < headH || p.Y > H;
                    return;
            }
            bool v = !VThumb(W, bodyH).IsEmpty && p.X > W - 16, h = !HThumb(W, H).IsEmpty && p.Y > H - 16;
            if (v != hoverV || h != hoverH) { hoverV = v; hoverH = h; InvalidateVisual(); }
            Cursor = p.Y < headH && BorderAt(p.X) >= 0 ? Cursors.SizeWE : Cursors.Arrow;
        }

        void DragSelect(Point p)
        {
            double y = Math.Max(headH, Math.Min(ActualHeight - 1, p.Y));
            int row = (int)((y - headH + scrollY) / rowH);
            row = Math.Max(0, Math.Min(session.RowCount - 1, row));
            int c = ColumnAt(Math.Max(0, Math.Min(ActualWidth - 1, p.X)));
            if (c < 0) c = session.CursorColumn;
            session.DragTo(row, c);
        }

        void AutoScrollTick()
        {
            if (drag != Drag.Cells) { autoScroll.IsEnabled = false; return; }
            double H = ActualHeight;
            if (lastMouse.Y > H) scrollY += Math.Min(rowH * 2, (lastMouse.Y - H) / 2 + 4);
            else if (lastMouse.Y < headH) scrollY -= Math.Min(rowH * 2, (headH - lastMouse.Y) / 2 + 4);
            ClampScroll();
            DragSelect(lastMouse);
            InvalidateVisual();
        }

        protected override void OnMouseUp(MouseButtonEventArgs e)
        {
            try { OnMouseUpCore(e); }
            catch (Exception ex) { Log.Info("DataGrid", "OnMouseUp failed: " + ex); }
        }

        void OnMouseUpCore(MouseButtonEventArgs e)
        {
            if (drag != Drag.None) { drag = Drag.None; autoScroll.IsEnabled = false; ReleaseMouseCapture(); InvalidateVisual(); }
        }

        protected override void OnMouseLeave(MouseEventArgs e)
        {
            if (hoverV || hoverH) { hoverV = hoverH = false; InvalidateVisual(); }
        }

        public static GridMods ToMods(ModifierKeys k)
        {
            var m = GridMods.None;
            if ((k & ModifierKeys.Shift) != 0) m |= GridMods.Shift;
            if ((k & ModifierKeys.Control) != 0) m |= GridMods.Ctrl;
            if ((k & ModifierKeys.Alt) != 0) m |= GridMods.Alt;
            return m;
        }

        // ------------------------------------------------------------------ test hooks

        /// <summary>Size of the drawn text area for tests and window sizing.</summary>
        public double WidthOfColumn(int c) { return colW[c]; }
    }
}
