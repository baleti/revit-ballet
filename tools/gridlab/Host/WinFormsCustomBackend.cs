using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace GridLab
{
    /// <summary>Custom-drawn double-buffered WinForms control in the desktop theme (rounded selection, header, thin scrollbar-free).</summary>
    internal sealed class WinFormsCustomBackend : IGridBackend
    {
        public string Name { get { return "winforms-custom"; } }
        public long ExternalMemoryBytes { get { return 0; } }
        readonly WinFormsThread ui = new WinFormsThread();
        Form form; Canvas canvas; TextBox search; GridData data;

        internal static PrivateFontCollection Fonts;
        internal static FontFamily Family()
        {
            if (Fonts == null)
            {
                Fonts = new PrivateFontCollection();
                var f = Path.Combine(LabPaths.BaseDir, "fonts", "JetBrainsMono-Regular.ttf");
                if (File.Exists(f)) Fonts.AddFontFile(f);
            }
            return Fonts.Families.Length > 0 ? Fonts.Families[0] : new FontFamily("Consolas");
        }

        sealed class Canvas : Control
        {
            public GridModel M; readonly Font font; readonly Font bold;
            readonly SolidBrush bg = new SolidBrush(ColorTranslator.FromHtml(Theme.Surface)), alt = new SolidBrush(ColorTranslator.FromHtml(Theme.SurfaceAlt)),
                head = new SolidBrush(ColorTranslator.FromHtml(Theme.Header)), sel = new SolidBrush(ColorTranslator.FromHtml(Theme.Selection)),
                txt = new SolidBrush(ColorTranslator.FromHtml(Theme.Text)), dim = new SolidBrush(ColorTranslator.FromHtml(Theme.TextDim)), prim = new SolidBrush(ColorTranslator.FromHtml(Theme.Primary));
            readonly Pen line = new Pen(ColorTranslator.FromHtml(Theme.Outline));
            readonly StringFormat sf = new StringFormat(StringFormatFlags.NoWrap | StringFormatFlags.NoClip) { Trimming = StringTrimming.EllipsisCharacter, LineAlignment = StringAlignment.Center };
            public int Paints;
            public Canvas()
            {
                SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                font = new Font(Family(), 9.5f, FontStyle.Regular); bold = new Font(Family(), 9.5f, FontStyle.Bold);
            }
            protected override void OnMouseWheel(MouseEventArgs e) { M.ScrollY = Math.Max(0, Math.Min(M.ScrollY - e.Delta / 120 * M.RowHeight * 3, Math.Max(0, M.ContentHeight - (Height - M.HeaderHeight)))); Invalidate(); }
            protected override void OnPaint(PaintEventArgs e)
            {
                Paints++;
                var g = e.Graphics; g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit; g.SmoothingMode = SmoothingMode.AntiAlias;
                g.FillRectangle(bg, ClientRectangle);
                if (M == null) return;
                int bodyH = Height - M.HeaderHeight, first = M.FirstRow(bodyH), last = M.LastRow(bodyH);
                g.SetClip(new Rectangle(0, M.HeaderHeight, Width, bodyH));
                for (int r = first; r <= last; r++)
                {
                    int y = M.HeaderHeight + r * M.RowHeight - M.ScrollY;
                    if ((r & 1) == 1) g.FillRectangle(alt, 0, y, Width, M.RowHeight);
                    if (M.Selected[r])
                    {
                        using (var path = Round(new Rectangle(4 - 0, y + 1, Width - 8, M.RowHeight - 2), 6)) g.FillPath(sel, path);
                        g.FillRectangle(prim, 4, y + 5, 3, M.RowHeight - 10);
                    }
                    int x = 12 - M.ScrollX;
                    for (int c = 0; c < M.ColWidth.Length; c++)
                    {
                        int w = M.ColWidth[c];
                        if (x + w > 0 && x < Width) g.DrawString(M.Cell(r, c), font, txt, new RectangleF(x, y, w - 8, M.RowHeight), sf);
                        x += w;
                    }
                }
                g.ResetClip();
                g.FillRectangle(head, 0, 0, Width, M.HeaderHeight);
                g.DrawLine(line, 0, M.HeaderHeight - 1, Width, M.HeaderHeight - 1);
                int hx = 12 - M.ScrollX;
                for (int c = 0; c < M.ColWidth.Length; c++)
                {
                    if (hx + M.ColWidth[c] > 0 && hx < Width) g.DrawString(M.Data.Columns[c].ToLowerInvariant(), bold, dim, new RectangleF(hx, 0, M.ColWidth[c] - 8, M.HeaderHeight), sf);
                    hx += M.ColWidth[c];
                }
            }
            static GraphicsPath Round(Rectangle r, int rad)
            {
                var p = new GraphicsPath(); int d = rad * 2;
                p.AddArc(r.X, r.Y, d, d, 180, 90); p.AddArc(r.Right - d, r.Y, d, d, 270, 90); p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90); p.AddArc(r.X, r.Bottom - d, d, d, 90, 90); p.CloseFigure();
                return p;
            }
        }

        public Task OpenAsync(GridData d, List<Dictionary<string, object>> rows)
        {
            data = d;
            return ui.Run(() =>
            {
                form = new Form { StartPosition = FormStartPosition.Manual, Location = new Point(50, 50), Size = new Size(1000, 700), BackColor = ColorTranslator.FromHtml(Theme.Surface), Text = "winforms-custom" };
                canvas = new Canvas { Dock = DockStyle.Fill };
                canvas.M = new GridModel(d, rows, 7.6);
                search = new TextBox { Dock = DockStyle.Top, BorderStyle = BorderStyle.FixedSingle, BackColor = ColorTranslator.FromHtml(Theme.Header), ForeColor = ColorTranslator.FromHtml(Theme.Text), Font = new Font(Family(), 10f) };
                form.Controls.Add(canvas); form.Controls.Add(search); if (UiMode.Owner != IntPtr.Zero) form.Show(new Win32Owner(UiMode.Owner)); else form.Show(); canvas.Refresh();
            });
        }
        public Task SetRowsAsync(List<Dictionary<string, object>> r) { return ui.Run(() => { canvas.M.SetRows(r); canvas.Refresh(); }); }
        public Task ScrollToAsync(int first) { return ui.Run(() => { canvas.M.ScrollToRow(first, canvas.Height - canvas.M.HeaderHeight); canvas.Refresh(); }); }
        public Task SelectAllAsync() { return ui.Run(() => { canvas.M.SelectAll(); canvas.Refresh(); }); }
        public Task SelectRowsAsync(int[] r) { return ui.Run(() => { canvas.M.Selected.SetAll(false); foreach (var i in r) if (i < canvas.M.Selected.Length) canvas.M.Selected[i] = true; canvas.Refresh(); }); }
        public Task FocusSearchAsync() { return ui.Run(() => { form.Activate(); search.Focus(); }); }
        public Task<string> GetSearchTextAsync() { return ui.Run(() => search.Text); }
        public Task<IntPtr> GetHandleAsync() { return ui.Run(() => form.Handle); }
        public Task CloseAsync() { return ui.Run(() => { form.Close(); form.Dispose(); }); }
    }
}
