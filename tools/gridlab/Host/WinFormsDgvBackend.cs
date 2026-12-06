using System;
using System.Collections.Generic;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace GridLab
{
    /// <summary>The current implementation's style: stock DataGridView, virtual mode, white, 18 px rows, FullRowSelect.</summary>
    internal sealed class WinFormsDgvBackend : IGridBackend
    {
        public string Name { get { return "winforms-dgv"; } }
        public long ExternalMemoryBytes { get { return 0; } }
        readonly WinFormsThread ui = new WinFormsThread();
        Form form; DataGridView grid; TextBox search; List<Dictionary<string, object>> rows; GridData data;

        public Task OpenAsync(GridData d, List<Dictionary<string, object>> r)
        {
            data = d; rows = r;
            return ui.Run(() =>
            {
                form = new Form { StartPosition = FormStartPosition.Manual, Location = new Point(50, 50), Size = new Size(1000, 700), BackColor = Color.White, Text = "winforms-dgv" };
                grid = new DataGridView
                {
                    Dock = DockStyle.Fill, SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = true, ReadOnly = true, AutoGenerateColumns = false,
                    RowHeadersVisible = false, AllowUserToAddRows = false, AllowUserToResizeRows = false, BackgroundColor = Color.White, VirtualMode = true, ShowCellToolTips = false
                };
                grid.RowTemplate.Height = 18;
                foreach (var c in d.Columns) grid.Columns.Add(new DataGridViewTextBoxColumn { Name = c, HeaderText = c.ToLowerInvariant(), SortMode = DataGridViewColumnSortMode.Programmatic });
                grid.CellValueNeeded += (s, e) => { if (e.RowIndex >= 0 && e.RowIndex < rows.Count) { object v; e.Value = rows[e.RowIndex].TryGetValue(grid.Columns[e.ColumnIndex].Name, out v) ? v : null; } };
                search = new TextBox { Dock = DockStyle.Top, BorderStyle = BorderStyle.FixedSingle };
                form.Controls.Add(grid); form.Controls.Add(search);
                grid.RowCount = rows.Count;
                if (UiMode.Owner != IntPtr.Zero) form.Show(new Win32Owner(UiMode.Owner)); else form.Show(); if (grid.Columns.Count < 20) grid.AutoResizeColumns();   // the real grid does exactly this
                form.Refresh();
            });
        }
        public Task SetRowsAsync(List<Dictionary<string, object>> r) { return ui.Run(() => { rows = r; grid.RowCount = 0; grid.RowCount = r.Count; grid.Refresh(); }); }
        public Task ScrollToAsync(int first) { return ui.Run(() => { if (grid.RowCount > 0) grid.FirstDisplayedScrollingRowIndex = Math.Min(first, grid.RowCount - 1); grid.Refresh(); }); }
        public Task SelectAllAsync() { return ui.Run(() => { grid.SelectAll(); grid.Refresh(); }); }
        public Task SelectRowsAsync(int[] r) { return ui.Run(() => { grid.ClearSelection(); foreach (var i in r) if (i < grid.RowCount) grid.Rows[i].Selected = true; grid.Refresh(); }); }
        public Task FocusSearchAsync() { return ui.Run(() => { form.Activate(); search.Focus(); }); }
        public Task<string> GetSearchTextAsync() { return ui.Run(() => search.Text); }
        public Task<IntPtr> GetHandleAsync() { return ui.Run(() => form.Handle); }
        public Task CloseAsync() { return ui.Run(() => { form.Close(); form.Dispose(); }); }
    }
}
