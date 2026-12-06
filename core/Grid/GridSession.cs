using System;
using RevitBallet.Core.Query;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace RevitBallet.Core.Grid
{
    /// <summary>
    /// All state and behaviour of a data grid, with no UI framework in it: the rows, the search/filter/sort view,
    /// column visibility and order driven by the search DSL, row and cell selection, the cursor, edit mode and the
    /// key bindings. A UI (WPF today) only draws it and forwards keys, mouse and clipboard.
    /// One instance per grid window, so several grids can be open at once.
    /// </summary>
    public sealed partial class GridSession
    {
        public const int MaxSortKeys = 3;

        readonly string internalIdKey;
        readonly IGridEditHost host;
        readonly Func<IDictionary<string, object>, string> selectionSetsOfRow;
        QuerySchema querySchema;
        Dictionary<object, string> haystackByRow;
        readonly List<string> propertyNames;

        List<Dictionary<string, object>> all;
        List<Dictionary<string, object>> view;
        readonly List<GridColumn> columns = new List<GridColumn>();
        readonly Dictionary<string, int> columnByName = new Dictionary<string, int>(StringComparer.Ordinal);
        List<int> display = new List<int>();

        // row selection (view positions)
        bool[] rowSel = new bool[0];
        int rowSelCount;
        // cell selection (edit mode), key = row << 20 | column
        readonly HashSet<long> cellSel = new HashSet<long>();

        int cursorRow = -1, cursorCol = -1;
        int anchorRow = -1, anchorCol = -1;
        bool editMode;
        bool wasCancelled;
        string searchText = "";
        readonly List<GridSortKey> sort = new List<GridSortKey>();
        readonly HashSet<Dictionary<string, object>> modified = new HashSet<Dictionary<string, object>>();
        readonly Dictionary<Dictionary<string, object>, HashSet<string>> edited = new Dictionary<Dictionary<string, object>, HashSet<string>>();

        // lazily built, only when the first non-empty search arrives
        string[][] indexColumns;
        string[] indexAll;
        string lastVisKey = "";
        HashSet<string> lastVisible;

        public GridSession(
            List<Dictionary<string, object>> entries,
            IEnumerable<string> propertyNames,
            IGridEditHost host,
            string internalIdKey = "__DATAGRID_INTERNAL_ID__",
            Func<string, string> headerFormatter = null,
            Func<string, HashSet<long>> selectionSetLookup = null,
            Func<object, long> foreignIdConverter = null,
            Func<IDictionary<string, object>, string> selectionSetsOfRow = null)
        {
            this.all = entries ?? new List<Dictionary<string, object>>();
            this.view = this.all;
            this.host = host ?? new NullEditHost();
            this.internalIdKey = internalIdKey;
            this.propertyNames = propertyNames.ToList();
            headerFormatter = headerFormatter ?? (s => s);
            foreach (var name in this.propertyNames)
            {
                if (name == internalIdKey || columnByName.ContainsKey(name)) continue;
                var c = new GridColumn { Name = name, Header = headerFormatter(name), Index = columns.Count };
                c.Editable = this.host.IsColumnEditable(name);
                columnByName[name] = c.Index;
                columns.Add(c);
            }
            display = Enumerable.Range(0, columns.Count).ToList();
            this.selectionSetsOfRow = selectionSetsOfRow;
            ResetRowSel();
            // like a freshly bound DataGridView: the first row is current and selected, so Enter right away picks it
            if (view.Count > 0 && columns.Count > 0) { cursorRow = 0; cursorCol = display[0]; anchorRow = 0; anchorCol = cursorCol; SetRow(0, true); }
        }

        // ------------------------------------------------------------------ state

        public IReadOnlyList<GridColumn> Columns { get { return columns; } }
        /// <summary>Visible column indices (into <see cref="Columns"/>) in display order.</summary>
        public IReadOnlyList<int> Display { get { return display; } }
        public IReadOnlyList<Dictionary<string, object>> View { get { return view; } }
        public int RowCount { get { return view.Count; } }
        public int TotalCount { get { return all.Count; } }
        public bool EditMode { get { return editMode; } }
        public bool WasCancelled { get { return wasCancelled; } }
        public string SearchText { get { return searchText; } }
        /// <summary>What is in the search box right now. It runs ahead of <see cref="SearchText"/> while a debounced search has not been applied yet;
        /// key rules that depend on "is the box empty" (Space = next row) must use this one.</summary>
        public string SearchInput { get { return searchInput ?? searchText; } set { searchInput = value; } }
        string searchInput;
        public IReadOnlyList<GridSortKey> Sort { get { return sort; } }
        public int CursorRow { get { return cursorRow; } }
        public int CursorColumn { get { return cursorCol; } }
        public int SelectedRowCount { get { return rowSelCount; } }
        public int SelectedCellCount { get { return cellSel.Count; } }

        int rowsOfCellsVersion = -1, rowsOfCells;
        /// <summary>Number of distinct rows holding a selected cell (edit mode), cached per change: it is read for every status refresh.</summary>
        public int SelectedCellRowCount
        {
            get
            {
                if (rowsOfCellsVersion != Version)
                {
                    var rows = new HashSet<int>();
                    foreach (long k in cellSel) rows.Add((int)(k >> 20));
                    rowsOfCells = rows.Count; rowsOfCellsVersion = Version;
                }
                return rowsOfCells;
            }
        }
        public int ModifiedCount { get { return modified.Count; } }
        public IReadOnlyCollection<Dictionary<string, object>> ModifiedEntries { get { return modified; } }
        /// <summary>Rows per page for PageUp/PageDown; the UI sets it from its height.</summary>
        public int PageRows { get; set; } = 20;
        /// <summary>Bumped on every visible change; the UI redraws when it differs from what it drew.</summary>
        public int Version { get; private set; }
        public event Action Changed;

        /// <summary>Timing of this session, for the performance line in the log.</summary>
        public int RefreshCount { get; private set; }
        public long RefreshTotalMs { get; private set; }
        public long RefreshMaxMs { get; private set; }
        public long IndexMs { get; private set; }

        void Touch() { Version++; var h = Changed; if (h != null) h(); }

        public bool IsRowSelected(int row) { return row >= 0 && row < rowSel.Length && rowSel[row]; }
        public bool IsCellSelected(int row, int col) { return cellSel.Contains(Key(row, col)); }
        static long Key(int row, int col) { return ((long)row << 20) | (uint)col; }

        /// <summary>True when the cell was changed in this session (drawn with a marker).</summary>
        public bool IsEdited(int row, int col)
        {
            HashSet<string> cols;
            return edited.Count > 0 && row >= 0 && row < view.Count && col >= 0 && col < columns.Count
                && edited.TryGetValue(view[row], out cols) && cols.Contains(columns[col].Name);
        }

        /// <summary>Forget which cells carry the edited marker and the modified-entry list (after the host applied them).</summary>
        public void ClearEdited() { edited.Clear(); modified.Clear(); Touch(); }

        public string CellText(int row, int col)
        {
            object v;
            if (row < 0 || row >= view.Count || col < 0 || col >= columns.Count) return "";
            return view[row].TryGetValue(columns[col].Name, out v) && v != null ? v.ToString() : "";
        }

        public IEnumerable<int> SelectedRows()
        {
            for (int i = 0; i < rowSel.Length; i++) if (rowSel[i]) yield return i;
        }

        /// <summary>Selected cells (edit mode), ordered by row then display position.</summary>
        public List<KeyValuePair<int, int>> SelectedCells()
        {
            var pos = DisplayPositions();
            return cellSel
                .Select(k => new KeyValuePair<int, int>((int)(k >> 20), (int)(k & 0xFFFFF)))
                .OrderBy(p => p.Key).ThenBy(p => pos[p.Value])
                .ToList();
        }

        int[] DisplayPositions()
        {
            var pos = new int[columns.Count];
            for (int i = 0; i < pos.Length; i++) pos[i] = int.MaxValue;
            for (int i = 0; i < display.Count; i++) pos[display[i]] = i;
            return pos;
        }

        void ResetRowSel()
        {
            rowSel = new bool[view.Count];
            rowSelCount = 0;
        }

        void SetRow(int row, bool on)
        {
            if (row < 0 || row >= rowSel.Length || rowSel[row] == on) return;
            rowSel[row] = on;
            rowSelCount += on ? 1 : -1;
        }

        void ClearRows()
        {
            if (rowSelCount == 0) return;
            Array.Clear(rowSel, 0, rowSel.Length);
            rowSelCount = 0;
        }

        void ClearSelection() { ClearRows(); cellSel.Clear(); }

        // ------------------------------------------------------------------ initial selection

        /// <summary>Select the given view rows (initial selection of a command); the first becomes the cursor.</summary>
        public void SelectInitial(IEnumerable<int> rows)
        {
            if (rows == null || columns.Count == 0) return;
            bool first = true;
            foreach (int r in rows)
            {
                if (r < 0 || r >= view.Count) continue;
                if (first) { ClearRows(); cursorRow = r; cursorCol = display[0]; anchorRow = r; first = false; }
                SetRow(r, true);
            }
            Touch();
        }

        // ------------------------------------------------------------------ search / filter / sort

        /// <summary>Re-run filter + column directives + sort for the given search text.</summary>
        public void SetSearch(string text)
        {
            text = text ?? "";
            if (text == searchText) return;
            searchText = text;
            Refresh();
        }

        /// <summary>Recompute the view from the current search text and sort keys.</summary>
        public void Refresh()
        {
            var sw = System.Diagnostics.Stopwatch.StartNew();
            RefreshCore();
            long ms = sw.ElapsedMilliseconds;
            RefreshCount++; RefreshTotalMs += ms; if (ms > RefreshMaxMs) RefreshMaxMs = ms;
        }

        void RefreshCore()
        {
            List<Dictionary<string, object>> rows;
            bool ordersRows = false;
            if (string.IsNullOrWhiteSpace(searchText)) { ApplyColumns(null); rows = all; }
            else
            {
                EnsureIndex();
                if (querySchema == null) BuildSchema();
                var result = QueryEngine.Run(all, querySchema, searchText);
                ordersRows = result.OrdersRows;
                ApplyColumns(result.Columns);
                rows = new List<Dictionary<string, object>>(result.Rows.Count);
                foreach (var r in result.Rows) rows.Add((Dictionary<string, object>)r);
            }
            // a query that orders the rows (/sort, /reverse) wins over the header sort keys
            view = sort.Count > 0 && !ordersRows ? Sorted(rows) : rows;
            ResetRowSel();
            cellSel.Clear();
            // like a fresh binding of a grid: first row becomes current (and selected in row mode)
            if (view.Count > 0 && display.Count > 0)
            {
                cursorRow = 0;
                cursorCol = editMode ? FirstEditableDisplayColumn() : display[0];
                anchorRow = 0; anchorCol = cursorCol;
                if (!editMode) SetRow(0, true);
            }
            else { cursorRow = cursorCol = anchorRow = anchorCol = -1; }
            Touch();
        }

        sealed class IndexData { public string[][] Columns; public string[] All; public int Generation; }
        System.Threading.Tasks.Task<IndexData> prewarm;
        int indexGeneration;

        /// <summary>
        /// Build the search index on a pool thread right after the window is up, so the first keystroke does not pay for it.
        /// The task only reads the rows; if they change meanwhile (an edit, a delete, new rows) the result is discarded and rebuilt on demand.
        /// </summary>
        public void PrewarmIndex()
        {
            if (indexColumns != null || prewarm != null) return;
            var rows = all; var props = propertyNames; int gen = indexGeneration;
            prewarm = System.Threading.Tasks.Task.Run(() =>
            {
                var d = new IndexData { Generation = gen };
                SearchIndex.Build(rows, props, out d.Columns, out d.All);
                return d;
            });
        }

        void EnsureIndex()
        {
            if (indexColumns != null) return;
            var sw = System.Diagnostics.Stopwatch.StartNew();
            if (prewarm != null)
            {
                // CPU-only work that never needs this thread: waiting for it cannot deadlock
                var d = prewarm.Result;
                prewarm = null;
                if (d.Generation == indexGeneration) { indexColumns = d.Columns; indexAll = d.All; }
            }
            if (indexColumns == null) SearchIndex.Build(all, propertyNames, out indexColumns, out indexAll);
            haystackByRow = new Dictionary<object, string>(all.Count, new RefEq());
            for (int i = 0; i < all.Count && i < indexAll.Length; i++) haystackByRow[all[i]] = indexAll[i];
            IndexMs += sw.ElapsedMilliseconds;
        }

        /// <summary>Drop the cached lowercase text (call after entries changed outside the session).</summary>
        public void InvalidateIndex() { indexColumns = null; indexAll = null; haystackByRow = null; indexGeneration++; }

        List<Dictionary<string, object>> Sorted(List<Dictionary<string, object>> rows)
        {
            int n = rows.Count;
            var keys = new object[sort.Count][];
            for (int k = 0; k < sort.Count; k++)
            {
                var arr = new object[n];
                string col = sort[k].Column;
                for (int i = 0; i < n; i++) { object v; arr[i] = rows[i].TryGetValue(col, out v) ? v : null; }
                keys[k] = arr;
            }
            var cmp = new NaturalComparer();
            var idx = new int[n];
            for (int i = 0; i < n; i++) idx[i] = i;
            // Array.Sort is unstable: break ties on the original position
            Array.Sort(idx, (a, b) =>
            {
                for (int k = 0; k < keys.Length; k++)
                {
                    int c = cmp.Compare(keys[k][a], keys[k][b]);
                    if (c != 0) return sort[k].Descending ? -c : c;
                }
                return a.CompareTo(b);
            });
            var res = new List<Dictionary<string, object>>(n);
            for (int i = 0; i < n; i++) res.Add(rows[idx[i]]);
            return res;
        }

        /// <summary>Header click: toggle/insert a sort key (newest first, at most three); shift removes it.</summary>
        public void ClickHeader(int col, bool shift)
        {
            if (col < 0 || col >= columns.Count) return;
            string name = columns[col].Name;
            var existing = sort.FirstOrDefault(s => s.Column == name);
            if (shift)
            {
                if (existing != null) sort.Remove(existing);
            }
            else
            {
                if (existing != null) { existing.Descending = !existing.Descending; sort.Remove(existing); }
                else existing = new GridSortKey { Column = name };
                sort.Insert(0, existing);
                if (sort.Count > MaxSortKeys) sort.RemoveRange(MaxSortKeys, sort.Count - MaxSortKeys);
            }
            Refresh();
        }

        // ------------------------------------------------------------------ column visibility / ordering from the DSL

        /// <summary>The query vocabulary of this grid: its columns (names matched ignoring spaces), the per-row text index as the free-text
        /// haystack, and the computed selection-set field when the host supplied one.</summary>
        /// <summary>The query vocabulary of this grid (its columns), for completion.</summary>
        public RevitBallet.Core.Query.QuerySchema Schema { get { if (querySchema == null) BuildSchema(); return querySchema; } }

        /// <summary>Distinct non-empty values the given fields have across all rows, sorted (the value stage of completion).</summary>
        public IEnumerable<string> DistinctValues(IList<string> fields)
        {
            var schema = Schema;
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var row in all)
                foreach (var f in fields)
                {
                    string v = schema.CellText(row, f);
                    if (v != null) set.Add(v.Trim());
                }
            var list = new List<string>(set);
            list.RemoveAll(x => x.Length == 0);
            list.Sort(StringComparer.OrdinalIgnoreCase);
            return list;
        }

        void BuildSchema()
        {
            var schema = QuerySchema.FromColumns(propertyNames);
            schema.IgnoreSpacesInNames = true;
            // read the field on every call: the index is rebuilt after edits and ReplaceEntries
            schema.Haystack = row => { string t; var m = haystackByRow; return m != null && m.TryGetValue(row, out t) ? t : ""; };
            if (selectionSetsOfRow != null && !propertyNames.Contains("Selection Set"))
                schema.AddVirtualField("Selection Set", selectionSetsOfRow);
            querySchema = schema;
        }

        sealed class RefEq : IEqualityComparer<object>
        {
            public new bool Equals(object x, object y) { return ReferenceEquals(x, y); }
            public int GetHashCode(object o) { return System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(o); }
        }

        /// <summary>Show exactly these columns in this order (null = all, original order). A name the grid has no column for (a computed field) is skipped.</summary>
        void ApplyColumns(List<string> names)
        {
            string key = names == null ? "*" : string.Join("\u0001", names);
            if (key == lastVisKey) return;
            lastVisKey = key;
            if (names == null) display = Enumerable.Range(0, columns.Count).ToList();
            else
            {
                display = new List<int>();
                foreach (var n in names) { int idx; if (columnByName.TryGetValue(n, out idx) && !display.Contains(idx)) display.Add(idx); }
            }
            lastVisible = new HashSet<string>(display.Select(i => columns[i].Name));
            if (display.Count > 0 && !display.Contains(cursorCol)) { cursorCol = display[0]; anchorCol = cursorCol; }
        }

        int FirstEditableDisplayColumn()
        {
            foreach (int c in display) if (columns[c].Editable) return c;
            return display.Count > 0 ? display[0] : -1;
        }

        // ------------------------------------------------------------------ results

        /// <summary>Entries the command gets back: selected rows (row mode) or the rows of selected cells (edit mode).</summary>
        public List<Dictionary<string, object>> SelectedEntries()
        {
            var res = new List<Dictionary<string, object>>();
            if (editMode)
            {
                foreach (int r in cellSel.Select(k => (int)(k >> 20)).Distinct().OrderBy(r => r))
                    if (r < view.Count) res.Add(view[r]);
            }
            else foreach (int r in SelectedRows()) res.Add(view[r]);
            return res;
        }

        public void MarkCancelled() { wasCancelled = true; }

        /// <summary>Replace all rows (the model changed under an open grid). Search, sort and edit mode stay; selection resets like after a filter.</summary>
        public void ReplaceEntries(List<Dictionary<string, object>> entries)
        {
            all = entries ?? new List<Dictionary<string, object>>();
            edited.Clear(); modified.Clear();
            InvalidateIndex();
            Refresh();
        }

        /// <summary>Remove entries (after the host deleted them) and rebuild the view.</summary>
        public void RemoveEntries(IEnumerable<Dictionary<string, object>> entries)
        {
            var gone = new HashSet<Dictionary<string, object>>(entries);
            if (gone.Count == 0) return;
            all = all.Where(e => !gone.Contains(e)).ToList();
            InvalidateIndex();
            Refresh();
        }

        // ------------------------------------------------------------------ export / copy

        public static string CsvQuote(string value)
        {
            if (value == null) return "";
            if (value.Contains(",") || value.Contains("\"") || value.Contains("\n") || value.Contains("\r"))
                return "\"" + value.Replace("\"", "\"\"") + "\"";
            return value;
        }

        /// <summary>The current view (visible columns in display order) as CSV, header first.</summary>
        public string ToCsv()
        {
            var sb = new StringBuilder();
            sb.AppendLine(string.Join(",", display.Select(c => CsvQuote(columns[c].Header))));
            foreach (var row in view)
                sb.AppendLine(string.Join(",", display.Select(c =>
                {
                    object v; return CsvQuote(row.TryGetValue(columns[c].Name, out v) && v != null ? v.ToString() : "");
                })));
            return sb.ToString();
        }

        /// <summary>Selection as tab separated text: with a header line for rows, bare cells in edit mode.</summary>
        public string SelectionAsText()
        {
            var sb = new StringBuilder();
            if (editMode)
            {
                var cells = SelectedCells();
                int i = 0;
                while (i < cells.Count)
                {
                    int r = cells[i].Key; var line = new List<string>();
                    while (i < cells.Count && cells[i].Key == r) { line.Add(CellText(r, cells[i].Value)); i++; }
                    sb.Append(string.Join("\t", line)).Append("\r\n");
                }
            }
            else
            {
                if (rowSelCount == 0) return "";
                sb.Append(string.Join("\t", display.Select(c => columns[c].Header))).Append("\r\n");
                foreach (int r in SelectedRows())
                    sb.Append(string.Join("\t", display.Select(c => CellText(r, c)))).Append("\r\n");
            }
            return sb.ToString();
        }
    }
}
