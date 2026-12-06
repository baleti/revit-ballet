using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using System.Windows.Interop;
using RevitBallet.Commands.GridUi;
using RevitBallet.Core.Grid;

namespace RevitBallet.Commands;

public partial class CustomGUIs
{
    // ──────────────────────────────────────────────────────────────
    //  WPF grid: glue between GridSession/GridWindow and the Revit side
    //  (pending edits, validation, advanced edit dialog, delete callback).
    // ──────────────────────────────────────────────────────────────

    /// <summary>Which grid implementation DataGrid() uses: "wpf" (new) or "legacy" (WinForms DataGridView).
    /// Set with the REVIT_BALLET_DATAGRID_UI environment variable or the first word of runtime/datagrid-ui.</summary>
    internal static string DataGridUiMode()
    {
        try
        {
            string env = Environment.GetEnvironmentVariable("REVIT_BALLET_DATAGRID_UI");
            if (!string.IsNullOrWhiteSpace(env)) return env.Trim().ToLowerInvariant();
            string file = Path.Combine(PathHelper.RuntimeDirectory, "datagrid-ui");
            if (File.Exists(file)) return File.ReadAllText(file).Trim().ToLowerInvariant();
        }
        catch { }
        return DefaultDataGridUi;
    }

    private static bool _wpfWindowShown;

    internal const string DefaultDataGridUi = "wpf";

    private static string DataGridSetting(string name, string fallback)
    {
        try
        {
            string env = Environment.GetEnvironmentVariable("REVIT_BALLET_" + name.ToUpperInvariant().Replace('-', '_'));
            if (!string.IsNullOrWhiteSpace(env)) return env.Trim();
            string file = Path.Combine(PathHelper.RuntimeDirectory, name);
            if (File.Exists(file)) return File.ReadAllText(file).Trim();
        }
        catch { }
        return fallback;
    }

    // The pending-edit state (_pendingCellEdits, _modifiedEntries) is static, so only one grid may be in edit mode at a time.
    private static GridSession _editOwner;

    private sealed class RevitEditHost : IGridEditHost
    {
        public GridSession Session;
        public bool CanEdit { get { return _hasRevitApiAccess && (_editOwner == null || _editOwner == Session); } }
        public void EditModeChanged(bool on)
        {
            if (on) _editOwner = Session;
            else if (_editOwner == Session) _editOwner = null;
        }
        public bool IsColumnEditable(string column) { return CustomGUIs.IsColumnEditable(column); }
        public bool Validate(ref string newValue, string original, string column, Dictionary<string, object> row)
        {
            return ValidateEdit(ref newValue, original, column, row);
        }
        public void Record(Dictionary<string, object> row, string column, string newValue)
        {
            _pendingCellEdits[GetEditKey(row, column)] = newValue;
            _modifiedEntries.Add(row);
        }
        public void BeginBatch() { _validationCache.Clear(); }
    }

    private sealed class Win32Owner : System.Windows.Forms.IWin32Window
    {
        public IntPtr Handle { get; private set; }
        public Win32Owner(IntPtr h) { Handle = h; }
    }

    private static void PrepareGridState(List<Dictionary<string, object>> entries, List<string> propertyNames)
    {
        ColumnHandlerRegistry.InvalidateViewportCache();
        AssignInternalIdsToEntries(entries);
        EnsureElementIdObjectInRows(entries);
        _cachedOriginalData = entries;
        _cachedFilteredData = entries;
        _searchIndexByColumn = null;
        _searchIndexAllColumns = null;
        _lastVisibleColumns.Clear();
        _lastColumnVisibilityFilter = "";
        _selectionSetCache.Clear();
        _currentFontSize = 9f;
        ResetEditMode();
        ResetEditsAppliedFlag();
    }

    private static GridSession NewSession(List<Dictionary<string, object>> entries, List<string> propertyNames, out RevitEditHost host)
    {
        host = new RevitEditHost();
        var session = new GridSession(entries, propertyNames, host, INTERNAL_ID_KEY, FormatColumnHeader,
            GetSelectionSetElementIds, obj => obj is Autodesk.Revit.DB.ElementId eid ? eid.AsLong() : 0, SelectionSetsOfRow);
        host.Session = session;
        return session;
    }

    /// <summary>Builds the window for a session and wires the Revit-side handlers. Not shown yet.</summary>
    private static GridWindow NewGridWindow(GridSession session, string commandName, bool spanAllScreens,
        Func<List<Dictionary<string, object>>, bool> onDeleteEntries, RevitEditHost host = null)
    {
        var win = new GridWindow(session, GridTheme.For(DataGridSetting("datagrid-theme", "revit")), commandName);
        win.PendingEditsCount = () => _pendingCellEdits.Count;
        win.DeleteHandler = onDeleteEntries;
        win.AdvancedEditHandler = () => WpfAdvancedEdit(win);
        win.ExportHandler = csv => WpfExportCsv(win, csv);
        win.EditUnavailableHandler = () => MessageBox.Show(new Win32Owner(win.Handle),
            _hasRevitApiAccess
                ? "Another data grid is in edit mode.\n\nLeave edit mode there first (Esc)."
                : "Edit mode is not available when running outside Revit.\n\nThis launcher is for command selection only.",
            "Edit Mode Unavailable", MessageBoxButtons.OK, MessageBoxIcon.Information);
        win.InfoHandler = msg => MessageBox.Show(new Win32Owner(win.Handle), msg, "Paste", MessageBoxButtons.OK, MessageBoxIcon.Information);
        if (_revitWindowHandle != IntPtr.Zero) new WindowInteropHelper(win).Owner = _revitWindowHandle;
        win.SourceInitialized += (s, e) =>
        {
            var screen = GetRevitScreen();
            win.PlaceOn(spanAllScreens ? System.Windows.Forms.Screen.AllScreens.Select(sc => sc.WorkingArea).Aggregate(System.Drawing.Rectangle.Union)
                                       : screen.WorkingArea, spanAllScreens);
        };
        return win;
    }

    private static void WpfAdvancedEdit(GridWindow win)
    {
        var s = win.Session;
        var cells = s.SelectedCells().Where(c => s.Columns[c.Value].Editable).ToList();
        var owner = new Win32Owner(win.Handle);
        if (cells.Count == 0)
        {
            MessageBox.Show(owner, "No editable cells selected. Editable columns are highlighted in green.", "Edit Mode",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        _validationCache.Clear();
        var currentValues = cells.Select(c => s.CellText(c.Key, c.Value)).ToList();
        var dataRows = cells.Select(c => s.View[c.Key]).ToList();
        using (var dlg = new AdvancedEditDialog(currentValues, dataRows, "Edit Cells"))
        {
            if (dlg.ShowDialog(owner) != DialogResult.OK) return;
            s.BeginBatch();
            for (int i = 0; i < cells.Count; i++)
            {
                string original = currentValues[i];
                string newValue = TransformValue(original, dlg, dataRows[i]);
                if (newValue != original) s.ApplyValue(cells[i].Key, cells[i].Value, newValue);
            }
            s.Touched();
        }
    }

    private static void WpfExportCsv(GridWindow win, string csv)
    {
        string storagePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "revit-ballet", "runtime", "DataGrid-last-export-location");
        string initialPath = File.Exists(storagePath) ? File.ReadAllText(storagePath).Trim() : "";
        var sfd = new SaveFileDialog { Filter = "CSV Files|*.csv", Title = "Export DataGrid to CSV", DefaultExt = "csv" };
        string dir = string.IsNullOrEmpty(initialPath) ? null : Path.GetDirectoryName(initialPath);
        if (dir != null && Directory.Exists(dir)) { sfd.InitialDirectory = dir; sfd.FileName = Path.GetFileName(initialPath); }
        else { sfd.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop); sfd.FileName = "DataGridExport.csv"; }
        if (sfd.ShowDialog(new Win32Owner(win.Handle)) != DialogResult.OK) return;
        try
        {
            File.WriteAllText(sfd.FileName, csv);
            Directory.CreateDirectory(Path.GetDirectoryName(storagePath));
            File.WriteAllText(storagePath, sfd.FileName);
        }
        catch (Exception ex) { MessageBox.Show("Error exporting: " + ex.Message); }
    }

    /// <summary>The WPF implementation of <see cref="DataGrid"/>: same contract, same result rules.</summary>
    private static List<Dictionary<string, object>> DataGridWpf(
        List<Dictionary<string, object>> entries,
        List<string> propertyNames,
        bool spanAllScreens,
        List<int> initialSelectionIndices,
        Func<List<Dictionary<string, object>>, bool> onDeleteEntries,
        string commandName,
        bool returnAllEntries)
    {
        var perfTotal = System.Diagnostics.Stopwatch.StartNew();
        PrepareGridState(entries, propertyNames);
        RevitEditHost host;
        var session = NewSession(entries, propertyNames, out host);
        session.SelectInitial(initialSelectionIndices);
        var win = NewGridWindow(session, commandName, spanAllScreens, onDeleteEntries, host);

        List<Dictionary<string, object>> selected = new List<Dictionary<string, object>>();
        win.Accepted += () => { selected = session.SelectedEntries(); };
        int firstSelected = session.SelectedRows().DefaultIfEmpty(-1).First();
        long toShownMs = -1;
        win.Loaded += (s, e) =>
        {
            toShownMs = perfTotal.ElapsedMilliseconds;
            if (firstSelected >= 0) win.Grid.ScrollRowToCenter(firstSelected);
        };

        _wpfWindowShown = true;
        win.ShowDialog();
        host.EditModeChanged(false);
        perfTotal.Stop();
        Log.Info("DataGridPerf", $"ui=wpf command={commandName ?? "?"} rows={entries.Count} cols={propertyNames.Count} indexMs={session.IndexMs} toShownMs={toShownMs} " +
            $"filters={session.RefreshCount} filterAvgMs={(session.RefreshCount > 0 ? session.RefreshTotalMs / session.RefreshCount : 0)} filterMaxMs={session.RefreshMaxMs} openMs={perfTotal.ElapsedMilliseconds}");

        if (session.WasCancelled) _wasCancelled = true;
        if (HasPendingEdits() && _currentUIDoc != null && !_wasCancelled)
        {
            try { ApplyCellEditsToEntities(); }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine($"Auto-apply edits failed: {ex.Message}"); }
        }

        // Escape cancels everything: nothing is applied, so nothing may be handed back as "modified" (the WinForms grid still returned them)
        if (_wasCancelled) return new List<Dictionary<string, object>>();
        if (returnAllEntries) return session.View.ToList();
        if (_modifiedEntries.Count > 0) return _modifiedEntries.ToList();
        return selected;
    }
}
