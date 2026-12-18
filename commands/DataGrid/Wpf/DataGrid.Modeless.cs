using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using RevitBallet.Commands.GridUi;
using RevitBallet.Core.Grid;

namespace RevitBallet.Commands;

/// <summary>Handle of an open modeless data grid.</summary>
public sealed class ModelessGrid
{
    internal GridWindow Window;
    internal GridSession Session;
    internal object UIDocument;              // Autodesk.Revit.UI.UIDocument the grid was opened for (object: no RevitAPIUI in signatures)
    public string CommandName { get; internal set; }
    public bool IsOpen { get; internal set; }
    /// <summary>Raised on the UI thread when the window closed.</summary>
    public event Action Closed;
    internal void RaiseClosed() { var h = Closed; if (h != null) h(); }

    /// <summary>Bring the window to the front and focus its search box.</summary>
    public void Activate()
    {
        if (!IsOpen) return;
        if (Window.WindowState == System.Windows.WindowState.Minimized) Window.WindowState = System.Windows.WindowState.Normal;
        Window.FocusSearch();
    }

    public void Close() { if (IsOpen) Window.Close(); }

    /// <summary>Replace the rows (the model changed). Search text, sort and edit mode are kept.</summary>
    public void Refresh(List<Dictionary<string, object>> entries)
    {
        if (!IsOpen) return;
        CustomGUIs.PrepareModelessEntries(entries, UIDocument);
        Session.ReplaceEntries(entries);
        Window.Grid.FitAllColumns();
        Window.Grid.InvalidateVisual();
        Window.RefreshStatus();
        Window.ClearStale();
    }
}

public partial class CustomGUIs
{
    // ──────────────────────────────────────────────────────────────
    //  Modeless data grid: stays open next to Revit; actions run through ExternalEvent
    // ──────────────────────────────────────────────────────────────

    private static readonly Dictionary<string, ModelessGrid> _openModeless = new Dictionary<string, ModelessGrid>();
    private static bool _closingHooked;
    private static int _modelessSeq;

    internal static void PrepareModelessEntries(List<Dictionary<string, object>> entries, object uidoc)
    {
        AssignInternalIdsToEntries(entries);
        EnsureElementIdObjectInRows(entries);
        // edits must go to the document the grid was opened for, even after the user switches documents: entries carry it explicitly
        var doc = (uidoc as Autodesk.Revit.UI.UIDocument)?.Document;
        if (doc == null) return;
        foreach (var e in entries) if (!e.ContainsKey("__Document")) e["__Document"] = doc;
    }

    /// <summary>
    /// Shows the data grid WITHOUT blocking: the window stays open while the user keeps working in Revit, and the command returns at once.
    /// Enter / double click (and Space with an empty search) hand the selected entries to <paramref name="onActivate"/>, which runs in a valid
    /// Revit API context (ExternalEvent), so it may open transactions, change the selection or switch views; the grid stays open unless
    /// <paramref name="closeOnActivate"/>. Edits stay pending (apply on demand, the default) until Ctrl+Space (grid stays open) or Enter (closes); Esc discards. Pass applyOnDemand: false for live apply.
    /// Calling it again for the same <paramref name="commandName"/> brings the open window to the front instead of opening a second one, unless <paramref name="allowMultiple"/> (each call then opens its own grid).
    /// Must be called from a Revit command (API context); returns null when there is nothing to show.
    /// </summary>
    public static ModelessGrid DataGridModeless(
        List<Dictionary<string, object>> entries,
        List<string> propertyNames,
        string commandName,
        Action<List<Dictionary<string, object>>> onActivate,
        bool closeOnActivate = false,
        Func<List<Dictionary<string, object>>, bool> onDeleteEntries = null,
        List<int> initialSelectionIndices = null,
        Action onEditsApplied = null,
        bool applyOnDemand = true,
        bool refreshIfOpen = false,
        Action<List<Dictionary<string, object>>> onSelectInRevit = null,
        bool reloadOnModelChange = false,
        bool allowMultiple = false)
    {
        if (entries == null || propertyNames == null || propertyNames.Count == 0) return null;
        if (string.IsNullOrWhiteSpace(commandName)) commandName = InferCommandNameFromCallStack();
        ModelessGrid existing;
        // allowMultiple: every call opens its own window (registered under a unique key), never reuses the open one
        string key = commandName;
        if (allowMultiple) key = commandName + "#" + (++_modelessSeq);
        if (!allowMultiple && !string.IsNullOrWhiteSpace(commandName) && _openModeless.TryGetValue(commandName, out existing) && existing.IsOpen)
        {
            if (refreshIfOpen && !HasPendingEdits()) existing.Refresh(entries);
            if (!_quietRefresh) existing.Activate();
            return existing;
        }

        var dispatcher = ApiDispatcher.Get();       // needs the API context of the calling command
        var uidoc = CurrentUIDoc;
        ColumnHandlerRegistry.InvalidateViewportCache();
        PrepareModelessEntries(entries, uidoc);
        _selectionSetCache.Clear();
        if (_openModeless.Count == 0) { ResetEditMode(); ResetEditsAppliedFlag(); }

        RevitEditHost host;
        var session = NewSession(entries, propertyNames, out host);
        session.SelectInitial(initialSelectionIndices);
        int firstSelected = session.SelectedRows().DefaultIfEmpty(-1).First();
        var win = NewGridWindow(session, commandName, false, onDeleteEntries, host);
        // the blocking grid scrolled the initial selection (e.g. the open sheet) into view; without this it is selected but off screen
        if (firstSelected >= 0) win.Loaded += (s, e) => win.Grid.ScrollRowToCenter(firstSelected);
        win.Modeless = true;
        if (allowMultiple) win.Cascade(_openModeless.Values.Count(g => g.IsOpen && g.CommandName == commandName) % 8);
        win.ApplyOnDemand = applyOnDemand;
        if (onSelectInRevit != null) win.SelectInRevit = rows => dispatcher.Post(app => { try { onSelectInRevit(rows); } catch (Exception ex) { ReportModelessError("select in Revit", ex); } });
        var grid = new ModelessGrid { Window = win, Session = session, UIDocument = uidoc, CommandName = commandName, IsOpen = true };
        if (!string.IsNullOrWhiteSpace(key)) _openModeless[key] = grid;
        HookDocumentClosing(dispatcher);
        if (reloadOnModelChange) HookDocumentChanged((uidoc as Autodesk.Revit.UI.UIDocument)?.Application);

        win.Accepted += () =>
        {
            var selected = session.SelectedEntries();
            // Enter: pending edits go to the model first, then the action runs, all in one API context
            dispatcher.Post(app =>
            {
                if (applyOnDemand) ApplyPendingInApiContext(grid, onEditsApplied);
                if (onActivate != null) { try { onActivate(selected); } catch (Exception ex) { ReportModelessError("action", ex); } }
            });
            // Enter always closes the grid; Ctrl+Space (KeepOpenRequested) acts on the rows and leaves it open
            if (!win.KeepOpenRequested) win.Dispatcher.BeginInvoke(new Action(() => win.Close()));
        };
        if (applyOnDemand) win.ApplyRequested += () => ApplyEditsLive(grid, dispatcher, onEditsApplied);
        else win.EditsCommitted += () => ApplyEditsLive(grid, dispatcher, onEditsApplied);
        win.Closed += (s, e) =>
        {
            grid.IsOpen = false;
            if (applyOnDemand && !win.WasAccepted) { _pendingCellEdits.Clear(); _modifiedEntries.Clear(); }      // Esc or close: the pending edits are dropped
            if (!string.IsNullOrWhiteSpace(key) && _openModeless.TryGetValue(key, out var cur) && cur == grid) _openModeless.Remove(key);
            host.EditModeChanged(false);
            grid.RaiseClosed();
        };
        if (reloadOnModelChange && !string.IsNullOrWhiteSpace(commandName))
        {
            // the list follows the model: a change shows the badge (or refreshes at once when the setting says so), F5 re-runs the command
            win.LiveUpdate = () => string.Equals(DataGridSetting("datagrid-live-update", "false"), "true", StringComparison.OrdinalIgnoreCase);
            win.RefreshRequested += () => { if (!HasPendingEdits()) dispatcher.Post(app => RerunCommandQuietly(commandName, app)); };
        }
        win.Show();
        win.FocusSearch();
        return grid;
    }

    /// <summary>True when grids should stay open (modeless): the WPF grid is on and datagrid-modeless is not set to false.</summary>
    public static bool DataGridModelessEnabled()
    {
        return DataGridUiMode() == "wpf" && !string.Equals(DataGridSetting("datagrid-modeless", "true"), "false", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// For commands whose job after the grid is to act on the chosen rows (open a view or sheet, select elements ...): one call that is modeless
    /// when that is available (the grid stays open, Enter runs <paramref name="activate"/> through ExternalEvent, edits are applied live and
    /// <paramref name="onEditsApplied"/> follows each application) and otherwise the blocking grid followed by the same action, as before.
    /// </summary>
    public static void DataGridNavigator(
        List<Dictionary<string, object>> entries,
        List<string> propertyNames,
        List<int> initialSelectionIndices,
        Action<List<Dictionary<string, object>>> activate,
        Action onEditsApplied = null,
        string commandName = null)
    {
        if (string.IsNullOrWhiteSpace(commandName)) commandName = InferCommandNameFromCallStack();
        if (DataGridModelessEnabled())
        {
            try
            {
                if (DataGridModeless(entries, propertyNames, commandName, activate, false, null, initialSelectionIndices, onEditsApplied, refreshIfOpen: true, reloadOnModelChange: true) != null) return;
            }
            catch (Exception ex) when (ex is Autodesk.Revit.Exceptions.InvalidOperationException)
            {
                Log.Info("DataGridModeless", "no API context for the ExternalEvent, using the blocking grid: " + ex.Message);
            }
        }
        var selected = DataGrid(entries, propertyNames, false, initialSelectionIndices, null, false, commandName, false);
        if (WereEditsApplied() && onEditsApplied != null) onEditsApplied();
        if (selected != null && selected.Count > 0) activate(selected);
    }

    /// <summary>Close every open modeless grid (document closing, shutdown).</summary>
    public static void CloseModelessGrids()
    {
        foreach (var g in _openModeless.Values.ToList()) g.Close();
    }

    private static void HookDocumentClosing(ApiDispatcher dispatcher)
    {
        if (_closingHooked) return;
        _closingHooked = true;
        try
        {
            var uiapp = (CurrentUIDoc as Autodesk.Revit.UI.UIDocument)?.Application;
            if (uiapp == null) return;
            // grids hold elements of their document: close them with it, or later edits would hit a dead document
            uiapp.Application.DocumentClosing += (s, e) =>
            {
                foreach (var g in _openModeless.Values.ToList())
                {
                    var d = (g.UIDocument as Autodesk.Revit.UI.UIDocument)?.Document;
                    if (d != null && d.Equals(e.Document)) g.Window.Dispatcher.BeginInvoke(new Action(() => g.Close()));
                }
            };
        }
        catch (Exception ex) { Log.Info("DataGridModeless", "could not hook DocumentClosing: " + ex.Message); }
    }

    [ThreadStatic] private static bool _quietRefresh;
    private static bool _changedHooked;

    /// <summary>The model changed: every open grid that follows the model learns about it.</summary>
    private static void HookDocumentChanged(Autodesk.Revit.UI.UIApplication uiapp)
    {
        if (_changedHooked || uiapp == null) return;
        _changedHooked = true;
        try
        {
            uiapp.Application.DocumentChanged += (s, e) =>
            {
                var doc = e.GetDocument();
                foreach (var g in _openModeless.Values.ToList())
                {
                    if (!g.Window.Refreshable) continue;
                    var d = (g.UIDocument as Autodesk.Revit.UI.UIDocument)?.Document;
                    if (d != null && doc != null && !d.Equals(doc)) continue;
                    g.Window.Dispatcher.BeginInvoke(new Action(() => g.Window.MarkStale()));
                }
            };
        }
        catch (Exception ex) { Log.Info("DataGridModeless", "could not hook DocumentChanged: " + ex.Message); }
    }

    /// <summary>Runs the command that opened a grid again (API context). The open window takes the new rows without grabbing focus.</summary>
    private static void RerunCommandQuietly(string commandName, Autodesk.Revit.UI.UIApplication app)
    {
        var type = RevitBallet.Commands.Agent.CommandCatalog.Find(commandName);
        if (type == null) return;
        try
        {
            _quietRefresh = true;
            var command = (Autodesk.Revit.UI.IExternalCommand)Activator.CreateInstance(type);
            var data = (Autodesk.Revit.UI.ExternalCommandData)Activator.CreateInstance(typeof(Autodesk.Revit.UI.ExternalCommandData), true);
            data.Application = app;
            string message = "";
            command.Execute(data, ref message, new Autodesk.Revit.DB.ElementSet());
        }
        catch (Exception ex) { ReportModelessError("refresh", ex); }
        finally { _quietRefresh = false; }
    }

    private static void ApplyEditsLive(ModelessGrid g, ApiDispatcher dispatcher, Action onEditsApplied)
    {
        dispatcher.Post(app => ApplyPendingInApiContext(g, onEditsApplied));
    }

    /// <summary>Applies the pending edits to the model (one transaction per kind of edit, as in the blocking grid). Runs in an API context.</summary>
    private static void ApplyPendingInApiContext(ModelessGrid g, Action onEditsApplied)
    {
        try
        {
            if (!HasPendingEdits()) return;
            _currentUIDoc = g.UIDocument;
            ApplyCellEditsToEntities();
            if (onEditsApplied != null) onEditsApplied();
        }
        catch (Exception ex) { ReportModelessError("apply edits", ex); }
        finally
        {
            _pendingCellEdits.Clear();
            _modifiedEntries.Clear();
            if (g.IsOpen)
                g.Window.Dispatcher.BeginInvoke(new Action(() =>
                {
                    g.Session.ClearEdited();
                    g.Window.RefreshStatus();
                    g.Window.Grid.InvalidateVisual();
                }));
        }
    }

    private static void ReportModelessError(string what, Exception ex)
    {
        Log.Info("DataGridModeless", what + " failed: " + ex);
        MessageBox.Show("The data grid could not " + what + ":\n\n" + ex.Message, "Data grid", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }
}
