using System;
using System.Collections.Generic;

namespace RevitBallet.Core.Grid
{
    /// <summary>Keys the grid cares about, independent of WinForms/WPF key enums.</summary>
    public enum GridKey
    {
        None, Up, Down, Left, Right, PageUp, PageDown, Home, End,
        Space, Enter, Escape, Tab, Delete, F2, F4, F5,
        A, C, D, E, H, R, S, V, Plus, Minus, Other
    }

    [Flags]
    public enum GridMods { None = 0, Shift = 1, Ctrl = 2, Alt = 4 }

    /// <summary>Which control has keyboard focus when a key arrives.</summary>
    public enum GridFocus { Grid, Search }

    /// <summary>What the UI has to do after the session handled a key.</summary>
    public enum GridCommand
    {
        None,
        /// <summary>Close the grid and return the selection (or modified entries).</summary>
        Accept,
        /// <summary>Close the grid, discard pending edits.</summary>
        Cancel,
        /// <summary>Edit mode toggled: restyle headers/title.</summary>
        EditModeChanged,
        /// <summary>Show the advanced edit dialog for the selected cells.</summary>
        AdvancedEdit,
        /// <summary>Edit mode requested but the host has no Revit API access.</summary>
        EditUnavailable,
        Paste,
        Copy,
        Delete,
        Export,
        FontLarger,
        FontSmaller,
        CycleScreens,
        FocusSearch,
        FocusGrid,
        ShowHistory,
        /// <summary>Cells were changed by a fill (Ctrl+D / Ctrl+R): repaint and report the pending edits.</summary>
        CellsChanged,
        /// <summary>Scroll horizontally by <see cref="GridKeyResult.ScrollDx"/> pixels.</summary>
        ScrollX,
    }

    public struct GridKeyResult
    {
        public bool Handled;
        public GridCommand Command;
        public int ScrollDx;
        public static readonly GridKeyResult Unhandled = new GridKeyResult();
        public static GridKeyResult Done(GridCommand c = GridCommand.None) { return new GridKeyResult { Handled = true, Command = c }; }
    }

    public sealed class GridColumn
    {
        public string Name;
        public string Header;
        public bool Editable;
        /// <summary>Position in the full column list.</summary>
        public int Index;
    }

    public sealed class GridSortKey
    {
        public string Column;
        public bool Descending;
    }

    /// <summary>How edits reach the host (Revit side): validation, recording of pending edits.</summary>
    public interface IGridEditHost
    {
        /// <summary>False when running outside Revit (no API): edit mode is unavailable.</summary>
        bool CanEdit { get; }
        bool IsColumnEditable(string column);
        /// <summary>Validate (and possibly rewrite) a new value. Return false to reject it.</summary>
        bool Validate(ref string newValue, string original, string column, Dictionary<string, object> row);
        /// <summary>A cell value was accepted: remember it as a pending edit for <paramref name="row"/>.</summary>
        void Record(Dictionary<string, object> row, string column, string newValue);
        /// <summary>Called once at the start of a multi-cell operation (paste, dialog) to reset per-operation caches.</summary>
        void BeginBatch();
        /// <summary>Edit mode was switched on or off in this grid (a host can use it to let only one grid edit at a time).</summary>
        void EditModeChanged(bool on);
    }

    /// <summary>Edit host that allows everything and records nothing (tests, read-only use).</summary>
    public sealed class NullEditHost : IGridEditHost
    {
        public readonly List<string> Recorded = new List<string>();
        public bool CanEdit { get { return true; } }
        public bool IsColumnEditable(string column) { return true; }
        public bool Validate(ref string newValue, string original, string column, Dictionary<string, object> row) { return true; }
        public void Record(Dictionary<string, object> row, string column, string newValue) { Recorded.Add(column + "=" + newValue); }
        public void BeginBatch() { }
        public readonly List<bool> EditModeLog = new List<bool>();
        public void EditModeChanged(bool on) { EditModeLog.Add(on); }
    }

    public sealed class PasteResult
    {
        public int Pasted, Skipped;
        public string Error;
    }
}
