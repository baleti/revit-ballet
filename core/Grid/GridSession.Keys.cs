using System;
using System.Collections.Generic;
using System.Linq;

namespace RevitBallet.Core.Grid
{
    public sealed partial class GridSession
    {
        /// <summary>
        /// The key bindings, in one place. Mirrors the previous grid: F2 (and F5) edit mode / advanced edit, Escape leaves edit
        /// mode then cancels, Enter accepts, Space with an empty search accepts the next (Shift: previous) row,
        /// arrows move the row or (edit mode) the cell, Left/Right scroll in row mode, Tab swaps grid and search (in edit mode it moves right, like Excel; Ctrl+arrows jump over blocks, Home/End/Ctrl+Home/Ctrl+End, Ctrl+D / Ctrl+R fill),
        /// Delete asks the host, Ctrl+V pastes, Ctrl+E exports, Ctrl +/- zoom, Alt+S screens, Alt+D / F4 search.
        /// Returns what the UI still has to do; <see cref="GridKeyResult.Handled"/> false means "let the control process it".
        /// </summary>
        public GridKeyResult HandleKey(GridKey key, GridMods mods, GridFocus focus, bool hasDelete = false)
        {
            bool shift = (mods & GridMods.Shift) != 0, ctrl = (mods & GridMods.Ctrl) != 0, alt = (mods & GridMods.Alt) != 0;
            bool inGrid = focus == GridFocus.Grid;

            if (key == GridKey.F2 || key == GridKey.F5)
            {
                if (!host.CanEdit) return GridKeyResult.Done(GridCommand.EditUnavailable);
                if (editMode && cellSel.Count > 0) return GridKeyResult.Done(GridCommand.AdvancedEdit);
                return ToggleEditMode();
            }
            if (key == GridKey.Escape)
            {
                if (editMode) return ToggleEditMode();
                wasCancelled = true;
                return GridKeyResult.Done(GridCommand.Cancel);
            }
            if (inGrid && editMode && (key == GridKey.Up || key == GridKey.Down || key == GridKey.Left || key == GridKey.Right))
            {
                int dr = key == GridKey.Up ? -1 : key == GridKey.Down ? 1 : 0;
                int dc = key == GridKey.Left ? -1 : key == GridKey.Right ? 1 : 0;
                if (ctrl) JumpCell(dr, dc, shift);          // Excel: to the edge of the block of values, or the next value
                else if (shift) ExtendCell(dr, dc, true);
                else MoveCell(dr, dc);
                return GridKeyResult.Done();
            }
            if (inGrid && editMode)
            {
                // the rest of the Excel movement keys
                switch (key)
                {
                    case GridKey.Home: MoveCellTo(ctrl ? 0 : cursorRow, FirstEditableDisplayColumn(), shift); return GridKeyResult.Done();
                    case GridKey.End: MoveCellTo(ctrl ? view.Count - 1 : cursorRow, LastEditableDisplayColumn(), shift); return GridKeyResult.Done();
                    case GridKey.PageUp: MoveCellTo(cursorRow - Math.Max(1, PageRows - 1), cursorCol, shift); return GridKeyResult.Done();
                    case GridKey.PageDown: MoveCellTo(cursorRow + Math.Max(1, PageRows - 1), cursorCol, shift); return GridKeyResult.Done();
                    case GridKey.Tab: MoveCell(0, shift ? -1 : 1); return GridKeyResult.Done();
                    case GridKey.D: if (ctrl) { FillDown(); return GridKeyResult.Done(GridCommand.CellsChanged); } break;
                    case GridKey.H: if (ctrl && cellSel.Count > 0) return GridKeyResult.Done(GridCommand.AdvancedEdit); break;    // Excel's Find and Replace
                    case GridKey.R: if (ctrl) { FillRight(); return GridKeyResult.Done(GridCommand.CellsChanged); } break;
                }
            }
            if (key == GridKey.V && ctrl && editMode && inGrid) return GridKeyResult.Done(GridCommand.Paste);
            if (key == GridKey.C && ctrl && inGrid) return GridKeyResult.Done(GridCommand.Copy);
            if (key == GridKey.A && ctrl && inGrid) { SelectAll(); return GridKeyResult.Done(); }
            if (key == GridKey.Space && shift && editMode && inGrid) { SelectRowsOfCells(); return GridKeyResult.Done(); }
            if (key == GridKey.Space && ctrl && editMode && inGrid) { SelectColumnsOfCells(); return GridKeyResult.Done(); }
            if (key == GridKey.Delete && hasDelete && inGrid) return GridKeyResult.Done(GridCommand.Delete);
            if (key == GridKey.Enter) return GridKeyResult.Done(GridCommand.Accept);

            if (key == GridKey.Space && string.IsNullOrWhiteSpace(SearchInput) && !editMode)
            {
                int count = view.Count;
                if (count == 0) return GridKeyResult.Unhandled;
                int cur = cursorRow;
                int next = shift ? (cur - 1 + count) % count : (cur + 1) % count;
                GoToRow(next);
                return GridKeyResult.Done(GridCommand.Accept);
            }
            if (key == GridKey.Tab && !shift) return GridKeyResult.Done(inGrid ? GridCommand.FocusSearch : GridCommand.FocusGrid);
            if ((key == GridKey.Down || key == GridKey.Up) && !inGrid)
            {
                if (view.Count == 0) return GridKeyResult.Unhandled;
                int baseRow = cursorRow >= 0 ? cursorRow : -1;
                int idx = baseRow < 0 ? 0 : key == GridKey.Down ? Math.Min(baseRow + 1, view.Count - 1) : Math.Max(baseRow - 1, 0);
                if (!editMode) GoToRow(idx, extend: shift && baseRow >= 0);   // Shift+Up/Down from the search box extends the current selection, as it does inside the grid
                else { cursorRow = idx; Touch(); }
                return GridKeyResult.Done(GridCommand.FocusGrid);
            }
            if (inGrid && !editMode && (key == GridKey.Left || key == GridKey.Right))
                return new GridKeyResult { Handled = true, Command = GridCommand.ScrollX, ScrollDx = (key == GridKey.Right ? 1 : -1) * (shift ? 1000 : 50) };
            if (key == GridKey.D && alt) return GridKeyResult.Done(GridCommand.FocusSearch);
            if (key == GridKey.F4 && !inGrid) return GridKeyResult.Done(GridCommand.ShowHistory);
            if (key == GridKey.S && alt) return GridKeyResult.Done(GridCommand.CycleScreens);
            if (key == GridKey.Plus && ctrl) return GridKeyResult.Done(GridCommand.FontLarger);
            if (key == GridKey.Minus && ctrl) return GridKeyResult.Done(GridCommand.FontSmaller);
            if (key == GridKey.E && ctrl) return GridKeyResult.Done(GridCommand.Export);

            if (inGrid && !editMode)
            {
                switch (key)
                {
                    case GridKey.Up: MoveRows(-1, shift, ctrl); return GridKeyResult.Done();
                    case GridKey.Down: MoveRows(1, shift, ctrl); return GridKeyResult.Done();
                    case GridKey.PageUp: MoveRows(-Math.Max(1, PageRows - 1), shift); return GridKeyResult.Done();
                    case GridKey.PageDown: MoveRows(Math.Max(1, PageRows - 1), shift); return GridKeyResult.Done();
                    case GridKey.Home: GoToRow(0, shift); return GridKeyResult.Done();
                    case GridKey.End: GoToRow(view.Count - 1, shift); return GridKeyResult.Done();
                }
            }
            return GridKeyResult.Unhandled;
        }
    }
}
