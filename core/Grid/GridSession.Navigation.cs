using System;
using System.Collections.Generic;
using System.Linq;

namespace RevitBallet.Core.Grid
{
    public sealed partial class GridSession
    {
        // ------------------------------------------------------------------ row mode navigation

        /// <summary>Move the cursor row. extend keeps the anchor and selects the range; keepSelection (Ctrl) moves only the cursor.</summary>
        public void MoveRows(int delta, bool extend = false, bool keepSelection = false)
        {
            if (view.Count == 0) return;
            int cur = cursorRow < 0 ? (delta >= 0 ? -1 : view.Count) : cursorRow;
            GoToRow(Clamp(cur + delta, 0, view.Count - 1), extend, keepSelection);
        }

        public void GoToRow(int row, bool extend = false, bool keepSelection = false)
        {
            if (view.Count == 0 || display.Count == 0) return;
            row = Clamp(row, 0, view.Count - 1);
            if (cursorCol < 0) cursorCol = display[0];
            if (keepSelection) { cursorRow = row; Touch(); return; }
            if (extend)
            {
                if (anchorRow < 0) anchorRow = cursorRow >= 0 ? cursorRow : row;
                ClearRows();
                for (int r = Math.Min(anchorRow, row); r <= Math.Max(anchorRow, row); r++) SetRow(r, true);
            }
            else
            {
                ClearRows(); SetRow(row, true); anchorRow = row;
            }
            cursorRow = row;
            Touch();
        }

        public void SelectAll()
        {
            if (editMode)
            {
                cellSel.Clear();
                foreach (int c in display) if (columns[c].Editable) for (int r = 0; r < view.Count; r++) cellSel.Add(Key(r, c));
            }
            else
            {
                for (int r = 0; r < view.Count; r++) SetRow(r, true);
            }
            Touch();
        }

        // ------------------------------------------------------------------ mouse

        /// <summary>Click on a body cell. Row mode: plain selects the row, ctrl toggles, shift selects the range.</summary>
        public void ClickCell(int row, int col, GridMods mods)
        {
            if (row < 0 || row >= view.Count) return;
            bool shift = (mods & GridMods.Shift) != 0, ctrl = (mods & GridMods.Ctrl) != 0;
            if (editMode)
            {
                if (col < 0 || col >= columns.Count || !columns[col].Editable) return;
                if (shift && anchorRow >= 0) { SelectRect(anchorRow, anchorCol, row, col); cursorRow = row; cursorCol = col; }
                else
                {
                    if (!ctrl) cellSel.Clear();
                    if (ctrl && cellSel.Contains(Key(row, col))) cellSel.Remove(Key(row, col)); else cellSel.Add(Key(row, col));
                    cursorRow = row; cursorCol = col; anchorRow = row; anchorCol = col;
                }
                Touch();
                return;
            }
            if (col >= 0) cursorCol = col;
            if (shift) { GoToRow(row, true); return; }
            if (ctrl)
            {
                SetRow(row, !IsRowSelected(row));
                cursorRow = row; anchorRow = row; Touch();
                return;
            }
            GoToRow(row);
        }

        /// <summary>Mouse drag from the pressed cell: extend the range (rows or cell rectangle).</summary>
        public void DragTo(int row, int col)
        {
            if (view.Count == 0) return;
            row = Clamp(row, 0, view.Count - 1);
            if (editMode)
            {
                if (anchorRow < 0 || col < 0 || col >= columns.Count) return;
                SelectRect(anchorRow, anchorCol, row, col); cursorRow = row; cursorCol = col; Touch();
            }
            else GoToRow(row, true);
        }

        // ------------------------------------------------------------------ edit mode

        public GridKeyResult ToggleEditMode()
        {
            if (!host.CanEdit) return GridKeyResult.Done(GridCommand.EditUnavailable);
            if (editMode)
            {
                editMode = false;
                host.EditModeChanged(false);
                cellSel.Clear();
                ClearRows();
                if (cursorRow >= 0 && cursorRow < view.Count) { SetRow(cursorRow, true); anchorRow = cursorRow; }
            }
            else
            {
                editMode = true;
                host.EditModeChanged(true);
                ClearRows(); cellSel.Clear();
                anchorRow = anchorCol = -1;
                if (cursorRow >= 0 && cursorCol >= 0 && columns[cursorCol].Editable && display.Contains(cursorCol))
                {
                    cellSel.Add(Key(cursorRow, cursorCol)); anchorRow = cursorRow; anchorCol = cursorCol;
                }
                else if (cursorRow >= 0)
                {
                    int c = FirstEditableDisplayColumn();
                    if (c >= 0 && columns[c].Editable) { cursorCol = c; cellSel.Add(Key(cursorRow, c)); anchorRow = cursorRow; anchorCol = c; }
                }
            }
            Touch();
            return GridKeyResult.Done(GridCommand.EditModeChanged);
        }

        int NextEditable(int col, int dir)
        {
            int pos = display.IndexOf(col);
            if (pos < 0) return col;
            for (int p = pos + dir; p >= 0 && p < display.Count; p += dir)
                if (columns[display[p]].Editable) return display[p];
            return col;
        }

        /// <summary>Plain arrow in edit mode: move the single selected cell.</summary>
        public void MoveCell(int dRow, int dCol)
        {
            if (view.Count == 0 || cursorRow < 0) return;
            int r = Clamp(cursorRow + dRow, 0, view.Count - 1);
            int c = dCol == 0 ? cursorCol : NextEditable(cursorCol, dCol);
            if (r == cursorRow && c == cursorCol) return;
            cellSel.Clear(); cellSel.Add(Key(r, c));
            cursorRow = r; cursorCol = c; anchorRow = r; anchorCol = c;
            Touch();
        }

        /// <summary>Shift+arrow (anchor fixed, rectangle) or Ctrl+arrow (add the cell) in edit mode.</summary>
        public void ExtendCell(int dRow, int dCol, bool rectangle)
        {
            if (view.Count == 0 || cursorRow < 0) return;
            int r = Clamp(cursorRow + dRow, 0, view.Count - 1);
            int c = dCol == 0 ? cursorCol : NextEditable(cursorCol, dCol);
            if (r == cursorRow && c == cursorCol) return;
            if (rectangle)
            {
                if (anchorRow < 0) { anchorRow = cursorRow; anchorCol = cursorCol; }
                SelectRect(anchorRow, anchorCol, r, c);
            }
            else
            {
                cellSel.Add(Key(r, c)); anchorRow = r; anchorCol = c;
            }
            cursorRow = r; cursorCol = c;
            Touch();
        }

        void SelectRect(int r0, int c0, int r1, int c1)
        {
            cellSel.Clear();
            int p0 = display.IndexOf(c0), p1 = display.IndexOf(c1);
            if (p0 < 0 || p1 < 0) return;
            for (int r = Math.Max(0, Math.Min(r0, r1)); r <= Math.Min(view.Count - 1, Math.Max(r0, r1)); r++)
                for (int p = Math.Min(p0, p1); p <= Math.Max(p0, p1); p++)
                    if (columns[display[p]].Editable) cellSel.Add(Key(r, display[p]));
        }

        /// <summary>Shift+Space: select every editable cell in the rows that have a selected cell.</summary>
        public void SelectRowsOfCells()
        {
            if (cellSel.Count == 0) return;
            var rows = cellSel.Select(k => (int)(k >> 20)).Distinct().ToList();
            cellSel.Clear();
            foreach (int r in rows) foreach (int c in display) if (columns[c].Editable) cellSel.Add(Key(r, c));
            Touch();
        }

        /// <summary>Ctrl+Space: select every cell in the columns that have a selected cell.</summary>
        public void SelectColumnsOfCells()
        {
            if (cellSel.Count == 0) return;
            var cols = cellSel.Select(k => (int)(k & 0xFFFFF)).Distinct().Where(c => columns[c].Editable).ToList();
            if (cols.Count == 0) return;
            cellSel.Clear();
            foreach (int c in cols) for (int r = 0; r < view.Count; r++) cellSel.Add(Key(r, c));
            Touch();
        }

        // ------------------------------------------------------------------ applying values

        /// <summary>Set one cell through the host (validation, pending edit record). Returns true when applied.</summary>
        public bool ApplyValue(int row, int col, string newValue)
        {
            if (row < 0 || row >= view.Count || col < 0 || col >= columns.Count) return false;
            var entry = view[row];
            string name = columns[col].Name;
            object o;
            string original = entry.TryGetValue(name, out o) && o != null ? o.ToString() : "";
            if (!host.Validate(ref newValue, original, name, entry)) return false;
            host.Record(entry, name, newValue);
            entry[name] = newValue;
            modified.Add(entry);
            HashSet<string> cols;
            if (!edited.TryGetValue(entry, out cols)) edited[entry] = cols = new HashSet<string>();
            cols.Add(name);
            InvalidateIndex();
            return true;
        }

        public void BeginBatch() { host.BeginBatch(); }

        public void Touched() { Touch(); }

        /// <summary>Paste tab/newline separated text starting at the selection's top left (or the single cell), Excel style.</summary>
        public PasteResult Paste(string text)
        {
            var res = new PasteResult();
            if (!editMode || cursorRow < 0) return res;
            if (string.IsNullOrEmpty(text)) { res.Error = "Clipboard is empty."; return res; }
            host.BeginBatch();

            var data = new List<string[]>();
            foreach (var line in text.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None))
            {
                if (line.Length == 0 && data.Count > 0) continue;
                data.Add(line.Split('\t'));
            }
            if (data.Count == 0) { res.Error = "No data to paste."; return res; }

            bool single = data.Count == 1 && data[0].Length == 1;
            if (single && cellSel.Count > 1)
            {
                foreach (var cell in SelectedCells())
                {
                    if (!columns[cell.Value].Editable) { res.Skipped++; continue; }
                    if (ApplyValue(cell.Key, cell.Value, data[0][0])) res.Pasted++; else res.Skipped++;
                }
            }
            else
            {
                int startRow = cursorRow;
                int startPos = display.IndexOf(cursorCol);
                if (cellSel.Count > 1)
                {
                    var pos = DisplayPositions();
                    startRow = cellSel.Min(k => (int)(k >> 20));
                    startPos = cellSel.Min(k => pos[(int)(k & 0xFFFFF)]);
                }
                if (startPos < 0) startPos = 0;
                while (startPos < display.Count && !columns[display[startPos]].Editable) startPos++;
                if (startPos >= display.Count) { res.Error = "No editable column found at cursor position."; return res; }
                for (int i = 0; i < data.Count; i++)
                {
                    int r = startRow + i;
                    if (r >= view.Count) break;
                    int p = startPos;
                    foreach (string value in data[i])
                    {
                        while (p < display.Count && !columns[display[p]].Editable) p++;
                        if (p >= display.Count) break;
                        if (ApplyValue(r, display[p], value)) res.Pasted++; else res.Skipped++;
                        p++;
                    }
                }
            }
            Touch();
            return res;
        }

        // ------------------------------------------------------------------ delete

        /// <summary>Entries a Delete key press targets: rows of the selected cells in edit mode, else the selected rows.</summary>
        public List<Dictionary<string, object>> DeleteCandidates()
        {
            return SelectedEntries();
        }

        static int Clamp(int v, int lo, int hi) { return v < lo ? lo : v > hi ? hi : v; }
    }
}
