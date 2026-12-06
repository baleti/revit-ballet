using System.Collections.Generic;
using System.Linq;
using RevitBallet.Core.Grid;
using Xunit;

namespace RevitBallet.Core.Tests
{
    public class GridSessionTests
    {
        sealed class Host : IGridEditHost
        {
            public bool Can = true;
            public HashSet<string> ReadOnly = new HashSet<string> { "Id" };
            public HashSet<string> Reject = new HashSet<string>();
            public List<string> Log = new List<string>();
            public int Batches;
            public bool CanEdit { get { return Can; } }
            public bool IsColumnEditable(string c) { return !ReadOnly.Contains(c); }
            public bool Validate(ref string v, string orig, string col, Dictionary<string, object> row)
            {
                if (Reject.Contains(v)) return false;
                if (v == "trim") v = "T";
                return true;
            }
            public void Record(Dictionary<string, object> row, string col, string v) { Log.Add(row["Id"] + "|" + col + "=" + v); }
            public void BeginBatch() { Batches++; }
            public List<bool> EditModes = new List<bool>();
            public void EditModeChanged(bool on) { EditModes.Add(on); }
        }

        static readonly string[] Props = { "Id", "Name", "Category", "Area", "Mark" };

        static List<Dictionary<string, object>> Data(int n = 10)
        {
            var l = new List<Dictionary<string, object>>();
            for (int i = 0; i < n; i++)
                l.Add(new Dictionary<string, object>
                {
                    ["Id"] = i, ["Name"] = "Item " + i, ["Category"] = i % 2 == 0 ? "Doors" : "Windows", ["Area"] = i * 10.0, ["Mark"] = "M" + (n - i)
                });
            return l;
        }

        static GridSession Make(out Host host, int n = 10)
        {
            host = new Host();
            var s = new GridSession(Data(n), Props, host);
            s.PageRows = 4;
            return s;
        }

        static GridKeyResult Key(GridSession s, GridKey k, GridMods m = GridMods.None, GridFocus f = GridFocus.Grid, bool del = false)
        {
            return s.HandleKey(k, m, f, del);
        }

        // ---------------------------------------------------------------- view

        [Fact]
        public void StartsWithAllRowsAndFirstRowCurrent()
        {
            Host h; var s = Make(out h);
            Assert.Equal(10, s.RowCount);
            Assert.Equal(5, s.Columns.Count);
            Assert.Equal(0, s.CursorRow);
            Assert.Equal(new[] { 0 }, s.SelectedRows().ToArray());   // first row selected, so Enter picks it right away
        }

        [Fact]
        public void InternalIdColumnIsHidden()
        {
            var host = new Host();
            var s = new GridSession(Data(), new[] { "__DATAGRID_INTERNAL_ID__", "Name" }, host);
            Assert.Single(s.Columns);
            Assert.Equal("Name", s.Columns[0].Name);
        }

        [Fact]
        public void SearchFiltersAndSelectsFirstMatch()
        {
            Host h; var s = Make(out h);
            s.SetSearch("windows");
            Assert.Equal(5, s.RowCount);
            Assert.Equal(1, s.SelectedRowCount);
            Assert.True(s.IsRowSelected(0));
            Assert.Equal("Item 1", s.CellText(0, 1));
            Assert.Equal(10, s.TotalCount);
        }

        [Fact]
        public void ClearingSearchRestoresAllRows()
        {
            Host h; var s = Make(out h);
            s.SetSearch("windows"); s.SetSearch("");
            Assert.Equal(10, s.RowCount);
        }

        [Fact]
        public void SameSearchTextDoesNotResetSelection()
        {
            Host h; var s = Make(out h);
            s.SetSearch("item"); s.GoToRow(4);
            s.SetSearch("item");
            Assert.True(s.IsRowSelected(4));
        }

        [Fact]
        public void ColumnDirectiveHidesOtherColumns()
        {
            Host h; var s = Make(out h);
            s.SetSearch("/ft category");
            Assert.Equal(new[] { "Category" }, s.Display.Select(c => s.Columns[c].Name).ToArray());
            s.SetSearch("");
            Assert.Equal(5, s.Display.Count);
        }

        [Fact]
        public void ColumnOrderingMovesColumn()
        {
            Host h; var s = Make(out h);
            s.SetSearch("/ft mark");
            Assert.Equal("Mark", s.Columns[s.Display[0]].Name);
        }

        [Fact]
        public void SortAscendingDescendingAndRemove()
        {
            Host h; var s = Make(out h);
            int mark = 4;
            s.ClickHeader(mark, false);
            Assert.Equal("M1", s.CellText(0, mark));
            s.ClickHeader(mark, false);
            Assert.Equal("M10", s.CellText(0, mark));  // descending, natural order: M10 after M9
            s.ClickHeader(mark, true);
            Assert.Equal("M10", s.CellText(0, mark));  // back to data order: item 0 has M10
            Assert.Empty(s.Sort);
        }

        [Fact]
        public void SortUsesNaturalOrderAndIsStable()
        {
            Host h; var s = Make(out h);
            s.ClickHeader(2, false); // Category ascending: Doors (even ids) first, original order kept inside a category
            Assert.Equal(new[] { 0, 2, 4, 6, 8, 1, 3, 5, 7, 9 }, Enumerable.Range(0, 10).Select(r => (int)s.View[r]["Id"]).ToArray());
        }

        [Fact]
        public void MaxThreeSortKeys()
        {
            Host h; var s = Make(out h);
            s.ClickHeader(1, false); s.ClickHeader(2, false); s.ClickHeader(3, false); s.ClickHeader(4, false);
            Assert.Equal(3, s.Sort.Count);
            Assert.Equal("Mark", s.Sort[0].Column);
        }

        [Fact]
        public void SortSurvivesSearch()
        {
            Host h; var s = Make(out h);
            s.ClickHeader(3, false); s.ClickHeader(3, false); // Area descending
            s.SetSearch("doors");
            Assert.Equal(8, (int)s.View[0]["Id"]);
        }

        // ---------------------------------------------------------------- row navigation

        [Fact]
        public void ArrowsMoveSelectionOneRow()
        {
            Host h; var s = Make(out h);
            s.GoToRow(0);
            Key(s, GridKey.Down); Key(s, GridKey.Down);
            Assert.Equal(2, s.CursorRow);
            Assert.Equal(1, s.SelectedRowCount);
            Assert.True(s.IsRowSelected(2));
            Key(s, GridKey.Up);
            Assert.True(s.IsRowSelected(1));
        }

        [Fact]
        public void ArrowsClampAtEnds()
        {
            Host h; var s = Make(out h);
            s.GoToRow(0); Key(s, GridKey.Up);
            Assert.Equal(0, s.CursorRow);
            s.GoToRow(9); Key(s, GridKey.Down);
            Assert.Equal(9, s.CursorRow);
        }

        [Fact]
        public void ShiftArrowExtendsRangeFromAnchor()
        {
            Host h; var s = Make(out h);
            s.GoToRow(2);
            Key(s, GridKey.Down, GridMods.Shift); Key(s, GridKey.Down, GridMods.Shift);
            Assert.Equal(new[] { 2, 3, 4 }, s.SelectedRows().ToArray());
            Key(s, GridKey.Up, GridMods.Shift); Key(s, GridKey.Up, GridMods.Shift); Key(s, GridKey.Up, GridMods.Shift);
            Assert.Equal(new[] { 1, 2 }, s.SelectedRows().ToArray());
        }

        [Fact]
        public void CtrlArrowMovesCursorWithoutChangingSelection()
        {
            Host h; var s = Make(out h);
            s.GoToRow(2);
            Key(s, GridKey.Down, GridMods.Ctrl);
            Assert.Equal(3, s.CursorRow);
            Assert.Equal(new[] { 2 }, s.SelectedRows().ToArray());
        }

        [Fact]
        public void PageHomeEnd()
        {
            Host h; var s = Make(out h);
            s.GoToRow(0);
            Key(s, GridKey.PageDown);
            Assert.Equal(3, s.CursorRow);
            Key(s, GridKey.End);
            Assert.Equal(9, s.CursorRow);
            Key(s, GridKey.Home, GridMods.Shift);
            Assert.Equal(10, s.SelectedRowCount);
            Key(s, GridKey.Home);
            Assert.Equal(new[] { 0 }, s.SelectedRows().ToArray());
        }

        [Fact]
        public void CtrlASelectsAllRows()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.A, GridMods.Ctrl);
            Assert.Equal(10, s.SelectedRowCount);
        }

        [Fact]
        public void ClickShiftCtrl()
        {
            Host h; var s = Make(out h);
            s.ClickCell(2, 1, GridMods.None);
            s.ClickCell(5, 1, GridMods.Shift);
            Assert.Equal(new[] { 2, 3, 4, 5 }, s.SelectedRows().ToArray());
            s.ClickCell(8, 1, GridMods.Ctrl);
            Assert.Equal(new[] { 2, 3, 4, 5, 8 }, s.SelectedRows().ToArray());
            s.ClickCell(3, 1, GridMods.Ctrl);
            Assert.False(s.IsRowSelected(3));
            s.ClickCell(0, 1, GridMods.None);
            Assert.Equal(new[] { 0 }, s.SelectedRows().ToArray());
        }

        [Fact]
        public void DragExtendsFromPressedRow()
        {
            Host h; var s = Make(out h);
            s.ClickCell(2, 1, GridMods.None);
            s.DragTo(6, 1);
            Assert.Equal(5, s.SelectedRowCount);
            s.DragTo(3, 1);
            Assert.Equal(new[] { 2, 3 }, s.SelectedRows().ToArray());
        }

        [Fact]
        public void LeftRightScrollInRowMode()
        {
            Host h; var s = Make(out h);
            var r = Key(s, GridKey.Right);
            Assert.Equal(GridCommand.ScrollX, r.Command); Assert.Equal(50, r.ScrollDx);
            r = Key(s, GridKey.Left, GridMods.Shift);
            Assert.Equal(-1000, r.ScrollDx);
        }

        // ---------------------------------------------------------------- accept / cancel / space

        [Fact]
        public void EnterAccepts()
        {
            Host h; var s = Make(out h);
            s.GoToRow(3);
            Assert.Equal(GridCommand.Accept, Key(s, GridKey.Enter).Command);
            Assert.Equal(3, (int)s.SelectedEntries().Single()["Id"]);
        }

        [Fact]
        public void EnterFromSearchAccepts()
        {
            Host h; var s = Make(out h);
            Assert.Equal(GridCommand.Accept, Key(s, GridKey.Enter, GridMods.None, GridFocus.Search).Command);
        }

        [Fact]
        public void EscapeCancels()
        {
            Host h; var s = Make(out h);
            Assert.Equal(GridCommand.Cancel, Key(s, GridKey.Escape).Command);
            Assert.True(s.WasCancelled);
        }

        [Fact]
        public void SpaceWithEmptySearchSelectsNextAndAccepts()
        {
            Host h; var s = Make(out h);
            s.GoToRow(2);
            var r = Key(s, GridKey.Space);
            Assert.Equal(GridCommand.Accept, r.Command);
            Assert.Equal(new[] { 3 }, s.SelectedRows().ToArray());
        }

        [Fact]
        public void ShiftSpaceSelectsPreviousAndWraps()
        {
            Host h; var s = Make(out h);
            s.GoToRow(0);
            Key(s, GridKey.Space, GridMods.Shift);
            Assert.Equal(new[] { 9 }, s.SelectedRows().ToArray());
            s.GoToRow(9);
            Key(s, GridKey.Space);
            Assert.Equal(new[] { 0 }, s.SelectedRows().ToArray());
        }

        [Fact]
        public void SpaceWithSearchTextIsNotHandled()
        {
            Host h; var s = Make(out h);
            s.SetSearch("item");
            Assert.False(Key(s, GridKey.Space, GridMods.None, GridFocus.Search).Handled);
        }

        [Fact]
        public void SpaceUsesWhatIsTypedNotWhatWasLastApplied()
        {
            // typing "item 12" fast: the debounced search has not run when Space arrives, but the box is not empty
            Host h; var s = Make(out h);
            s.GoToRow(2);
            s.SearchInput = "item";
            Assert.False(Key(s, GridKey.Space, GridMods.None, GridFocus.Search).Handled);
            Assert.Equal(new[] { 2 }, s.SelectedRows().ToArray());
            s.SearchInput = "";
            Assert.Equal(GridCommand.Accept, Key(s, GridKey.Space, GridMods.None, GridFocus.Search).Command);
        }

        [Fact]
        public void SearchDownUpMovesIntoGrid()
        {
            Host h; var s = Make(out h);
            s.GoToRow(3);
            var r = Key(s, GridKey.Down, GridMods.None, GridFocus.Search);
            Assert.Equal(GridCommand.FocusGrid, r.Command);
            Assert.Equal(new[] { 4 }, s.SelectedRows().ToArray());
            Key(s, GridKey.Up, GridMods.None, GridFocus.Search);
            Assert.Equal(new[] { 3 }, s.SelectedRows().ToArray());
        }

        [Fact]
        public void TabSwapsFocus()
        {
            Host h; var s = Make(out h);
            Assert.Equal(GridCommand.FocusSearch, Key(s, GridKey.Tab).Command);
            Assert.Equal(GridCommand.FocusGrid, Key(s, GridKey.Tab, GridMods.None, GridFocus.Search).Command);
            Assert.Equal(GridCommand.FocusSearch, Key(s, GridKey.D, GridMods.Alt).Command);
        }

        [Fact]
        public void UtilityKeys()
        {
            Host h; var s = Make(out h);
            Assert.Equal(GridCommand.FontLarger, Key(s, GridKey.Plus, GridMods.Ctrl).Command);
            Assert.Equal(GridCommand.FontSmaller, Key(s, GridKey.Minus, GridMods.Ctrl).Command);
            Assert.Equal(GridCommand.Export, Key(s, GridKey.E, GridMods.Ctrl).Command);
            Assert.Equal(GridCommand.CycleScreens, Key(s, GridKey.S, GridMods.Alt).Command);
            Assert.Equal(GridCommand.ShowHistory, Key(s, GridKey.F4, GridMods.None, GridFocus.Search).Command);
            Assert.False(Key(s, GridKey.F4).Handled);
        }

        [Fact]
        public void DeleteOnlyWhenHostSupportsIt()
        {
            Host h; var s = Make(out h);
            Assert.False(Key(s, GridKey.Delete).Handled);
            Assert.Equal(GridCommand.Delete, Key(s, GridKey.Delete, GridMods.None, GridFocus.Grid, true).Command);
        }

        [Fact]
        public void RemoveEntriesRebuildsViewAndFilter()
        {
            Host h; var s = Make(out h);
            s.SetSearch("doors");
            var victims = new List<Dictionary<string, object>> { s.View[0], s.View[1] };
            s.RemoveEntries(victims);
            Assert.Equal(3, s.RowCount);
            Assert.Equal(8, s.TotalCount);
            Assert.DoesNotContain(victims[0], s.View);
        }

        // ---------------------------------------------------------------- edit mode

        [Fact]
        public void F2TogglesEditModeAndF5IsAnAlias()
        {
            Host h; var s = Make(out h);
            s.GoToRow(1);
            var r = Key(s, GridKey.F2);
            Assert.Equal(GridCommand.EditModeChanged, r.Command);
            Assert.True(s.EditMode);
            r = Key(s, GridKey.F5);   // a cell is selected: opens the advanced editor
            Assert.Equal(GridCommand.AdvancedEdit, r.Command);
        }

        [Fact]
        public void F2WithoutRevitApiIsUnavailable()
        {
            Host h; var s = Make(out h);
            h.Can = false;
            Assert.Equal(GridCommand.EditUnavailable, Key(s, GridKey.F2).Command);
            Assert.False(s.EditMode);
        }

        [Fact]
        public void EscapeLeavesEditModeBeforeCancelling()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            Assert.Equal(GridCommand.EditModeChanged, Key(s, GridKey.Escape).Command);
            Assert.False(s.EditMode);
            Assert.False(s.WasCancelled);
            Assert.Equal(GridCommand.Cancel, Key(s, GridKey.Escape).Command);
        }

        [Fact]
        public void EnteringEditModeSelectsCursorCellOnFirstEditableColumn()
        {
            Host h; var s = Make(out h);  // Id is read only, first display column
            Key(s, GridKey.F2);
            Assert.Equal(1, s.SelectedCellCount);
            Assert.Equal("Name", s.Columns[s.CursorColumn].Name);
            Assert.True(s.IsCellSelected(0, s.CursorColumn));
        }

        [Fact]
        public void ArrowsSkipReadOnlyColumnsInEditMode()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);                     // on Name (col 1)
            Key(s, GridKey.Left);                   // Id is read only: stays
            Assert.Equal("Name", s.Columns[s.CursorColumn].Name);
            Key(s, GridKey.Right);
            Assert.Equal("Category", s.Columns[s.CursorColumn].Name);
            Key(s, GridKey.Down);
            Assert.Equal(1, s.CursorRow);
            Assert.Equal(1, s.SelectedCellCount);
        }

        [Fact]
        public void ShiftArrowSelectsRectangleKeepingAnchor()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            Key(s, GridKey.Right, GridMods.Shift); Key(s, GridKey.Down, GridMods.Shift); Key(s, GridKey.Down, GridMods.Shift);
            Assert.Equal(6, s.SelectedCellCount);   // 3 rows x 2 columns
            Key(s, GridKey.Up, GridMods.Shift);
            Assert.Equal(4, s.SelectedCellCount);
            Assert.True(s.IsCellSelected(0, 1));
        }

        [Fact]
        public void CtrlArrowJumpsToTheEdgeOfTheBlockAndOverEmptyCells()
        {
            var data = Data(10);
            foreach (int r in new[] { 3, 4, 5 }) data[r]["Name"] = "";          // a gap in column Name
            var host = new Host();
            var s = new GridSession(data, Props, host); s.PageRows = 4;
            Key(s, GridKey.F2);
            s.MoveCellTo(0, 1, false);                                          // Name, row 0
            Key(s, GridKey.Down, GridMods.Ctrl);
            Assert.Equal(2, s.CursorRow);                                       // end of the filled block
            Key(s, GridKey.Down, GridMods.Ctrl);
            Assert.Equal(6, s.CursorRow);                                       // over the gap to the next value
            Key(s, GridKey.Down, GridMods.Ctrl);
            Assert.Equal(9, s.CursorRow);                                       // end of the next block
            Key(s, GridKey.Up, GridMods.Ctrl | GridMods.Shift);
            Assert.Equal(6, s.CursorRow);
            Assert.Equal(4, s.SelectedCellCount);                                // extended 9..6 in one column
        }

        [Fact]
        public void ExcelHomeEndTabAndPaging()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            Key(s, GridKey.End); Assert.Equal(4, s.CursorColumn);               // last editable column (Mark)
            Key(s, GridKey.Home); Assert.Equal(1, s.CursorColumn);              // first editable column (Name)
            Key(s, GridKey.End, GridMods.Ctrl); Assert.Equal(9, s.CursorRow);
            Key(s, GridKey.Home, GridMods.Ctrl); Assert.Equal(0, s.CursorRow); Assert.Equal(1, s.CursorColumn);
            Key(s, GridKey.Tab); Assert.Equal(2, s.CursorColumn);
            Key(s, GridKey.Tab, GridMods.Shift); Assert.Equal(1, s.CursorColumn);
            Key(s, GridKey.PageDown, GridMods.Shift); Assert.Equal(3, s.CursorRow);
            Assert.Equal(4, s.SelectedCellCount);
        }

        [Fact]
        public void CtrlDFillsDownAndCtrlRFillsRight()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            s.MoveCellTo(0, 1, false);
            Key(s, GridKey.Down, GridMods.Shift); Key(s, GridKey.Down, GridMods.Shift);
            var res = Key(s, GridKey.D, GridMods.Ctrl);
            Assert.Equal(GridCommand.CellsChanged, res.Command);
            Assert.Equal(2, h.Log.Count);                                       // rows 1 and 2 got row 0's value
            Assert.All(h.Log, l => Assert.EndsWith("=Item 0", l));
            h.Log.Clear();
            s.MoveCellTo(0, 1, false);
            Key(s, GridKey.Right, GridMods.Shift);
            Key(s, GridKey.R, GridMods.Ctrl);
            Assert.Single(h.Log);
            Assert.EndsWith("=Item 0", h.Log[0]);
        }

        [Fact]
        public void ShiftSpaceSelectsEditableCellsOfRows()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            Key(s, GridKey.Down, GridMods.Shift);
            Key(s, GridKey.Space, GridMods.Shift);
            Assert.Equal(2 * 4, s.SelectedCellCount);   // 2 rows x 4 editable columns
            Assert.False(s.IsCellSelected(0, 0));        // Id
        }

        [Fact]
        public void SelectedCellRowCountFollowsTheSelection()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            Assert.Equal(1, s.SelectedCellRowCount);
            Key(s, GridKey.Down, GridMods.Shift); Key(s, GridKey.Down, GridMods.Shift); Key(s, GridKey.Right, GridMods.Shift);
            Assert.Equal(3, s.SelectedCellRowCount);
            Key(s, GridKey.Space, GridMods.Ctrl);
            Assert.Equal(10, s.SelectedCellRowCount);
        }

        [Fact]
        public void CtrlSpaceSelectsWholeColumn()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            Key(s, GridKey.Space, GridMods.Ctrl);
            Assert.Equal(10, s.SelectedCellCount);
            Assert.True(s.IsCellSelected(9, 1));
        }

        [Fact]
        public void CtrlAInEditModeSelectsAllEditableCells()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            Key(s, GridKey.A, GridMods.Ctrl);
            Assert.Equal(40, s.SelectedCellCount);
        }

        [Fact]
        public void ClickOnReadOnlyCellIsIgnoredInEditMode()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            s.ClickCell(3, 0, GridMods.None);
            Assert.False(s.IsCellSelected(3, 0));
            s.ClickCell(3, 2, GridMods.None);
            Assert.True(s.IsCellSelected(3, 2));
            Assert.Equal(1, s.SelectedCellCount);
        }

        [Fact]
        public void ApplyValueGoesThroughHostAndUpdatesEntry()
        {
            Host h; var s = Make(out h);
            Assert.True(s.ApplyValue(2, 1, "New"));
            Assert.Equal("New", s.CellText(2, 1));
            Assert.Equal(new[] { "2|Name=New" }, h.Log.ToArray());
            Assert.Equal(1, s.ModifiedCount);
        }

        [Fact]
        public void RejectedValueIsNotApplied()
        {
            Host h; var s = Make(out h);
            h.Reject.Add("bad");
            Assert.False(s.ApplyValue(2, 1, "bad"));
            Assert.Equal("Item 2", s.CellText(2, 1));
            Assert.Empty(h.Log);
        }

        [Fact]
        public void ValidatorMayRewriteTheValue()
        {
            Host h; var s = Make(out h);
            s.ApplyValue(0, 1, "trim");
            Assert.Equal("T", s.CellText(0, 1));
        }

        [Fact]
        public void EditedValueIsSearchableAfterwards()
        {
            Host h; var s = Make(out h);
            s.SetSearch("zzz"); Assert.Equal(0, s.RowCount);
            s.SetSearch("");
            s.ApplyValue(4, 1, "zzz");
            s.SetSearch("zzz");
            Assert.Equal(1, s.RowCount);
        }

        [Fact]
        public void HostIsToldWhenEditModeToggles()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2); Key(s, GridKey.Escape);
            Assert.Equal(new[] { true, false }, h.EditModes.ToArray());
        }

        [Fact]
        public void ReplaceEntriesKeepsSearchAndSort()
        {
            Host h; var s = Make(out h);
            s.SetSearch("doors"); s.ClickHeader(3, false); s.ClickHeader(3, false);
            s.ReplaceEntries(Data(4));
            Assert.Equal(2, s.RowCount);          // ids 0 and 2 are doors
            Assert.Equal(2, (int)s.View[0]["Id"]); // area descending
            Assert.Equal(4, s.TotalCount);
        }

        [Fact]
        public void EditedCellsAreMarkedUntilCleared()
        {
            Host h; var s = Make(out h);
            s.ApplyValue(3, 1, "x");
            Assert.True(s.IsEdited(3, 1));
            Assert.False(s.IsEdited(3, 2));
            s.ClickHeader(1, false); s.ClickHeader(1, false);   // re-sorted: marker follows the entry
            int row = s.View.ToList().FindIndex(e => (int)e["Id"] == 3);
            Assert.True(s.IsEdited(row, 1));
            s.ClearEdited();
            Assert.False(s.IsEdited(row, 1));
            Assert.Equal(0, s.ModifiedCount);
        }

        [Fact]
        public void CtrlVInSearchBoxIsLeftToTheTextBox()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            Assert.False(Key(s, GridKey.V, GridMods.Ctrl, GridFocus.Search).Handled);
            Assert.Equal(GridCommand.Paste, Key(s, GridKey.V, GridMods.Ctrl).Command);
        }

        // ---------------------------------------------------------------- paste

        [Fact]
        public void PasteSingleValueFillsSelection()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            Key(s, GridKey.Down, GridMods.Shift); Key(s, GridKey.Down, GridMods.Shift);
            var r = s.Paste("X");
            Assert.Equal(3, r.Pasted);
            Assert.Equal("X", s.CellText(2, 1));
            Assert.Equal(1, h.Batches);
        }

        [Fact]
        public void PasteBlockStartsAtCursorAndSkipsReadOnlyColumns()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            var r = s.Paste("a\tb\r\nc\td\r\n");
            Assert.Equal(4, r.Pasted);
            Assert.Equal("a", s.CellText(0, 1)); Assert.Equal("b", s.CellText(0, 2));
            Assert.Equal("c", s.CellText(1, 1)); Assert.Equal("d", s.CellText(1, 2));
        }

        [Fact]
        public void PasteStopsAtLastRowAndCounts()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            s.GoToRow(9);
            s.ClickCell(9, 1, GridMods.None);
            var r = s.Paste("1\r\n2\r\n3");
            Assert.Equal(1, r.Pasted);
        }

        [Fact]
        public void PasteCountsRejectedAsSkipped()
        {
            Host h; var s = Make(out h);
            h.Reject.Add("no");
            Key(s, GridKey.F2);
            var r = s.Paste("ok\tno");
            Assert.Equal(1, r.Pasted); Assert.Equal(1, r.Skipped);
        }

        [Fact]
        public void PasteOutsideEditModeDoesNothing()
        {
            Host h; var s = Make(out h);
            Assert.Equal(0, s.Paste("x").Pasted);
        }

        [Fact]
        public void PasteStartsAtTopLeftOfSelection()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            s.ClickCell(5, 2, GridMods.None);
            Key(s, GridKey.Down, GridMods.Shift); Key(s, GridKey.Right, GridMods.Shift);
            s.Paste("p\tq");
            Assert.Equal("p", s.CellText(5, 2)); Assert.Equal("q", s.CellText(5, 3));
        }

        // ---------------------------------------------------------------- export / copy

        [Fact]
        public void CsvHasHeaderAndQuoting()
        {
            var host = new Host();
            var rows = new List<Dictionary<string, object>> { new Dictionary<string, object> { ["Name"] = "a,b", ["Mark"] = "q\"r" } };
            var s = new GridSession(rows, new[] { "Name", "Mark" }, host);
            var csv = s.ToCsv().Replace("\r\n", "\n");
            Assert.Equal("Name,Mark\n\"a,b\",\"q\"\"r\"\n", csv);
        }

        [Fact]
        public void CsvFollowsVisibleColumnsAndFilter()
        {
            Host h; var s = Make(out h);
            s.SetSearch("/ft name windows");
            var lines = s.ToCsv().Replace("\r\n", "\n").TrimEnd('\n').Split('\n');
            Assert.Equal("Name", lines[0]);
            Assert.Equal(6, lines.Length);
        }

        [Fact]
        public void CopyRowsIncludesHeaderCellsDoNot()
        {
            Host h; var s = Make(out h);
            s.GoToRow(1);
            var t = s.SelectionAsText().Replace("\r\n", "\n").TrimEnd('\n').Split('\n');
            Assert.Equal("Id\tName\tCategory\tArea\tMark", t[0]);
            Assert.StartsWith("1\tItem 1", t[1]);
            Key(s, GridKey.F2);
            Key(s, GridKey.Right, GridMods.Shift);
            Assert.Equal("Item 1\tWindows", s.SelectionAsText().TrimEnd('\r', '\n'));
        }

        [Fact]
        public void SelectedEntriesInEditModeAreRowsOfCells()
        {
            Host h; var s = Make(out h);
            Key(s, GridKey.F2);
            Key(s, GridKey.Down, GridMods.Shift);
            Assert.Equal(new[] { 0, 1 }, s.SelectedEntries().Select(e => (int)e["Id"]).ToArray());
        }

        [Fact]
        public void InitialSelectionSetsCursor()
        {
            Host h; var s = Make(out h);
            s.SelectInitial(new[] { 4, 6, 99 });
            Assert.Equal(new[] { 4, 6 }, s.SelectedRows().ToArray());   // replaces the default first-row selection
            Assert.Equal(4, s.CursorRow);
        }

        [Fact]
        public void EmptyDataIsSafe()
        {
            var host = new Host();
            var s = new GridSession(new List<Dictionary<string, object>>(), Props, host);
            Key(s, GridKey.Down); Key(s, GridKey.End); Key(s, GridKey.A, GridMods.Ctrl);
            s.SetSearch("x");
            Assert.Equal(0, s.RowCount);
            Assert.False(Key(s, GridKey.Space).Handled);
            Key(s, GridKey.F2);
            s.Paste("x");
            Assert.Empty(s.SelectedEntries());
        }

        [Fact]
        public void PrewarmedIndexGivesTheSameResultsAndSurvivesEdits()
        {
            var host = new Host();
            var s = new GridSession(Data(5000), Props, host);
            s.PrewarmIndex();
            s.SetSearch("\"item 42\"");
            Assert.Equal(111, s.RowCount);                // Item 42, 420-429, 4200-4299
            s.SetSearch("");
            s.PrewarmIndex();
            s.ApplyValue(7, 1, "renamed");                // rows change while a prewarm may be running: it is discarded
            s.SetSearch("renamed");
            Assert.Equal(1, s.RowCount);
        }

        [Fact]
        public void LargeDataSearchAndSortStayFast()
        {
            var host = new Host();
            var s = new GridSession(Data(100000), Props, host);
            var sw = System.Diagnostics.Stopwatch.StartNew();
            s.SetSearch("item 9999");
            s.ClickHeader(3, false);
            s.SetSearch("");
            s.ClickHeader(4, false);
            Assert.True(sw.ElapsedMilliseconds < 5000, sw.ElapsedMilliseconds + " ms");
            Assert.Equal(100000, s.RowCount);
        }
    }
}
