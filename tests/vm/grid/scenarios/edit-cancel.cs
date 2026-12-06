// edits are discarded when the grid is cancelled: Escape leaves edit mode, a second Escape cancels
var doc = EnsureDoc();
var ids = MakeSheets(doc, 3);
gui.GetMethod("SetCurrentUIDocument").Invoke(null, new object[] { UIApp.ActiveUIDocument });
var r = Grid(SheetRows(doc, ids), sheetProps, null, null, false);
return "returned=" + r.Count + " names=" + SheetNames(doc);
