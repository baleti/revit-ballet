// edit mode: select three cells of the Sheet Number column, open the advanced edit dialog (F2 again), pattern "{}-v2"
var doc = EnsureDoc();
var ids = MakeSheets(doc, 5);
gui.GetMethod("SetCurrentUIDocument").Invoke(null, new object[] { UIApp.ActiveUIDocument });
var r = Grid(SheetRows(doc, ids), sheetProps, null, null, false);
return "returned=" + r.Count + " names=" + SheetNames(doc);
