// edit mode: paste three names into the Sheet Name column; they are applied to Revit when the grid is accepted
var doc = EnsureDoc();
var ids = MakeSheets(doc, 5);
gui.GetMethod("SetCurrentUIDocument").Invoke(null, new object[] { UIApp.ActiveUIDocument });
var rows = SheetRows(doc, ids);
var r = Grid(rows, sheetProps, null, null, false);
return "returned=" + r.Count + " names=" + SheetNames(doc);
