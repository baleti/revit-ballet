// screenshots of edit mode (cells selected, read-only columns dimmed), then cancel; nothing is changed in the model
var doc = EnsureDoc();
var ids = MakeSheets(doc, 12);
gui.GetMethod("SetCurrentUIDocument").Invoke(null, new object[] { UIApp.ActiveUIDocument });
var r = Grid(SheetRows(doc, ids), sheetProps, null, null, false);
return "count=" + r.Count + " names=" + SheetNames(doc).Split('|').Length;
