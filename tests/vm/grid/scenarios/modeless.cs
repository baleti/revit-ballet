// modeless grid: opens and returns at once; Enter runs the action in an API context; edits apply live; the user keeps working in Revit
var doc = EnsureDoc();
var ids = MakeSheets(doc, 4);
gui.GetMethod("SetCurrentUIDocument").Invoke(null, new object[] { UIApp.ActiveUIDocument });
var rows = SheetRows(doc, ids);
var log = new List<string>();
AppDomain.CurrentDomain.SetData("gridtest.log", log);
Action<List<Dictionary<string, object>>> onActivate = sel =>
{
  using (var t = new Transaction(doc, "grid activate"))
  {
    t.Start();
    doc.ProjectInformation.Name = "activated:" + string.Join(",", sel.Select(d => d["Sheet Number"]));
    t.Commit();
  }
  log.Add("activated " + sel.Count);
};
Action applied = () => log.Add("edits-applied");
var m = gui.GetMethod("DataGridModeless").Invoke(null, new object[] { rows, sheetProps, "grid-modeless-test", onActivate, false, null, null, applied });
AppDomain.CurrentDomain.SetData("gridtest.handle", m);
return "opened=" + (m != null);
