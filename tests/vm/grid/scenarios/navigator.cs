// DataGridNavigator as the converted commands use it: the grid stays open, Enter opens the chosen view through RequestViewChange
var doc = EnsureDoc();
var uidoc = UIApp.ActiveUIDocument;
gui.GetMethod("SetCurrentUIDocument").Invoke(null, new object[] { uidoc });
// two drafting views of our own: plan views are tied to levels and Revit asks before renaming those
var existing = new FilteredElementCollector(doc).OfClass(typeof(ViewDrafting)).Cast<ViewDrafting>().ToList();
if (!existing.Any(v => v.Name == "gridnav-A") || !existing.Any(v => v.Name == "gridnav-B"))
{
  var dtype = new FilteredElementCollector(doc).OfClass(typeof(ViewFamilyType)).Cast<ViewFamilyType>().First(x => x.ViewFamily == ViewFamily.Drafting);
  using (var t = new Transaction(doc, "grid test views"))
  {
    t.Start();
    foreach (var n in new[] { "gridnav-A", "gridnav-B" })
      if (!existing.Any(v => v.Name == n)) ViewDrafting.Create(doc, dtype.Id).Name = n;
    t.Commit();
  }
}
var views = new FilteredElementCollector(doc).OfClass(typeof(ViewDrafting)).Cast<ViewDrafting>().OrderBy(v => v.Name, StringComparer.Ordinal).ToList();
var rows = views.Select(v => new Dictionary<string, object> { ["Id"] = IdV(v.Id), ["Name"] = v.Name, ["__OriginalObject"] = v }).ToList();
var log = new List<string>();
AppDomain.CurrentDomain.SetData("gridtest.log", log);
Action<List<Dictionary<string, object>>> activate = sel =>
{
  foreach (var v in sel.Select(d => (View)d["__OriginalObject"])) uidoc.RequestViewChange(v);
  log.Add("opened " + string.Join(",", sel.Select(d => d["Name"])));
};
Action applied = () => log.Add("cache-invalidated");
gui.GetMethod("DataGridNavigator").Invoke(null, new object[] { rows, new List<string> { "Id", "Name" }, null, activate, applied, "navigator-test" });
return "views=" + rows.Count + " active-before=" + uidoc.ActiveView.Name;
