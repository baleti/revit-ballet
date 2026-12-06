// prelude shared by the grid scenarios (concatenated in front of scenarios/<name>.cs by run-scenario.sh)
using System; using System.Linq; using System.Collections.Generic; using System.Reflection; using System.Text;
Environment.SetEnvironmentVariable("REVIT_BALLET_DATAGRID_UI", "__MODE__");
Assembly rb = null;   // the newest commands assembly: a hot-reloaded copy is loaded after the installed one, so the last one in the list wins (works on .NET Framework and .NET 8)
foreach (var a in AppDomain.CurrentDomain.GetAssemblies())
  if (!a.IsDynamic && a.GetName().Name == "revit-ballet" && a.GetType("RevitBallet.Commands.CustomGUIs") != null) rb = a;
var gui = rb.GetType("RevitBallet.Commands.CustomGUIs");
Func<List<Dictionary<string, object>>, List<string>, List<int>, Func<List<Dictionary<string, object>>, bool>, bool, List<Dictionary<string, object>>> Grid =
  (rows, props, init, del, all) => (List<Dictionary<string, object>>)gui.GetMethod("DataGrid").Invoke(null, new object[] { rows, props, false, init, del, false, "grid-test", all });
Func<int, List<Dictionary<string, object>>> MakeRows = n =>
{
  var l = new List<Dictionary<string, object>>();
  string[] cats = { "Doors", "Windows", "Walls", "Floors" };
  for (int i = 0; i < n; i++)
    l.Add(new Dictionary<string, object> {
      ["Id"] = (long)i, ["Name"] = "Item " + i, ["Category"] = cats[i % 4], ["Area"] = i * 1.5, ["Mark"] = "M" + (n - i),
      ["Comments"] = i % 7 == 0 ? "café über 日本語" : "" });
  return l;
};
var props = new List<string> { "Id", "Name", "Category", "Area", "Mark", "Comments" };
Func<List<Dictionary<string, object>>, string> Ids = r => "[" + string.Join(",", r.Select(d => (long)d["Id"]).OrderBy(x => x)) + "]";   // sorted: the legacy grid returns selected rows in reverse order, the new one in view order
object res = null;
// --- Revit document helpers (scenarios that edit real elements); ElementId is int based up to Revit 2023, long based from 2024 ---
var idValueProp = typeof(ElementId).GetProperty("Value") ?? typeof(ElementId).GetProperty("IntegerValue");
Func<ElementId, long> IdV = id => Convert.ToInt64(idValueProp.GetValue(id));
var idCtor = typeof(ElementId).GetConstructor(new[] { typeof(long) }) ?? typeof(ElementId).GetConstructor(new[] { typeof(int) });
Func<long, ElementId> ToId = v => (ElementId)idCtor.Invoke(new object[] { idCtor.GetParameters()[0].ParameterType == typeof(long) ? (object)v : (object)(int)v });
Func<Document> EnsureDoc = () =>
{
  var app = UIApp.Application;
  if (UIApp.ActiveUIDocument == null)
  {
    var tpl = app.DefaultProjectTemplate;
    Document d = string.IsNullOrEmpty(tpl) ? app.NewProjectDocument(UnitSystem.Metric) : app.NewProjectDocument(tpl);
    var p = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "gridtest.rvt");
    if (System.IO.File.Exists(p)) System.IO.File.Delete(p);
    d.SaveAs(p); d.Close(false); UIApp.OpenAndActivateDocument(p);
  }
  return UIApp.ActiveUIDocument.Document;
};
// placeholder sheets T-100.. named "Test sheet i"; returns their ids; removes earlier test sheets first
Func<Document, int, List<long>> MakeSheets = (doc, n) =>
{
  var ids = new List<long>();
  using (var t = new Transaction(doc, "grid test sheets"))
  {
    t.Start();
    foreach (var old in new FilteredElementCollector(doc).OfClass(typeof(ViewSheet)).Cast<ViewSheet>().Where(s => s.SheetNumber.StartsWith("T-")).ToList()) doc.Delete(old.Id);
    for (int i = 0; i < n; i++) { var s = ViewSheet.CreatePlaceholder(doc); s.SheetNumber = "T-" + (100 + i); s.Name = "Test sheet " + i; ids.Add(IdV(s.Id)); }
    t.Commit();
  }
  return ids;
};
Func<Document, string> SheetNames = doc => string.Join("|", new FilteredElementCollector(doc).OfClass(typeof(ViewSheet)).Cast<ViewSheet>().Where(s => s.SheetNumber.StartsWith("T-") || s.SheetNumber.StartsWith("X-")).OrderBy(s => s.SheetNumber, StringComparer.Ordinal).Select(s => s.SheetNumber + "=" + s.Name));
Func<Document, List<long>, List<Dictionary<string, object>>> SheetRows = (doc, ids) => ids.Select(id => { var s = (ViewSheet)doc.GetElement(ToId(id)); return new Dictionary<string, object> { ["Id"] = id, ["Sheet Number"] = s.SheetNumber, ["Sheet Name"] = s.Name, ["Comments"] = "" }; }).ToList();
var sheetProps = new List<string> { "Id", "Sheet Number", "Sheet Name", "Comments" };
// wide synthetic table for performance runs: n rows x cols columns of mixed text and numbers
Func<int, int, List<Dictionary<string, object>>> MakeWide = (n, cols) =>
{
  var l = new List<Dictionary<string, object>>(n);
  string[] cats = { "Doors", "Windows", "Walls", "Floors", "Roofs", "Columns" };
  for (int i = 0; i < n; i++)
  {
    var d = new Dictionary<string, object> { ["Id"] = (long)i, ["Name"] = "Element " + i, ["Category"] = cats[i % cats.Length] };
    for (int c = 3; c < cols; c++) d["Param " + c] = (i % (c + 2) == 0) ? (object)(i * 0.5 + c) : "value " + (i % 97) + " col " + c;
    l.Add(d);
  }
  return l;
};
Func<int, List<string>> WideProps = cols => new[] { "Id", "Name", "Category" }.Concat(Enumerable.Range(3, cols - 3).Select(c => "Param " + c)).ToList();
