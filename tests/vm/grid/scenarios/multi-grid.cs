// same command opened twice: with allowMultiple a second window opens (what DD does); without it the open one is reused
var doc = EnsureDoc();
var ids = MakeSheets(doc, 4);
gui.GetMethod("SetCurrentUIDocument").Invoke(null, new object[] { UIApp.ActiveUIDocument });
var rows1 = SheetRows(doc, ids);
var rows2 = SheetRows(doc, ids);
var rows3 = SheetRows(doc, ids);
var rows4 = SheetRows(doc, ids);
var mi = gui.GetMethod("DataGridModeless");
Action<List<Dictionary<string, object>>> noop = sel => { };
object[] Args(List<Dictionary<string, object>> r, bool multi)
{
  var ps = mi.GetParameters(); var a = new object[ps.Length];
  for (int i = 0; i < ps.Length; i++) a[i] = ps[i].HasDefaultValue ? ps[i].DefaultValue : null;
  a[0] = r; a[1] = sheetProps; a[2] = "multi-test"; a[3] = noop;
  a[Array.FindIndex(ps, p => p.Name == "allowMultiple")] = multi;
  return a;
}
var g1 = mi.Invoke(null, Args(rows1, true));
var g2 = mi.Invoke(null, Args(rows2, true));
var f = gui.GetField("_openModeless", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static);
var dict = (System.Collections.IDictionary)f.GetValue(null);
int afterMulti = dict.Count;
bool distinct = !object.ReferenceEquals(g1, g2);
// default (no allowMultiple) for another command name: second call returns the first
var psx = mi.GetParameters();
var a3 = Args(rows3, false); a3[2] = "single-test";
var a4 = Args(rows4, false); a4[2] = "single-test";
var s1 = mi.Invoke(null, a3);
var s2 = mi.Invoke(null, a4);
bool reused = object.ReferenceEquals(s1, s2);
int total = dict.Count;
var ddMulti = (bool)typeof(RevitBallet.Commands.ListElementsBase).GetProperty("AllowMultipleGrids").GetValue(new RevitBallet.Commands.DataGrid());
AppDomain.CurrentDomain.SetData("gridtest.handle", g1);
return "multiOpen=" + afterMulti + " distinct=" + distinct + " singleReused=" + reused + " total=" + total + " ddMulti=" + ddMulti;
