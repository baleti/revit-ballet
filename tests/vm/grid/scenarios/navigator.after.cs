var log = (List<string>)AppDomain.CurrentDomain.GetData("gridtest.log");
var active = UIApp.ActiveUIDocument.ActiveView;
var f = gui.GetField("_openModeless", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static);
var dict = (System.Collections.IDictionary)f.GetValue(null);
int open = dict.Count;
string activeName = active.Name;
foreach (var g in new System.Collections.ArrayList(dict.Values)) g.GetType().GetMethod("Close").Invoke(g, null);
return "open=" + open + " log=" + string.Join(";", log) + " active=" + activeName;
