var f = gui.GetField("_openModeless", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static);
var dict = (System.Collections.IDictionary)f.GetValue(null);
int open = dict.Count;
foreach (var g in new System.Collections.ArrayList(dict.Values)) g.GetType().GetMethod("Close").Invoke(g, null);
return "open=" + open + " afterClose=" + dict.Count;
