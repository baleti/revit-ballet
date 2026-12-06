// the grid is still open: do work in Revit from outside it, then close it
var log = (List<string>)AppDomain.CurrentDomain.GetData("gridtest.log");
var h = AppDomain.CurrentDomain.GetData("gridtest.handle");
var ht = h.GetType();
bool open1 = (bool)ht.GetProperty("IsOpen").GetValue(h);
var doc = UIApp.ActiveUIDocument.Document;
using (var t = new Transaction(doc, "outside work while the grid is open")) { t.Start(); doc.ProjectInformation.Name = "outside-work"; t.Commit(); }
string names = SheetNames(doc);
ht.GetMethod("Close").Invoke(h, null);
System.Threading.Thread.Sleep(300);
bool open2 = (bool)ht.GetProperty("IsOpen").GetValue(h);
return "open1=" + open1 + " open2=" + open2 + " log=" + string.Join(";", log) + " names=" + names;
