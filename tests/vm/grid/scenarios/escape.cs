// Escape cancels: nothing is returned
var rows = MakeRows(10);
var r = Grid(rows, props, new List<int> { 4 }, null, false);
return "count=" + r.Count;
