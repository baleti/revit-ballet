// Space with an empty search selects the next row and accepts (used to cycle through views)
var rows = MakeRows(10);
var r = Grid(rows, props, new List<int> { 4 }, null, false);
return "ids=" + Ids(r);
