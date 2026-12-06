// initial selection indices are selected on open and Enter returns them
var rows = MakeRows(200);
var r = Grid(rows, props, new List<int> { 5, 7, 150 }, null, false);
return "ids=" + Ids(r);
