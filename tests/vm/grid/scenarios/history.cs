// search history: a query is recorded when the box loses focus; F4 lists it and Enter puts it back
var rows = MakeRows(400);
var r = Grid(rows, props, null, null, false);
return "count=" + r.Count;
