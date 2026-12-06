// column visibility, ordering and comparison filters from the search DSL; returned rows follow the filter
var rows = MakeRows(100);
var r = Grid(rows, props, null, null, true);
return "n=" + r.Count + " first=" + (r.Count > 0 ? r[0]["Id"].ToString() : "-");
