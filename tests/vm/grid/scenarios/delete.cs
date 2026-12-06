// Delete key calls the delete callback with the selected rows; rows the callback accepts disappear
var rows = MakeRows(30);
var deleted = new List<long>();
var r = Grid(rows, props, null, es => { deleted.AddRange(es.Select(d => (long)d["Id"])); return true; }, false);
return "deleted=" + string.Join(",", deleted.OrderBy(x => x)) + " selected=" + Ids(r);
