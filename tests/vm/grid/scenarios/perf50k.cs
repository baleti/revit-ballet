// the case that made the stock grid take ~50 s to open: 50,000 rows x 12 columns
var rows = MakeWide(50000, 12);
var sw = System.Diagnostics.Stopwatch.StartNew();
var r = Grid(rows, WideProps(12), null, null, false);
return "returned=" + r.Count + " totalMs=" + sw.ElapsedMilliseconds;
