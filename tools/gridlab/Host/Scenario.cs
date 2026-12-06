using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading.Tasks;

namespace GridLab
{
    internal static class Scenario
    {
        public static readonly string[] Queries =
        {
            "door", "door fire", "door || window", "!glazed", "\"fire door\"", "$level:Level 2", ">50", "*Type 2*", "fire glazed oak"
        };

        static double Mb(long b) { return Math.Round(b / 1048576.0, 1); }
        static long Priv() { return Process.GetCurrentProcess().PrivateMemorySize64; }

        public static async Task<Result> Run(IGridBackend be, int rowsN, int colsN, int scrollSteps)
        {
            var res = new Result { Backend = be.Name, Rows = rowsN, Cols = colsN, Framework = System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription };
            var data = GridData.Generate(rowsN, colsN);
            var sw = Stopwatch.StartNew();
            var index = data.BuildIndex();
            res.IndexBuildMs = sw.Elapsed.TotalMilliseconds;
            GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
            res.MemBaselineMB = Mb(Priv());

            // cold open
            sw.Restart();
            await be.OpenAsync(data, data.Rows);
            res.ColdOpenMs = sw.Elapsed.TotalMilliseconds;
            await Task.Delay(500);
            res.MemAfterOpenMB = Mb(Priv()); res.ExternalMB = Mb(be.ExternalMemoryBytes);

            // filters: engine time (shared, identical) and time until the result is on screen
            foreach (var q in Queries)
            {
                sw.Restart();
                var rows = index.Filter(q);
                double engine = sw.Elapsed.TotalMilliseconds;
                sw.Restart();
                await be.SetRowsAsync(rows);
                double paint = sw.Elapsed.TotalMilliseconds;
                res.Filters.Add(new Dictionary<string, object> { { "query", q }, { "rows", rows.Count }, { "engineMs", Math.Round(engine, 1) }, { "paintMs", Math.Round(paint, 1) } });
            }
            await be.SetRowsAsync(data.Rows);

            // scroll: page-sized jumps, time to painted per step
            var times = new List<double>();
            int page = 40;
            for (int i = 0; i < scrollSteps; i++)
            {
                int target = (int)((long)i * 997 % Math.Max(1, data.Rows.Count - page));
                sw.Restart();
                await be.ScrollToAsync(target);
                times.Add(sw.Elapsed.TotalMilliseconds);
            }
            times.Sort();
            res.ScrollP50Ms = Math.Round(times[times.Count / 2], 2); res.ScrollP95Ms = Math.Round(times[(int)(times.Count * 0.95)], 2); res.ScrollMaxMs = Math.Round(times[times.Count - 1], 2);
            res.ScrollFps = Math.Round(1000.0 / Math.Max(0.01, times.Average()), 1);

            sw.Restart();
            await be.SelectAllAsync();
            res.SelectAllMs = sw.Elapsed.TotalMilliseconds;

            await be.CloseAsync();
            await Task.Delay(300);
            GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
            res.MemAfterCloseMB = Mb(Priv());

            // warm open (second window)
            sw.Restart();
            await be.OpenAsync(data, data.Rows);
            res.WarmOpenMs = sw.Elapsed.TotalMilliseconds;
            await be.CloseAsync();
            return res;
        }
    }
}
