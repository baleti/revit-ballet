using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace RevitBallet.Core
{
    /// <summary>Lowercased text of every cell (per column) and of every row (all cells joined), built in parallel for big row counts.
    /// The grid hands the per-row text to the query engine as its free-text haystack.</summary>
    public static class SearchIndex
    {
        const int ParallelThreshold = 20000;
        const int ChunkSize = 4096;

        public static void Build(List<Dictionary<string, object>> rows, IReadOnlyList<string> propertyNames, out string[][] columnTexts, out string[] allTexts)
        {
            int n = rows.Count, p = propertyNames.Count;
            var cols = new string[p][];
            for (int i = 0; i < p; i++) cols[i] = new string[n];
            var all = new string[n];
            Action<int, int> body = (from, to) =>
            {
                var parts = new string[p];
                for (int r = from; r < to; r++)
                {
                    var entry = rows[r];
                    int used = 0;
                    for (int i = 0; i < p; i++)
                    {
                        object v;
                        if (entry.TryGetValue(propertyNames[i], out v) && v != null)
                        {
                            string s = v.ToString().ToLowerInvariant();
                            cols[i][r] = s; parts[used++] = s;
                        }
                    }
                    all[r] = used == 0 ? "" : string.Join(" ", parts, 0, used) + " ";
                }
            };
            if (n >= ParallelThreshold)
            {
                int chunks = (n + ChunkSize - 1) / ChunkSize;
                Parallel.For(0, chunks, c => body(c * ChunkSize, Math.Min(n, (c + 1) * ChunkSize)));
            }
            else body(0, n);
            columnTexts = cols; allTexts = all;
        }
    }
}
