using System;
using System.Collections.Generic;
using System.Linq;
using RevitBallet.Core;

namespace GridLab
{
    /// <summary>Synthetic element rows that look like what the real grids show (category/family/type/level/mark/comments/areas...).</summary>
    public sealed class GridData
    {
        public List<string> Columns;
        public List<Dictionary<string, object>> Rows;

        public static readonly string[] ColumnNames =
        {
            "ElementId", "Category", "Family", "Type Name", "Level", "Mark", "Comments", "Area", "Volume", "Width", "Height", "Phase Created",
            "Workset", "Design Option", "Fire Rating", "Material", "Manufacturer", "Model", "Description", "Document"
        };
        static readonly string[] Cats = { "Doors", "Windows", "Walls", "Floors", "Rooms", "Furniture", "Generic Models", "Columns", "Ceilings", "Casework" };
        static readonly string[] Fams = { "Single-Flush", "Double-Glazed", "Basic Wall", "Curtain Wall", "M_Chair", "Fixed", "Sliding", "Louvre", "Stair", "Railing" };
        static readonly string[] Levels = { "Level 0", "Level 1", "Level 2", "Level 3", "Roof", "Basement" };
        static readonly string[] Words = { "fire", "glazed", "timber", "steel", "plasterboard", "oak", "exit", "accessible", "external", "internal", "acoustic", "smoke" };

        public static GridData Generate(int rows, int cols = 20, int seed = 42)
        {
            var r = new Random(seed);
            var names = ColumnNames.Take(Math.Min(cols, ColumnNames.Length)).ToList();
            while (names.Count < cols) names.Add("Param " + names.Count);
            var list = new List<Dictionary<string, object>>(rows);
            for (int i = 0; i < rows; i++)
            {
                var d = new Dictionary<string, object>(names.Count);
                foreach (var n in names)
                {
                    object v;
                    switch (n)
                    {
                        case "ElementId": v = 100000L + i; break;
                        case "Category": v = Cats[r.Next(Cats.Length)]; break;
                        case "Family": v = Fams[r.Next(Fams.Length)]; break;
                        case "Type Name": v = Fams[r.Next(Fams.Length)] + " " + (r.Next(5) * 100 + 600) + "x" + (r.Next(5) * 100 + 1800); break;
                        case "Level": v = Levels[r.Next(Levels.Length)]; break;
                        case "Mark": v = "M" + r.Next(1, 9999).ToString("D4"); break;
                        case "Comments": v = r.Next(3) == 0 ? "" : Words[r.Next(Words.Length)] + " " + Words[r.Next(Words.Length)]; break;
                        case "Area": case "Volume": case "Width": case "Height": v = Math.Round(r.NextDouble() * 100, 3); break;
                        default: v = n.Replace(' ', '_') + "-" + r.Next(1000); break;
                    }
                    d[n] = v;
                }
                list.Add(d);
            }
            return new GridData { Columns = names, Rows = list };
        }

        /// <summary>The same index the current grid builds (per column and all columns), as arrays instead of dictionaries.</summary>
        public Index BuildIndex() { return new Index(this); }
    }

    /// <summary>Search index + filtering through the shared RevitBallet.Core engine (so every backend filters identically).</summary>
    public sealed class Index
    {
        readonly GridData data;
        readonly Dictionary<string, Dictionary<int, string>> byCol = new Dictionary<string, Dictionary<int, string>>();
        readonly Dictionary<int, string> all = new Dictionary<int, string>();
        public Index(GridData d)
        {
            data = d;
            foreach (var c in d.Columns) byCol[c] = new Dictionary<int, string>();
            for (int i = 0; i < d.Rows.Count; i++)
            {
                var sb = new System.Text.StringBuilder();
                foreach (var c in d.Columns)
                {
                    object v;
                    if (d.Rows[i].TryGetValue(c, out v) && v != null) { var s = v.ToString().ToLowerInvariant(); byCol[c][i] = s; sb.Append(s).Append(' '); }
                }
                all[i] = sb.ToString();
            }
        }
        public List<Dictionary<string, object>> Filter(string query)
        {
            if (string.IsNullOrWhiteSpace(query)) return data.Rows;
            var groups = FilterQueryParser.Parse(query);
            var ctx = new RowMatchContext { PropertyNames = data.Columns, SearchIndexByColumn = byCol, SearchIndexAllColumns = all, SelectionSetLookup = _ => new HashSet<long>(), ForeignIdConverter = _ => 0 };
            return RowFilter.Filter(data.Rows, groups, ctx);
        }
    }
}
