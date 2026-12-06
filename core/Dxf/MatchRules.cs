using System;
using System.Collections.Generic;
using System.Text;

namespace RevitBallet.Core.Dxf
{
    /// <summary>Pure rules of the DWG-to-detail-family command (no Revit types), kept here so they can be unit-tested.</summary>
    public static class MatchRules
    {
        /// <summary>A line style name Revit accepts: its forbidden characters become '_', empty becomes "0".</summary>
        public static string SanitizeStyleName(string s)
        {
            var sb = new StringBuilder();
            foreach (var ch in s ?? "") sb.Append("{}[]|;<>?`~\\:".IndexOf(ch) >= 0 ? '_' : ch);
            var r = sb.ToString().Trim();
            return r.Length == 0 ? "0" : r;
        }

        /// <summary>DXF lineweight (1/100 mm) to the Revit line weight number, thresholds measured on Revit's own DWG import (24 layers): up to 0.56 mm 1, 0.85 mm 2, 1.30 mm 3, 1.79 mm 4, above 5.</summary>
        public static int RevitWeight(int hundredthsMm) => hundredthsMm <= 56 ? 1 : hundredthsMm <= 85 ? 2 : hundredthsMm <= 130 ? 3 : hundredthsMm <= 179 ? 4 : 5;

        /// <summary>Does a hatch bounding box (feet) match an imported face bounding box? Tolerance 1/100 ft or 2 % of the size, whichever is larger (absorbs tessellation of curved boundaries).</summary>
        public static bool HatchMatchesFace(DxfText.Hatch h, double x0, double x1, double y0, double y1)
        {
            double tol = Math.Max(0.01, 0.02 * Math.Max(x1 - x0, y1 - y0));
            return Math.Abs(h.MinX - x0) < tol && Math.Abs(h.MaxX - x1) < tol && Math.Abs(h.MinY - y0) < tol && Math.Abs(h.MaxY - y1) < tol;
        }

        /// <summary>Index of the first hatch that matches the face, or -1. With a 'used' set, a hatch already given to another face is skipped when an unused one matches (two faces with the same box get their own hatches); when only used ones match, the first of them is returned.</summary>
        public static int FindHatch(IList<DxfText.Hatch> hatches, double x0, double x1, double y0, double y1, ISet<int> used = null)
        {
            int firstUsed = -1;
            for (int i = 0; i < hatches.Count; i++)
            {
                if (!HatchMatchesFace(hatches[i], x0, x1, y0, y1)) continue;
                if (used == null || !used.Contains(i)) { used?.Add(i); return i; }
                if (firstUsed < 0) firstUsed = i;
            }
            return firstUsed;
        }

        /// <summary>
        /// The pre-swap check: what the saved file holds must cover what the run says it created. Curve elements must be at least the detail curves created
        /// (the file also holds the boundary curves of filled regions, so more is normal); filled regions and text notes must match exactly; no import may be left.
        /// Returns null when fine, else the reason.
        /// </summary>
        public static string VerifyCounts(int savedCurveElements, int savedRegions, int savedTexts, int savedImports, int createdCurves, int createdRegions, int createdTexts)
        {
            if (savedCurveElements < createdCurves || savedRegions != createdRegions || savedTexts != createdTexts || savedImports != 0)
                return $"saved family does not match the run (curves {savedCurveElements} < {createdCurves}, regions {savedRegions} vs {createdRegions}, texts {savedTexts} vs {createdTexts}, imports {savedImports})";
            return null;
        }

        /// <summary>Centre and radius of the arc described by a polyline bulge (tan of a quarter of the included angle) between two vertices; false for a straight segment.</summary>
        public static bool BulgeArc(double x0, double y0, double x1, double y1, double bulge, out double cx, out double cy, out double r)
        {
            cx = cy = r = 0;
            double dx = x1 - x0, dy = y1 - y0, d = Math.Sqrt(dx * dx + dy * dy);
            if (bulge == 0 || d < 1e-12) return false;
            double off = d * (1 - bulge * bulge) / (4 * bulge);
            cx = (x0 + x1) / 2 + (-dy / d) * off; cy = (y0 + y1) / 2 + (dx / d) * off;
            r = d * (1 + bulge * bulge) / (4 * Math.Abs(bulge));
            return true;
        }

        /// <summary>Largest absolute coordinate (group codes 10-18 / 20-28) of a DXF; Revit shows a BLOCKING import dialog above 1E9 drawing units, so callers refuse such a file first.</summary>
        public static double MaxAbsCoordinate(string[] lines)
        {
            // only ENTITIES and BLOCKS count: the HEADER holds $EXTMAX/$LIMMAX placeholders such as 1E+20 in every file
            double max = 0; string section = null; bool afterSection = false;
            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                int code;
                string c = lines[i].Trim(), v = lines[i + 1].Trim();
                if (!int.TryParse(c, out code)) continue;
                if (code == 0) { afterSection = v == "SECTION"; if (v == "ENDSEC") section = null; continue; }
                if (code == 2 && afterSection) { section = v; afterSection = false; continue; }
                if (section != "ENTITIES" && section != "BLOCKS") continue;
                if ((code >= 10 && code <= 18) || (code >= 20 && code <= 28))
                {
                    double d;
                    if (double.TryParse(v, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out d) && Math.Abs(d) > max) max = Math.Abs(d);
                }
            }
            return max;
        }

        /// <summary>Entity types of the ENTITIES section that a detail family cannot contain; the report names them so nothing is lost silently.</summary>
        public static readonly string[] UnsupportedEntityTypes = { "IMAGE", "OLE2FRAME", "OLEFRAME", "WIPEOUT", "UNDERLAY", "PDFUNDERLAY", "DWFUNDERLAY", "DGNUNDERLAY", "LIGHT", "HELIX", "3DSOLID", "BODY", "REGION", "SURFACE", "MESH", "VIEWPORT" };

        /// <summary>Counts of the unsupported entity types in the ENTITIES section (model and paper space), e.g. {"IMAGE": 2}.</summary>
        public static System.Collections.Generic.Dictionary<string, int> CountUnsupported(string[] lines)
        {
            var res = new System.Collections.Generic.Dictionary<string, int>();
            string section = null; bool afterSection = false;
            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                int code; string v = lines[i + 1].Trim();
                if (!int.TryParse(lines[i].Trim(), out code)) continue;
                if (code == 0)
                {
                    if (v == "SECTION") { afterSection = true; continue; }
                    afterSection = false;
                    if (v == "ENDSEC") { section = null; continue; }
                    if (section == "ENTITIES" && Array.IndexOf(UnsupportedEntityTypes, v) >= 0) { int n; res.TryGetValue(v, out n); res[v] = n + 1; }
                    continue;
                }
                if (code == 2 && afterSection) { section = v; afterSection = false; }
            }
            return res;
        }

        /// <summary>True when the sibling DXF was last written more than 'toleranceSeconds' before the DWG: the drawing changed after the DXF copy was made, so text, hatch colours and overrides may not match.</summary>
        public static bool SiblingIsStale(DateTime dwgWrittenUtc, DateTime dxfWrittenUtc, double toleranceSeconds = 2.0)
        {
            return (dwgWrittenUtc - dxfWrittenUtc).TotalSeconds > toleranceSeconds;
        }

        /// <summary>True for an 'AutoCAD Binary DXF' file (sentinel at the start); the text readers only understand ASCII DXF.</summary>
        public static bool IsBinaryDxf(string path)
        {
            try
            {
                var sentinel = System.Text.Encoding.ASCII.GetBytes("AutoCAD Binary DXF");
                var buf = new byte[sentinel.Length];
                using (var fs = new System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.ReadWrite))
                    if (fs.Read(buf, 0, buf.Length) != buf.Length) return false;
                for (int i = 0; i < buf.Length; i++) if (buf[i] != sentinel[i]) return false;
                return true;
            }
            catch { return false; }
        }

        /// <summary>The DXF readers load the whole file as text (several copies in memory); above this size they are skipped so Revit is never put at risk.</summary>
        public const long MaxDxfBytes = 250L * 1024 * 1024;

        public static bool DxfTooLarge(string path)
        {
            try { return new System.IO.FileInfo(path).Length > MaxDxfBytes; } catch { return false; }
        }

        /// <summary>Paths of external references (xrefs): BLOCK definitions in the BLOCKS section whose flags (group 70) have bit 4 set carry the xref path in group 1.</summary>
        public static System.Collections.Generic.List<string> ListXrefs(string[] lines)
        {
            var res = new System.Collections.Generic.List<string>();
            string section = null; bool afterSection = false, inBlock = false; int flags = 0; string path = null;
            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                int code; string v = lines[i + 1].Trim();
                if (!int.TryParse(lines[i].Trim(), out code)) continue;
                if (code == 0)
                {
                    if (inBlock && (flags & 4) != 0 && !string.IsNullOrEmpty(path) && !res.Contains(path)) res.Add(path);
                    inBlock = false; flags = 0; path = null;
                    if (v == "SECTION") { afterSection = true; continue; }
                    afterSection = false;
                    if (v == "ENDSEC") { section = null; continue; }
                    if (section == "BLOCKS" && v == "BLOCK") inBlock = true;
                    continue;
                }
                if (code == 2 && afterSection) { section = v; afterSection = false; continue; }
                if (!inBlock) continue;
                if (code == 70) int.TryParse(v, out flags);
                else if (code == 1) path = v;
            }
            return res;
        }

        /// <summary>Number of ENTITIES-section entities that live in paper space (group 67 = 1); Revit's import and this converter only handle model space.</summary>
        public static int CountPaperSpace(string[] lines)
        {
            int n = 0; string section = null; bool afterSection = false, inEnt = false, counted = false;
            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                int code; string v = lines[i + 1].Trim();
                if (!int.TryParse(lines[i].Trim(), out code)) continue;
                if (code == 0)
                {
                    inEnt = false; counted = false;
                    if (v == "SECTION") { afterSection = true; continue; }
                    afterSection = false;
                    if (v == "ENDSEC") { section = null; continue; }
                    if (section == "ENTITIES") inEnt = true;
                    continue;
                }
                if (code == 2 && afterSection) { section = v; afterSection = false; continue; }
                if (inEnt && !counted && code == 67 && v == "1") { n++; counted = true; }
            }
            return n;
        }

        /// <summary>Value of the $INSUNITS header variable (0 = unitless, also when the variable is missing).</summary>
        public static int InsUnits(string[] lines)
        {
            string hdr = null; bool inHeader = false;
            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                string code = lines[i].Trim(), val = lines[i + 1].Trim();
                if (code == "0") { if (val == "SECTION") inHeader = false; else if (val == "ENDSEC") inHeader = false; hdr = null; }
                if (code == "2" && val == "HEADER") { inHeader = true; continue; }
                if (code == "2" && val != "HEADER") inHeader = false;
                if (!inHeader) continue;
                if (code == "9") hdr = val;
                else if (hdr == "$INSUNITS" && code == "70") { int u; return int.TryParse(val, out u) ? u : 0; }
            }
            return 0;
        }

        public const double RevitImportExtentLimit = 1e9;

        const double EndTol = 0.002; // feet, about 0.6 mm

        /// <summary>Does a DXF line/polyline/spline segment have the same end points (either direction) as an imported curve?</summary>
        public static bool SegmentMatchesEnds(DxfText.Seg sg, double ax, double ay, double bx, double by)
        {
            if (sg.IsArc) return false;
            bool fwd = Math.Abs(sg.X0 - ax) < EndTol && Math.Abs(sg.Y0 - ay) < EndTol && Math.Abs(sg.X1 - bx) < EndTol && Math.Abs(sg.Y1 - by) < EndTol;
            bool rev = Math.Abs(sg.X0 - bx) < EndTol && Math.Abs(sg.Y0 - by) < EndTol && Math.Abs(sg.X1 - ax) < EndTol && Math.Abs(sg.Y1 - ay) < EndTol;
            return fwd || rev;
        }

        /// <summary>Does a DXF arc/circle have the same centre and radius as an imported arc?</summary>
        public static bool SegmentMatchesArc(DxfText.Seg sg, double cx, double cy, double radius)
            => sg.IsArc && Math.Abs(sg.X0 - cx) < EndTol && Math.Abs(sg.Y0 - cy) < EndTol && Math.Abs(sg.Rad - radius) < EndTol;
    }
}
