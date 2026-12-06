using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace RevitBallet.Core.Dxf
{
    /// <summary>
    /// Revit-free ASCII DXF readers used by the DWG-to-detail-family command: text (TEXT/MTEXT/ATTRIB/DIMENSION/MULTILEADER with INSERT transforms),
    /// hatch colours (bounding boxes), per-entity override segments and the layer table. Coordinates are returned in feet.
    /// </summary>
public static class DxfText
    {
        public struct Item { public double X, Y, Height, Rotation; public string Text; public int H, V; } // H: 0 left, 1 centre, 2 right; V: 0 bottom/baseline, 1 middle, 2 top
        sealed class InsRec { public string name; public double x, y, sx, sy, rot; public InsRec(string n, double x_, double y_, double sx_, double sy_, double r) { name = n; x = x_; y = y_; sx = sx_; sy = sy_; rot = r; } }
        struct PtD { public double X, Y; public PtD(double x, double y) { X = x; Y = y; } }
        sealed class XY { public double x, y; public XY(double x_, double y_) { x = x_; y = y_; } }
        public static bool HideHiddenLayers = true; // follows Options.VisibleLayersOnly
        static int ToInt(string v) { return int.TryParse(v, out var r) ? r : 0; }
        static double ToD(string v) { return double.TryParse(v, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var r) ? r : 0; }
        /// <summary>DXF lines with the right text encoding: UTF-8 from AutoCAD 2007 (AC1021) on, the ANSI code page (Latin-1 here) before.</summary>
        public static string[] ReadDxfLines(string path)
        {
            var bytes = File.ReadAllBytes(path);
            string head = Encoding.ASCII.GetString(bytes, 0, Math.Min(bytes.Length, 20000));
            var m = System.Text.RegularExpressions.Regex.Match(head, @"\$ACADVER\s*\r?\n\s*1\s*\r?\n\s*AC(\d+)");
            int ver = m.Success ? ToInt(m.Groups[1].Value) : 1032;
            string text = (ver < 1021 ? Encoding.GetEncoding("iso-8859-1") : Encoding.UTF8).GetString(bytes);
            if (text.Length > 0 && text[0] == '\uFEFF') text = text.Substring(1);
            var lines = text.Split('\n');
            for (int i = 0; i < lines.Length; i++) if (lines[i].EndsWith("\r")) lines[i] = lines[i].Substring(0, lines[i].Length - 1);
            return lines;
        }
        public struct Seg { public double X0, Y0, X1, Y1; public int R, G, B; public bool IsArc; public double Rad; public string Linetype; public bool HasColor; public int Lineweight; } // IsArc: X0,Y0 = centre, Rad = radius; Lineweight: DXF hundredths of a mm, -1 = no override (0 is a real 0.00 mm)
        /// <summary>Segments of top-level LINE and LWPOLYLINE entities with an explicit colour (true colour or ACI 1-9/250-255); feet, header units and DIMLFAC applied.</summary>
        public static List<Seg> ReadColoredSegments(string path)
        {
            var lines = ReadDxfLines(path);
            var inv = System.Globalization.CultureInfo.InvariantCulture;
            double scale = 1.0 / 304.8, dimlfac = 1.0;
            var top = new List<Seg>();
            string section = null, ent = null, hdr = null;
            var hiddenL = HiddenLayers(lines);
            // block definitions: segments in raw block units, INSERTs; expanded at the end
            var bSegs = new Dictionary<string, List<Seg>>(StringComparer.OrdinalIgnoreCase);
            var bIns = new Dictionary<string, List<InsRec>>(StringComparer.OrdinalIgnoreCase);
            var bBase = new Dictionary<string, XY>(StringComparer.OrdinalIgnoreCase);
            var topIns = new List<InsRec>();
            bool ps = false; string bname = null, curB = null, iname = null, il = null; double bx = 0, by = 0, ix = 0, iy = 0, isx = 1, isy = 1, irot = 0; string el = null;
            int aci = 256, tc = -1, flags = 0, lw = -1; string lt = null; double rad = 0, ep0 = 0, ep1 = 2 * Math.PI; double x0 = 0, y0 = 0, x1 = 0, y1 = 0; var vx = new List<double>(); var vy = new List<double>(); var vb = new List<double>(); var fx = new List<double>(); var fy = new List<double>(); double? px = null, pfx = null;
            void Flush()
            {
                if ((section == "ENTITIES" || (section == "BLOCKS" && curB != null)) && (ent == "LINE" || ent == "LWPOLYLINE" || ent == "ARC" || ent == "CIRCLE" || ent == "SPLINE" || ent == "ELLIPSE") && !(el != null && hiddenL.Contains(el)) && !(ps && section == "ENTITIES"))
                {
                    List<Seg> res = section == "ENTITIES" ? top : (bSegs.TryGetValue(curB, out var bl0) ? bl0 : (bSegs[curB] = new List<Seg>()));
                    int[] rgb = null;
                    if (tc >= 0) rgb = new[] { (tc >> 16) & 255, (tc >> 8) & 255, tc & 255 };
                    else if (aci >= 1 && aci != 256) AciRgb(aci, out rgb);
                    bool hasLt = lt != null && !lt.Equals("BYLAYER", StringComparison.OrdinalIgnoreCase) && !lt.Equals("BYBLOCK", StringComparison.OrdinalIgnoreCase);
                    if (rgb != null || hasLt || lw >= 0)
                    {
                        bool hc = rgb != null; if (rgb == null) rgb = new[] { 0, 0, 0 };
                        double k = section == "ENTITIES" ? scale * dimlfac : 1.0; // block segments stay in block units until expanded
                        if (ent == "ARC" || ent == "CIRCLE") res.Add(new Seg { IsArc = true, X0 = x0 * k, Y0 = y0 * k, Rad = rad * k, R = rgb[0], G = rgb[1], B = rgb[2], HasColor = hc, Linetype = hasLt ? lt : null, Lineweight = lw });
                        else if (ent == "ELLIPSE")
                        {
                            // x0,y0 centre; x1,y1 major axis vector; rad = minor/major ratio; ep0..ep1 start/end parameters. A full ellipse is matched through the major-axis end points
                            // (both halves of Revit's split ellipse have them as end points); a partial one through the points at its start and end parameters.
                            double mx = x1, my = y1, nx = -my * rad, ny = mx * rad;
                            bool full = Math.Abs((ep1 - ep0) - 2 * Math.PI) < 1e-6;
                            double ax = x0 + mx, ay = y0 + my, bx2 = x0 - mx, by2 = y0 - my;
                            if (!full) { ax = x0 + mx * Math.Cos(ep0) + nx * Math.Sin(ep0); ay = y0 + my * Math.Cos(ep0) + ny * Math.Sin(ep0); bx2 = x0 + mx * Math.Cos(ep1) + nx * Math.Sin(ep1); by2 = y0 + my * Math.Cos(ep1) + ny * Math.Sin(ep1); }
                            res.Add(new Seg { X0 = ax * k, Y0 = ay * k, X1 = bx2 * k, Y1 = by2 * k, R = rgb[0], G = rgb[1], B = rgb[2], HasColor = hc, Linetype = hasLt ? lt : null, Lineweight = lw });
                        }
                        else if (ent == "LINE") res.Add(new Seg { X0 = x0 * k, Y0 = y0 * k, X1 = x1 * k, Y1 = y1 * k, R = rgb[0], G = rgb[1], B = rgb[2], HasColor = hc, Linetype = hasLt ? lt : null, Lineweight = lw });
                        else if (ent == "SPLINE")
                        {
                            var sxs = fx.Count >= 2 ? fx : vx; var sys = fx.Count >= 2 ? fy : vy; // fit points when the spline has them, else control points
                            if (sxs.Count >= 2) res.Add(new Seg { X0 = sxs[0] * k, Y0 = sys[0] * k, X1 = sxs[sxs.Count - 1] * k, Y1 = sys[sys.Count - 1] * k, R = rgb[0], G = rgb[1], B = rgb[2], HasColor = hc, Linetype = hasLt ? lt : null, Lineweight = lw });
                        }
                        else
                        {
                            int n = vx.Count;
                            void Seg2(int a, int b)
                            {
                                double bu = a < vb.Count ? vb[a] : 0;
                                if (bu != 0 && MatchRules.BulgeArc(vx[a], vy[a], vx[b], vy[b], bu, out var bcx, out var bcy, out var br))   // an arc segment: matched by centre and radius like an ARC
                                    res.Add(new Seg { IsArc = true, X0 = bcx * k, Y0 = bcy * k, Rad = br * k, R = rgb[0], G = rgb[1], B = rgb[2], HasColor = hc, Linetype = hasLt ? lt : null, Lineweight = lw });
                                else
                                    res.Add(new Seg { X0 = vx[a] * k, Y0 = vy[a] * k, X1 = vx[b] * k, Y1 = vy[b] * k, R = rgb[0], G = rgb[1], B = rgb[2], HasColor = hc, Linetype = hasLt ? lt : null, Lineweight = lw });
                            }
                            for (int i = 0; i + 1 < n; i++) Seg2(i, i + 1);
                            if ((flags & 1) != 0 && n > 2) Seg2(n - 1, 0);
                        }
                    }
                }
                if (ent == "BLOCK" && section == "BLOCKS" && bname != null) { curB = bname; bBase[bname] = new XY(bx, by); }
                if (ent == "INSERT" && iname != null && !(il != null && hiddenL.Contains(il)))
                {
                    if (section == "ENTITIES") topIns.Add(new InsRec(iname, ix, iy, isx, isy, irot));
                    else if (section == "BLOCKS" && curB != null) { if (!bIns.TryGetValue(curB, out var il2)) bIns[curB] = il2 = new List<InsRec>(); il2.Add(new InsRec(iname, ix, iy, isx, isy, irot)); }
                }
                if (ent == "BLOCK") bname = null;
                iname = null; il = null; el = null; ps = false; ix = iy = 0; isx = isy = 1; irot = 0; bx = by = 0;
                ent = null; aci = 256; tc = -1; flags = 0; lw = -1; lt = null; rad = 0; ep0 = 0; ep1 = 2 * Math.PI; x0 = y0 = x1 = y1 = 0; vx.Clear(); vy.Clear(); vb.Clear(); fx.Clear(); fy.Clear(); px = null; pfx = null;
            }
            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                string code = lines[i].Trim(), val = lines[i + 1].Trim();
                if (code == "9") hdr = val;
                else if (hdr == "$INSUNITS" && code == "70")
                {
                    int u = ToInt(val);
                    scale = u == 1 ? 1.0 / 12 : u == 2 ? 1.0 : u == 5 ? 1.0 / 30.48 : u == 6 ? 1.0 / 0.3048 : u == 14 ? 1.0 / 0.03048 : 1.0 / 304.8;
                    hdr = null;
                }
                else if (hdr == "$DIMLFAC" && code == "40") { double.TryParse(val, System.Globalization.NumberStyles.Float, inv, out dimlfac); dimlfac = Math.Abs(dimlfac); if (dimlfac == 0) dimlfac = 1; /* negative = viewport scale in paper space, not a geometry factor */ hdr = null; }
                else if (code == "0") { Flush(); if (val == "ENDSEC") section = null; ent = val; }
                else if (ent == "SECTION" && code == "2") { section = val; ent = null; }
                else if (ent == "BLOCK") { if (code == "2") bname = val; else if (code == "10") bx = ToD(val); else if (code == "20") by = ToD(val); }
                else if (ent == "INSERT")
                {
                    if (code == "2") iname = val; else if (code == "8") il = val;
                    else if (code == "10") ix = ToD(val); else if (code == "20") iy = ToD(val);
                    else if (code == "41") isx = ToD(val); else if (code == "42") isy = ToD(val);
                    else if (code == "50") irot = ToD(val) * Math.PI / 180.0;
                }
                else if (ent == "LINE" || ent == "LWPOLYLINE" || ent == "ARC" || ent == "CIRCLE" || ent == "SPLINE" || ent == "ELLIPSE")
                {
                    if (code == "8") el = val;
                    else if (code == "67") ps = ToInt(val) == 1;
                    else if (code == "370") { lw = int.TryParse(val, out var lwv) && lwv >= 0 ? lwv : -1; } // -1 BYLAYER, -2 BYBLOCK, -3 default and junk: no override
                    else if (code == "6") lt = val;
                    else if ((ent == "ARC" || ent == "CIRCLE" || ent == "ELLIPSE") && code == "40") rad = ToD(val);
                    else if (ent == "ELLIPSE" && code == "41") ep0 = ToD(val);
                    else if (ent == "ELLIPSE" && code == "42") ep1 = ToD(val);
                    else if (code == "62") aci = ToInt(val);
                    else if (code == "420") tc = ToInt(val);
                    else if (code == "70" && ent == "LWPOLYLINE") flags = ToInt(val);
                    else if ((ent == "LINE" || ent == "ARC" || ent == "CIRCLE" || ent == "ELLIPSE") && code == "10") x0 = ToD(val);
                    else if ((ent == "LINE" || ent == "ARC" || ent == "CIRCLE" || ent == "ELLIPSE") && code == "20") y0 = ToD(val);
                    else if ((ent == "LINE" || ent == "ELLIPSE") && code == "11") x1 = ToD(val);
                    else if ((ent == "LINE" || ent == "ELLIPSE") && code == "21") y1 = ToD(val);
                    else if (ent == "SPLINE" && code == "11") pfx = ToD(val);
                    else if (ent == "SPLINE" && code == "21" && pfx.HasValue) { fx.Add(pfx.Value); fy.Add(ToD(val)); pfx = null; }
                    else if ((ent == "LWPOLYLINE" || ent == "SPLINE") && code == "10") px = ToD(val);
                    else if ((ent == "LWPOLYLINE" || ent == "SPLINE") && code == "20" && px.HasValue) { vx.Add(px.Value); vy.Add(ToD(val)); vb.Add(0); px = null; }
                    else if (ent == "LWPOLYLINE" && code == "42") { if (vb.Count > 0) vb[vb.Count - 1] = ToD(val); }
                }
            }
            Flush();
            // expand block segments through the INSERT transforms (lines/polylines/splines: end points; arcs/circles: centre, radius times the scale)
            double kk = scale * dimlfac;
            void Emit(string name, double ox, double oy, double sX, double sY, double rA, int depth)
            {
                if (depth > 4 || !bBase.TryGetValue(name, out var bb)) return;
                double c = Math.Cos(rA), sn = Math.Sin(rA);
                PtD T(double px0, double py0) { double lx = (px0 - bb.x) * sX, ly = (py0 - bb.y) * sY; return new PtD(ox + lx * c - ly * sn, oy + lx * sn + ly * c); }
                if (bSegs.TryGetValue(name, out var sl))
                    foreach (var sg in sl)
                    {
                        var n = sg;
                        if (sg.IsArc) { var q = T(sg.X0, sg.Y0); n.X0 = q.X * kk; n.Y0 = q.Y * kk; n.Rad = sg.Rad * Math.Abs(sX) * kk; }
                        else { var q0 = T(sg.X0, sg.Y0); var q1 = T(sg.X1, sg.Y1); n.X0 = q0.X * kk; n.Y0 = q0.Y * kk; n.X1 = q1.X * kk; n.Y1 = q1.Y * kk; }
                        top.Add(n);
                    }
                if (bIns.TryGetValue(name, out var inner))
                    foreach (var ins in inner)
                    {
                        double lx = (ins.x - bb.x) * sX, ly = (ins.y - bb.y) * sY;
                        Emit(ins.name, ox + lx * c - ly * sn, oy + lx * sn + ly * c, sX * ins.sx, sY * ins.sy, rA + ins.rot, depth + 1);
                    }
            }
            foreach (var ins in topIns) Emit(ins.name, ins.x, ins.y, ins.sx, ins.sy, ins.rot, 1);
            return top;
        }

        public struct Hatch { public double MinX, MinY, MaxX, MaxY; public int R, G, B; }
        // AutoCAD colour index (ACI) palette, index 0 unused (ByBlock); 0xRRGGBB. Entries 10-249 follow AutoCAD's hue/value/saturation pattern (the ezdxf table has 21 corrupt entries), 250-254 the grey ramp, 7 is black (white on a dark background in AutoCAD)
        static readonly int[] AciTable = {
            0x000000, 0xFF0000, 0xFFFF00, 0x00FF00, 0x00FFFF, 0x0000FF, 0xFF00FF, 0x000000,
            0x808080, 0xC0C0C0, 0xFF0000, 0xFF7F7F, 0xA50000, 0xA55252, 0x7F0000, 0x7F3F3F,
            0x4C0000, 0x4C2626, 0x260000, 0x261313, 0xFF3F00, 0xFF9F7F, 0xA52900, 0xA56752,
            0x7F1F00, 0x7F4F3F, 0x4C1300, 0x4C2F26, 0x260900, 0x261713, 0xFF7F00, 0xFFBF7F,
            0xA55200, 0xA57C52, 0x7F3F00, 0x7F5F3F, 0x4C2600, 0x4C3926, 0x261300, 0x261C13,
            0xFFBF00, 0xFFDF7F, 0xA57C00, 0xA59152, 0x7F5F00, 0x7F6F3F, 0x4C3900, 0x4C4226,
            0x261C00, 0x262113, 0xFFFF00, 0xFFFF7F, 0xA5A500, 0xA5A552, 0x7F7F00, 0x7F7F3F,
            0x4C4C00, 0x4C4C26, 0x262600, 0x262613, 0xBFFF00, 0xDFFF7F, 0x7CA500, 0x91A552,
            0x5F7F00, 0x6F7F3F, 0x394C00, 0x424C26, 0x1C2600, 0x212613, 0x7FFF00, 0xBFFF7F,
            0x52A500, 0x7CA552, 0x3F7F00, 0x5F7F3F, 0x264C00, 0x394C26, 0x132600, 0x1C2613,
            0x3FFF00, 0x9FFF7F, 0x29A500, 0x67A552, 0x1F7F00, 0x4F7F3F, 0x134C00, 0x2F4C26,
            0x092600, 0x172613, 0x00FF00, 0x7FFF7F, 0x00A500, 0x52A552, 0x007F00, 0x3F7F3F,
            0x004C00, 0x264C26, 0x002600, 0x132613, 0x00FF3F, 0x7FFF9F, 0x00A529, 0x52A567,
            0x007F1F, 0x3F7F4F, 0x004C13, 0x264C2F, 0x002609, 0x132617, 0x00FF7F, 0x7FFFBF,
            0x00A552, 0x52A57C, 0x007F3F, 0x3F7F5F, 0x004C26, 0x264C39, 0x002613, 0x13261C,
            0x00FFBF, 0x7FFFDF, 0x00A57C, 0x52A591, 0x007F5F, 0x3F7F6F, 0x004C39, 0x264C42,
            0x00261C, 0x132621, 0x00FFFF, 0x7FFFFF, 0x00A5A5, 0x52A5A5, 0x007F7F, 0x3F7F7F,
            0x004C4C, 0x264C4C, 0x002626, 0x132626, 0x00BFFF, 0x7FDFFF, 0x007CA5, 0x5291A5,
            0x005F7F, 0x3F6F7F, 0x00394C, 0x26424C, 0x001C26, 0x132126, 0x007FFF, 0x7FBFFF,
            0x0052A5, 0x527CA5, 0x003F7F, 0x3F5F7F, 0x00264C, 0x26394C, 0x001326, 0x131C26,
            0x003FFF, 0x7F9FFF, 0x0029A5, 0x5267A5, 0x001F7F, 0x3F4F7F, 0x00134C, 0x262F4C,
            0x000926, 0x131726, 0x0000FF, 0x7F7FFF, 0x0000A5, 0x5252A5, 0x00007F, 0x3F3F7F,
            0x00004C, 0x26264C, 0x000026, 0x131326, 0x3F00FF, 0x9F7FFF, 0x2900A5, 0x6752A5,
            0x1F007F, 0x4F3F7F, 0x13004C, 0x2F264C, 0x090026, 0x171326, 0x7F00FF, 0xBF7FFF,
            0x5200A5, 0x7C52A5, 0x3F007F, 0x5F3F7F, 0x26004C, 0x39264C, 0x130026, 0x1C1326,
            0xBF00FF, 0xDF7FFF, 0x7C00A5, 0x9152A5, 0x5F007F, 0x6F3F7F, 0x39004C, 0x42264C,
            0x1C0026, 0x211326, 0xFF00FF, 0xFF7FFF, 0xA500A5, 0xA552A5, 0x7F007F, 0x7F3F7F,
            0x4C004C, 0x4C264C, 0x260026, 0x261326, 0xFF00BF, 0xFF7FDF, 0xA5007C, 0xA55291,
            0x7F005F, 0x7F3F6F, 0x4C0039, 0x4C2642, 0x26001C, 0x261321, 0xFF007F, 0xFF7FBF,
            0xA50052, 0xA5527C, 0x7F003F, 0x7F3F5F, 0x4C0026, 0x4C2639, 0x260013, 0x26131C,
            0xFF003F, 0xFF7F9F, 0xA50029, 0xA55267, 0x7F001F, 0x7F3F4F, 0x4C0013, 0x4C262F,
            0x260009, 0x261317, 0x333333, 0x505050, 0x696969, 0x828282, 0xBEBEBE, 0xFFFFFF,
        };
        public static bool AciRgb(int c, out int[] rgb)
        {
            rgb = null;
            if (c < 1 || c > 255) return false; // 0 = ByBlock, 256 = ByLayer: not a colour
            int v = AciTable[c];
            rgb = new[] { (v >> 16) & 255, (v >> 8) & 255, v & 255 };
            return true;
        }
        /// <summary>HATCH entities from an ASCII DXF: bounding box of the boundary vertices (feet) and the fill colour (true colour, ACI 1-9/250-255, or the layer colour for BYLAYER).</summary>
        public static List<Hatch> ReadHatches(string path)
        {
            var lines = ReadDxfLines(path);
            var hiddenL = HiddenLayers(lines);
            var inv = System.Globalization.CultureInfo.InvariantCulture;
            double scale = 1.0 / 304.8, dimlfac = 1.0;
            var layerAci = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var res = new List<Hatch>();
            string ent = null, hdr = null, lname = null, section = null; int aci = 256, tc = -1; string hl = null;
            var xs = new List<double>(); var ys = new List<double>(); double? px = null;
            bool ps = false, pclosed = false; var pvx = new List<double>(); var pvy = new List<double>(); var pbu = new List<double>();
            bool seed = false; bool isPoly = false; int edgeType = 0; double cx = 0, cy = 0, rad = 0, a0 = 0, a1 = 360; bool ccw = true; bool haveCenter = false; double? ex = null;
            void FinishPoly()
            {
                int n = pvx.Count;
                for (int i = 0; i < n; i++)
                {
                    double b = pbu[i]; int j = i + 1;
                    if (b == 0 || (j >= n && !pclosed)) continue;
                    if (j >= n) j = 0;
                    double dx = pvx[j] - pvx[i], dy = pvy[j] - pvy[i], d = Math.Sqrt(dx * dx + dy * dy); if (d < 1e-12) continue;
                    double mx = (pvx[i] + pvx[j]) / 2, my = (pvy[i] + pvy[j]) / 2, off = d * (1 - b * b) / (4 * b);
                    double ccx = mx + (-dy / d) * off, ccy = my + (dx / d) * off, r = d * (1 + b * b) / (4 * Math.Abs(b));
                    double s0 = Math.Atan2(pvy[i] - ccy, pvx[i] - ccx) * 180 / Math.PI, s1 = Math.Atan2(pvy[j] - ccy, pvx[j] - ccx) * 180 / Math.PI;
                    double lo = b > 0 ? s0 : s1, hi = b > 0 ? s1 : s0; // a clockwise arc covers the counter-clockwise range from its end to its start
                    while (lo < 0) lo += 360; while (hi < lo) hi += 360;
                    for (int q = 0; q <= 720; q += 90) if (q > lo && q < hi) { double rr = q * Math.PI / 180; xs.Add(ccx + r * Math.Cos(rr)); ys.Add(ccy + r * Math.Sin(rr)); }
                }
                pvx.Clear(); pvy.Clear(); pbu.Clear();
            }
            void AddArc()
            {
                if (!haveCenter) return;
                double s0 = ccw ? a0 : a1, s1 = ccw ? a1 : a0; // a clockwise arc covers the same angles as the counter-clockwise one from its end to its start
                while (s1 < s0) s1 += 360;
                if (s1 - s0 >= 359.999) { s1 = s0 + 360; }
                void P(double deg) { double r = deg * Math.PI / 180; xs.Add(cx + rad * Math.Cos(r)); ys.Add(cy + rad * Math.Sin(r)); }
                P(a0); P(a1);
                for (int q = 0; q < 720; q += 90) if (q > s0 && q < s1) { double r = q * Math.PI / 180; xs.Add(cx + rad * Math.Cos(r)); ys.Add(cy + rad * Math.Sin(r)); }
                haveCenter = false;
            }
            // block definitions: hatches (raw units, local bbox) and INSERTs, expanded at the end like the text reader does
            var bHatch = new Dictionary<string, List<Hatch>>(StringComparer.OrdinalIgnoreCase);
            var bIns = new Dictionary<string, List<InsRec>>(StringComparer.OrdinalIgnoreCase);
            var bBase = new Dictionary<string, XY>(StringComparer.OrdinalIgnoreCase);
            var topIns = new List<InsRec>();
            string bname = null, curB = null, iname = null; double bx = 0, by = 0, ix = 0, iy = 0, isx = 1, isy = 1, irot = 0; string il = null;
            void Flush()
            {
                if (ent == "HATCH") { FinishPoly(); AddArc(); }
                if (ent == "HATCH" && !(ps && section == "ENTITIES") && (section == "ENTITIES" || (section == "BLOCKS" && curB != null)) && xs.Count > 1 && !(hl != null && hiddenL.Contains(hl)))
                {
                    int[] rgb = null;
                    if (tc >= 0) rgb = new[] { (tc >> 16) & 255, (tc >> 8) & 255, tc & 255 };
                    else
                    {
                        int c = aci; if (c == 256 && hl != null && layerAci.TryGetValue(hl, out var lc)) c = Math.Abs(lc);
                        AciRgb(c, out rgb);
                    }
                    if (rgb != null)
                    {
                        if (section == "ENTITIES") res.Add(new Hatch { MinX = xs.Skip(1).Min() * scale * dimlfac, MaxX = xs.Skip(1).Max() * scale * dimlfac, MinY = ys.Skip(1).Min() * scale * dimlfac, MaxY = ys.Skip(1).Max() * scale * dimlfac, R = rgb[0], G = rgb[1], B = rgb[2] });
                        else { if (!bHatch.TryGetValue(curB, out var bl)) bHatch[curB] = bl = new List<Hatch>(); bl.Add(new Hatch { MinX = xs.Skip(1).Min(), MaxX = xs.Skip(1).Max(), MinY = ys.Skip(1).Min(), MaxY = ys.Skip(1).Max(), R = rgb[0], G = rgb[1], B = rgb[2] }); }
                    }
                }
                if (ent == "BLOCK" && section == "BLOCKS" && bname != null) { curB = bname; bBase[bname] = new XY(bx, by); }
                if (ent == "INSERT" && iname != null && !(il != null && hiddenL.Contains(il)))
                {
                    if (section == "ENTITIES") topIns.Add(new InsRec(iname, ix, iy, isx, isy, irot));
                    else if (section == "BLOCKS" && curB != null) { if (!bIns.TryGetValue(curB, out var il2)) bIns[curB] = il2 = new List<InsRec>(); il2.Add(new InsRec(iname, ix, iy, isx, isy, irot)); }
                }
                if (ent == "BLOCK") bname = null;
                iname = null; il = null; ix = iy = 0; isx = isy = 1; irot = 0; bx = by = 0;
                if (ent == "LAYER" && lname != null && aci != 256) layerAci[lname] = aci;
                ent = null; aci = 256; tc = -1; hl = null; lname = null; xs.Clear(); ys.Clear(); px = null; isPoly = false; seed = false; edgeType = 0; haveCenter = false; ex = null; ps = false; pclosed = false; pvx.Clear(); pvy.Clear(); pbu.Clear();
            }
            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                string code = lines[i].Trim(), val = lines[i + 1].Trim();
                if (code == "9") hdr = val;
                else if (hdr == "$INSUNITS" && code == "70")
                {
                    int u = ToInt(val);
                    scale = u == 1 ? 1.0 / 12 : u == 2 ? 1.0 : u == 5 ? 1.0 / 30.48 : u == 6 ? 1.0 / 0.3048 : u == 14 ? 1.0 / 0.03048 : 1.0 / 304.8;
                    hdr = null;
                }
                else if (hdr == "$DIMLFAC" && code == "40") { double.TryParse(val, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out dimlfac); dimlfac = Math.Abs(dimlfac); if (dimlfac == 0) dimlfac = 1; /* negative = viewport scale in paper space, not a geometry factor */ hdr = null; }
                else if (code == "0") { Flush(); if (val == "ENDSEC") section = null; ent = val; }
                else if (ent == "SECTION" && code == "2") { section = val; ent = null; }
                else if (ent == "LAYER") { if (code == "2") lname = val; else if (code == "62") aci = ToInt(val); }
                else if (ent == "BLOCK") { if (code == "2") bname = val; else if (code == "10") bx = ToD(val); else if (code == "20") by = ToD(val); }
                else if (ent == "INSERT")
                {
                    if (code == "2") iname = val; else if (code == "8") il = val;
                    else if (code == "10") ix = ToD(val); else if (code == "20") iy = ToD(val);
                    else if (code == "41") isx = ToD(val); else if (code == "42") isy = ToD(val);
                    else if (code == "50") irot = ToD(val) * Math.PI / 180.0;
                }
                else if (ent == "HATCH")
                {
                    if (code == "8") hl = val;
                    else if (code == "62") aci = ToInt(val);
                    else if (code == "420") tc = ToInt(val);
                    else if (code == "67") ps = ToInt(val) == 1;
                    else if (code == "92") { FinishPoly(); AddArc(); isPoly = (ToInt(val) & 2) != 0; edgeType = 0; pclosed = false; }
                    else if (code == "97" || code == "98") { FinishPoly(); AddArc(); edgeType = 0; isPoly = false; if (code == "98") seed = true; } // end of the boundary paths: the seed point(s) that follow are not vertices
                    else if (code == "42" && isPoly) { if (pbu.Count > 0) pbu[pbu.Count - 1] = ToD(val); }
                    else if (code == "73" && isPoly) pclosed = val != "0";
                    else if (code == "72" && !isPoly) { AddArc(); edgeType = ToInt(val); }
                    else if (code == "10") px = ToD(val);
                    else if (code == "20" && px.HasValue)
                    {
                        double vx = px.Value, vy = ToD(val); px = null;
                        if (seed) continue; // seed point of the hatch, not part of the boundary
                        if (!isPoly && edgeType == 2) { cx = vx; cy = vy; haveCenter = true; } // arc centre: the extents come from radius and angles
                        else { xs.Add(vx); ys.Add(vy); if (isPoly) { pvx.Add(vx); pvy.Add(vy); pbu.Add(0); } }
                    }
                    else if (code == "11") ex = ToD(val);
                    else if (code == "21" && ex.HasValue) { if (!isPoly && edgeType == 1) { xs.Add(ex.Value); ys.Add(ToD(val)); } ex = null; }
                    else if (code == "40" && !isPoly && edgeType == 2) rad = ToD(val);
                    else if (code == "50" && !isPoly && edgeType == 2) a0 = ToD(val);
                    else if (code == "51" && !isPoly && edgeType == 2) a1 = ToD(val);
                    else if (code == "73" && !isPoly && edgeType == 2) { ccw = val != "0"; AddArc(); }
                }
            }
            Flush();
            // expand block hatches: bbox of the four transformed corners (exact for 0/90/180/270 degree rotations, an over-estimate otherwise, which then simply does not match)
            double kk = scale * dimlfac;
            void Emit(string name, double ox, double oy, double sX, double sY, double rA, int depth)
            {
                if (depth > 4 || !bBase.TryGetValue(name, out var bb)) return;
                double c = Math.Cos(rA), sn = Math.Sin(rA);
                PtD T(double px0, double py0) { double lx = (px0 - bb.x) * sX, ly = (py0 - bb.y) * sY; return new PtD(ox + lx * c - ly * sn, oy + lx * sn + ly * c); }
                if (bHatch.TryGetValue(name, out var hl2))
                    foreach (var h in hl2)
                    {
                        var pts = new[] { T(h.MinX, h.MinY), T(h.MaxX, h.MinY), T(h.MaxX, h.MaxY), T(h.MinX, h.MaxY) };
                        res.Add(new Hatch { MinX = pts.Min(q => q.X) * kk, MaxX = pts.Max(q => q.X) * kk, MinY = pts.Min(q => q.Y) * kk, MaxY = pts.Max(q => q.Y) * kk, R = h.R, G = h.G, B = h.B });
                    }
                if (bIns.TryGetValue(name, out var inner))
                    foreach (var ins in inner)
                    {
                        double lx = (ins.x - bb.x) * sX, ly = (ins.y - bb.y) * sY;
                        Emit(ins.name, ox + lx * c - ly * sn, oy + lx * sn + ly * c, sX * ins.sx, sY * ins.sy, rA + ins.rot, depth + 1);
                    }
            }
            foreach (var ins in topIns) Emit(ins.name, ins.x, ins.y, ins.sx, ins.sy, ins.rot, 1);
            return res;
        }
        /// <summary>DXF text to plain text: MTEXT inline codes (fonts, colours, heights, stacking, line breaks) removed, %% symbols (degree, plus-minus, diameter) resolved.</summary>
        public static string CleanText(string t, bool mtext)
        {
            if (mtext)
            {
                t = t.Replace("\\\\", "\u0001").Replace("\\{", "\u0002").Replace("\\}", "\u0003"); // protect escaped backslash and braces first
                t = System.Text.RegularExpressions.Regex.Replace(t, @"\\S([^;]*?)[/#^]([^;]*?);", "$1/$2");
                t = System.Text.RegularExpressions.Regex.Replace(t, @"\\[fFcCtTqQwWaAhHp][^;]*;", "");
                t = t.Replace("\\P", "\n").Replace("\\~", " ");
                t = System.Text.RegularExpressions.Regex.Replace(t, @"\\[LlOoKk]", "");
                t = t.Replace("{", "").Replace("}", "").Replace("\u0001", "\\").Replace("\u0002", "{").Replace("\u0003", "}");
            }
            t = System.Text.RegularExpressions.Regex.Replace(t, @"\\U\+([0-9A-Fa-f]{4})", m => ((char)System.Convert.ToInt32(m.Groups[1].Value, 16)).ToString());
            t = System.Text.RegularExpressions.Regex.Replace(t, "%%[uUoO]", "");
            t = System.Text.RegularExpressions.Regex.Replace(t, "%%[dD]", "\u00B0");
            t = System.Text.RegularExpressions.Regex.Replace(t, "%%[pP]", "\u00B1");
            t = System.Text.RegularExpressions.Regex.Replace(t, "%%[cC]", "\u00D8");
            t = System.Text.RegularExpressions.Regex.Replace(t, "%%(\\d{3})", m => ((char)ToInt(m.Groups[1].Value)).ToString());
            return t.Trim();
        }

        /// <summary>Names of layers that are off (negative colour) or frozen (flag 1) in the LAYER table; empty when Options.VisibleLayersOnly is false.</summary>
        public static HashSet<string> HiddenLayers(string[] lines)
        {
            var hidden = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (!HideHiddenLayers) return hidden;
            string ent = null, name = null; int col = 7, fl = 0;
            void F() { if (ent == "LAYER" && name != null && (col < 0 || (fl & 1) != 0)) hidden.Add(name); ent = null; name = null; col = 7; fl = 0; }
            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                string code = lines[i].Trim(), val = lines[i + 1].Trim();
                if (code == "0") { F(); ent = val; }
                else if (ent == "LAYER") { if (code == "2") name = val; else if (code == "62") int.TryParse(val, out col); else if (code == "70") int.TryParse(val, out fl); }
            }
            F();
            return hidden;
        }

        class BlockDef { public double BaseX, BaseY; public List<Item> Texts = new List<Item>(); public List<Ins> Inserts = new List<Ins>(); }
        struct Ins { public string Name; public double X, Y, SX, SY, Rot; }
        public static int SkippedInBlocks;

        /// <summary>TEXT/MTEXT of the ENTITIES section plus the text of every INSERTed block (translate/scale/rotate resolved, nesting up to 4); coordinates in feet, DXF header $INSUNITS and $DIMLFAC applied.</summary>
        public static List<Item> Read(string path)
        {
            var lines = ReadDxfLines(path);
            var hiddenL = HiddenLayers(lines);
            var inv = System.Globalization.CultureInfo.InvariantCulture;
            double scale = 1.0 / 304.8, dimlfac = 1.0;
            var blocks = new Dictionary<string, BlockDef>(StringComparer.OrdinalIgnoreCase);
            var top = new BlockDef();
            string section = null, ent = null, hdr = null, bname = null;
            BlockDef cur = null;
            double x = 0, y = 0, hgt = 0, rot = 0, sx = 1, sy = 1, bx = 0, by = 0; string text = null, iname = null, elayer = null, mchunks = ""; bool mlLoc = false, mlEnd = false, ps = false; int th = 0, tv = 0, att = 0; double ax = 0, ay = 0, dirx = 0, diry = 0; bool hasAl = false;
            SkippedInBlocks = 0;
            void Flush()
            {
                var target = section == "BLOCKS" ? cur : (section == "ENTITIES" ? top : null);
                if (elayer != null && hiddenL.Contains(elayer)) target = null; // entity on an off/frozen layer
                if (ps && section == "ENTITIES") target = null; // paper space (group 67 = 1): the import brings in model space only
                if (target != null)
                {
                    if ((ent == "TEXT" || ent == "MTEXT" || ent == "ATTRIB") && !string.IsNullOrWhiteSpace(text))
                    {
                        double px0 = x, py0 = y, rdeg = rot; int hh = 0, vv = 0;
                        if (ent == "MTEXT")
                        {
                            if (att >= 1 && att <= 9) { hh = (att - 1) % 3; vv = 2 - (att - 1) / 3; }   // 1..9 = TL TC TR ML MC MR BL BC BR
                            else vv = 2;
                            if (rdeg == 0 && (dirx != 0 || diry != 0)) rdeg = Math.Atan2(diry, dirx) * 180.0 / Math.PI; // direction vector instead of an angle
                        }
                        else
                        {
                            if ((th != 0 || tv != 0) && th != 3 && th != 5 && hasAl) { px0 = ax; py0 = ay; } // justified text is anchored at the alignment point (11/21); aligned/fit keep the first point
                            hh = (th == 1 || th == 4) ? 1 : th == 2 ? 2 : 0;
                            vv = th == 4 ? 1 : tv == 3 ? 2 : tv == 2 ? 1 : 0;
                        }
                        target.Texts.Add(new Item { X = px0, Y = py0, Height = hgt, Rotation = rdeg * Math.PI / 180.0, Text = CleanText(text, ent == "MTEXT"), H = hh, V = vv });
                    }
                    else if (ent == "MULTILEADER" && !string.IsNullOrWhiteSpace(text))
                        target.Texts.Add(new Item { X = x, Y = y, Height = hgt, Rotation = rot, Text = CleanText(text, true) });
                    else if (ent == "INSERT" && iname != null)
                        target.Inserts.Add(new Ins { Name = iname, X = x, Y = y, SX = sx, SY = sy, Rot = rot * Math.PI / 180.0 });
                    else if (ent == "DIMENSION" && iname != null)
                        target.Inserts.Add(new Ins { Name = iname, X = 0, Y = 0, SX = 1, SY = 1, Rot = 0 }); // the dimension's anonymous block is drawn in world coordinates
                }
                if (ent == "BLOCK" && section == "BLOCKS" && bname != null) { cur = new BlockDef { BaseX = bx, BaseY = by }; blocks[bname] = cur; }
                ent = null; text = null; mchunks = ""; iname = null; elayer = null; x = y = hgt = rot = bx = by = 0; sx = sy = 1; mlLoc = false; mlEnd = false; ps = false; th = tv = att = 0; ax = ay = dirx = diry = 0; hasAl = false;
            }
            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                string code = lines[i].Trim(), val = lines[i + 1].Trim();
                if (code == "9") hdr = val;
                else if (hdr == "$INSUNITS" && code == "70")
                {
                    int u = ToInt(val);
                    scale = u == 1 ? 1.0 / 12 : u == 2 ? 1.0 : u == 5 ? 1.0 / 30.48 : u == 6 ? 1.0 / 0.3048 : u == 14 ? 1.0 / 0.03048 : 1.0 / 304.8;
                    hdr = null;
                }
                else if (hdr == "$DIMLFAC" && code == "40") { double.TryParse(val, System.Globalization.NumberStyles.Float, inv, out dimlfac); dimlfac = Math.Abs(dimlfac); if (dimlfac == 0) dimlfac = 1; /* negative = viewport scale in paper space, not a geometry factor */ hdr = null; }
                else if (code == "0")
                {
                    Flush();
                    if (val == "SECTION") ent = "SECTION";
                    else if (val == "ENDSEC") { section = null; cur = null; }
                    else ent = val;
                    if (ent == "BLOCK") bname = null;
                }
                else if (ent == "SECTION" && code == "2") { section = val; ent = null; }
                else if (ent == "BLOCK" && code == "2") bname = val;
                else if (ent == "BLOCK" && code == "10") bx = ToD(val);
                else if (ent == "BLOCK" && code == "20") by = ToD(val);
                else if (code == "8" && (ent == "TEXT" || ent == "MTEXT" || ent == "ATTRIB" || ent == "INSERT" || ent == "DIMENSION" || ent == "MULTILEADER")) elayer = val;
                else if (ent == "DIMENSION" && code == "2") iname = val;
                else if (ent == "MULTILEADER")
                {
                    // text content, location (12/22), character height (41) and rotation in radians (42) of the first context data
                    if (code == "301") mlEnd = true; // end of the context data; later 41/42 belong to the style block
                    if (mlEnd) { }
                    else if (code == "304" && text == null && !val.StartsWith("LEADER_LINE")) text = lines[i + 1];
                    else if (code == "12" && !mlLoc) x = ToD(val);
                    else if (code == "22" && !mlLoc) { y = ToD(val); mlLoc = true; }
                    else if (code == "41" && hgt == 0) hgt = ToD(val);
                    else if (code == "42" && rot == 0) rot = ToD(val);
                }
                else if (ent == "TEXT" || ent == "MTEXT" || ent == "ATTRIB" || ent == "INSERT")
                {
                    if (code == "67") ps = ToInt(val) == 1;
                    else if (code == "3" && ent == "MTEXT") mchunks += lines[i + 1];                 // long MTEXT: chunks (group 3) before the final group 1
                    else if (code == "1") text = (ent == "MTEXT" ? mchunks : "") + lines[i + 1];
                    else if (code == "72" && (ent == "TEXT" || ent == "ATTRIB")) th = ToInt(val);
                    else if (code == "73" && (ent == "TEXT" || ent == "ATTRIB")) tv = ToInt(val);
                    else if (code == "71" && ent == "MTEXT") att = ToInt(val);
                    else if (code == "11" && ent == "MTEXT") dirx = ToD(val);
                    else if (code == "21" && ent == "MTEXT") diry = ToD(val);
                    else if (code == "11" && (ent == "TEXT" || ent == "ATTRIB")) { ax = ToD(val); hasAl = true; }
                    else if (code == "21" && (ent == "TEXT" || ent == "ATTRIB")) ay = ToD(val);
                    else if (code == "2" && ent == "INSERT") iname = val;
                    else if (code == "10") x = ToD(val);
                    else if (code == "20") y = ToD(val);
                    else if (code == "40") hgt = ToD(val);
                    else if (code == "41" && ent == "INSERT") sx = ToD(val);
                    else if (code == "42" && ent == "INSERT") sy = ToD(val);
                    else if (code == "50") rot = ToD(val);
                }
            }
            Flush();
            var res = new List<Item>();
            double k = scale * dimlfac;
            void Emit(BlockDef def, double ox, double oy, double sX, double sY, double rA, int depth)
            {
                double c = Math.Cos(rA), sn = Math.Sin(rA);
                foreach (var t in def.Texts)
                {
                    double lx = (t.X - def.BaseX) * sX, ly = (t.Y - def.BaseY) * sY;
                    res.Add(new Item { X = (ox + lx * c - ly * sn) * k, Y = (oy + lx * sn + ly * c) * k, Height = t.Height * Math.Abs(sY) * k, Rotation = t.Rotation + rA + ((sX < 0 && sY < 0) ? Math.PI : 0), Text = t.Text, H = t.H, V = t.V }); // both axes negative = a 180 degree turn; a single mirror cannot be reproduced (Revit text cannot be mirrored), position is still exact
                }
                foreach (var ins in def.Inserts)
                {
                    if (depth >= 4 || !blocks.TryGetValue(ins.Name, out var inner)) { SkippedInBlocks++; continue; }
                    double lx = (ins.X - def.BaseX) * sX, ly = (ins.Y - def.BaseY) * sY;
                    Emit(inner, ox + lx * c - ly * sn, oy + lx * sn + ly * c, sX * ins.SX, sY * ins.SY, rA + ins.Rot, depth + 1);
                }
            }
            foreach (var t in top.Texts) res.Add(new Item { X = t.X * k, Y = t.Y * k, Height = t.Height * k, Rotation = t.Rotation, Text = t.Text, H = t.H, V = t.V });
            foreach (var ins in top.Inserts)
            {
                if (!blocks.TryGetValue(ins.Name, out var def)) { SkippedInBlocks++; continue; }
                Emit(def, ins.X, ins.Y, ins.SX, ins.SY, ins.Rot, 1);
            }
            return res;
        }
    }
}
