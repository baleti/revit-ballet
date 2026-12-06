using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using RevitBallet.Core.Dxf;
using Xunit;

namespace RevitBallet.Core.Tests
{
    /// <summary>The DXF readers of the DWG-to-detail-family command, tested without Revit on tiny hand-written DXF files (coordinates in feet: mm / 304.8).</summary>
    public class DxfTextTests
    {
        const double Mm = 1.0 / 304.8;

        // --- tiny DXF builder: header + (optional) tables + blocks + entities
        static string Dxf(string entities, string blocks = "", string layers = "", string header = "", string version = "AC1027")
        {
            var sb = new StringBuilder();
            void P(string c, string v) { sb.Append(c.PadLeft(3)).Append('\n').Append(v).Append('\n'); }
            P("0", "SECTION"); P("2", "HEADER"); P("9", "$ACADVER"); P("1", version); P("9", "$INSUNITS"); P("70", "4"); sb.Append(header); P("0", "ENDSEC");
            P("0", "SECTION"); P("2", "TABLES"); P("0", "TABLE"); P("2", "LAYER"); sb.Append(layers); P("0", "ENDTAB"); P("0", "ENDSEC");
            P("0", "SECTION"); P("2", "BLOCKS"); sb.Append(blocks); P("0", "ENDSEC");
            P("0", "SECTION"); P("2", "ENTITIES"); sb.Append(entities); P("0", "ENDSEC");
            P("0", "EOF");
            return sb.ToString();
        }
        static string G(params object[] kv) { var sb = new StringBuilder(); for (int i = 0; i < kv.Length; i += 2) sb.Append(kv[i].ToString().PadLeft(3)).Append('\n').Append(Convert.ToString(kv[i + 1], System.Globalization.CultureInfo.InvariantCulture)).Append('\n'); return sb.ToString(); }
        static string Text(double x, double y, string s, double h = 5, string extra = "") => G(0, "TEXT", 8, "0", 10, x, 20, y, 40, h, 1, s) + extra;
        static string File_(string dxf) { var p = Path.Combine(Path.GetTempPath(), "dxftest-" + Guid.NewGuid().ToString("N") + ".dxf"); File.WriteAllText(p, dxf, new UTF8Encoding(false)); return p; }
        static T With<T>(string dxf, Func<string, T> f) { var p = File_(dxf); try { return f(p); } finally { File.Delete(p); } }

        [Fact]
        public void TextTopLevelAndBlockInsertTransforms()
        {
            string blocks = G(0, "BLOCK", 2, "LBL", 10, 0, 20, 0) + Text(2, 3, "BLK") + G(0, "ENDBLK");
            string ents = Text(0, 0, "TOP") + G(0, "INSERT", 2, "LBL", 10, 100, 20, 0) + G(0, "INSERT", 2, "LBL", 10, 300, 20, 50, 41, 2, 42, 2, 50, 90);
            var t = With(Dxf(ents, blocks), DxfText.Read).OrderBy(i => i.Text).ThenBy(i => i.X).ToList();
            Assert.Equal(3, t.Count);
            Assert.Equal("TOP", t[2].Text);
            Assert.Equal(102 * Mm, t[0].X, 6); Assert.Equal(3 * Mm, t[0].Y, 6);                 // plain insert: (100+2, 0+3)
            Assert.Equal(294 * Mm, t[1].X, 6); Assert.Equal(54 * Mm, t[1].Y, 6);                // rotated 90, scaled 2: (300-6, 50+4)
            Assert.Equal(10 * Mm, t[1].Height, 6);
            Assert.Equal(Math.PI / 2, t[1].Rotation, 6);
        }

        [Fact]
        public void MirroredInsertKeepsPositionAndDoubleMirrorTurnsText()
        {
            string blocks = G(0, "BLOCK", 2, "L", 10, 0, 20, 0) + Text(2, 3, "M") + G(0, "ENDBLK");
            string ents = G(0, "INSERT", 2, "L", 10, 100, 20, 0, 41, -1) + G(0, "INSERT", 2, "L", 10, 300, 20, 0, 41, -2, 42, -2, 50, 30);
            var t = With(Dxf(ents, blocks), DxfText.Read).OrderBy(i => i.X).ToList();
            Assert.Equal(98 * Mm, t[0].X, 6);
            Assert.Equal(30 * Math.PI / 180 + Math.PI, t[1].Rotation, 6);
        }

        [Fact]
        public void PaperSpaceEntitiesAreSkipped()
        {
            string ents = Text(0, 0, "MODEL") + G(0, "TEXT", 67, 1, 8, "0", 10, 5, 20, 5, 40, 3, 1, "PAPER");
            var t = With(Dxf(ents), DxfText.Read);
            Assert.Single(t); Assert.Equal("MODEL", t[0].Text);
        }

        [Fact]
        public void MtextChunksAreConcatenatedAndAttachmentPointMaps()
        {
            string ents = G(0, "MTEXT", 8, "0", 10, 0, 20, 0, 40, 3, 71, 8, 3, "first chunk ", 1, "last chunk");
            var t = With(Dxf(ents), DxfText.Read).Single();
            Assert.Equal("first chunk last chunk", t.Text);
            Assert.Equal(1, t.H); Assert.Equal(0, t.V);            // attachment 8 = bottom centre
        }

        [Fact]
        public void JustifiedTextUsesTheAlignmentPoint()
        {
            string ents = G(0, "TEXT", 8, "0", 10, 0, 20, 0, 11, 500, 21, 500, 40, 4, 72, 1, 73, 2, 1, "C");
            var t = With(Dxf(ents), DxfText.Read).Single();
            Assert.Equal(500 * Mm, t.X, 6); Assert.Equal(500 * Mm, t.Y, 6); Assert.Equal(1, t.H); Assert.Equal(1, t.V);
        }

        [Fact]
        public void LayersThatAreOffOrFrozenDropTheirTextUnlessAllLayersWanted()
        {
            string layers = G(0, "LAYER", 2, "OFF", 62, -7, 70, 0) + G(0, "LAYER", 2, "FRZ", 62, 7, 70, 1) + G(0, "LAYER", 2, "ON", 62, 7, 70, 0);
            string ents = G(0, "TEXT", 8, "OFF", 10, 0, 20, 0, 40, 3, 1, "a") + G(0, "TEXT", 8, "FRZ", 10, 0, 20, 5, 40, 3, 1, "b") + G(0, "TEXT", 8, "ON", 10, 0, 20, 10, 40, 3, 1, "c");
            try
            {
                DxfText.HideHiddenLayers = true;
                Assert.Equal(new[] { "c" }, With(Dxf(ents, "", layers), DxfText.Read).Select(i => i.Text).ToArray());
                DxfText.HideHiddenLayers = false;
                Assert.Equal(3, With(Dxf(ents, "", layers), DxfText.Read).Count);
            }
            finally { DxfText.HideHiddenLayers = true; }
        }

        [Fact]
        public void DimensionBlockTextIsRecovered()
        {
            string blocks = G(0, "BLOCK", 2, "*D1", 10, 0, 20, 0) + G(0, "MTEXT", 8, "0", 10, 250, 20, -60, 40, 4, 1, "500") + G(0, "ENDBLK");
            string ents = G(0, "DIMENSION", 8, "0", 2, "*D1");
            var t = With(Dxf(ents, blocks), DxfText.Read).Single();
            Assert.Equal("500", t.Text); Assert.Equal(250 * Mm, t.X, 6);
        }

        [Fact]
        public void MultileaderTextUsesTheContextDataOnly()
        {
            string ents = G(0, "MULTILEADER", 8, "0", 300, "CONTEXT_DATA{", 40, 1.0, 41, 5.0, 304, "Note A", 12, 200, 22, 150, 42, 0.0, 301, "}", 41, 8.0, 42, 4.0);
            var t = With(Dxf(ents), DxfText.Read).Single();
            Assert.Equal("Note A", t.Text); Assert.Equal(200 * Mm, t.X, 6); Assert.Equal(5 * Mm, t.Height, 6); Assert.Equal(0, t.Rotation, 6);
        }

        [Theory]
        [InlineData("%%d", "\u00B0")]
        [InlineData("45%%d %%p0.5 %%c20", "45\u00B0 \u00B10.5 \u00D820")]
        [InlineData("Caf\\U+00E9", "Caf\u00E9")]
        [InlineData("%%065", "A")]
        public void CleanTextSymbols(string raw, string expected) => Assert.Equal(expected, DxfText.CleanText(raw, false));

        [Theory]
        [InlineData("{\\fArial|b1;Bold\\fCalibri;} and \\H2x;big\\Pline2", "Bold and big\nline2")]
        [InlineData("a\\\\Pb", "a\\Pb")]                       // an escaped backslash followed by P is not a line break
        [InlineData("\\pxqc;text", "text")]
        [InlineData("\\S1/2;", "1/2")]
        [InlineData("x\\~y", "x y")]
        public void CleanMtext(string raw, string expected) => Assert.Equal(expected, DxfText.CleanText(raw, true));

        [Fact]
        public void AciPaletteIsAutoCadsNotTheCorruptTable()
        {
            int[] rgb;
            Assert.True(DxfText.AciRgb(1, out rgb)); Assert.Equal(new[] { 255, 0, 0 }, rgb);
            Assert.True(DxfText.AciRgb(7, out rgb)); Assert.Equal(new[] { 0, 0, 0 }, rgb);
            Assert.True(DxfText.AciRgb(177, out rgb)); Assert.Equal(new[] { 0x26, 0x26, 0x4C }, rgb);   // was 0x26267E in the corrupt table
            Assert.True(DxfText.AciRgb(250, out rgb)); Assert.Equal(new[] { 0x33, 0x33, 0x33 }, rgb);
            Assert.True(DxfText.AciRgb(254, out rgb)); Assert.Equal(new[] { 0xBE, 0xBE, 0xBE }, rgb);
            Assert.False(DxfText.AciRgb(0, out rgb)); Assert.False(DxfText.AciRgb(256, out rgb));
            // every 10-249 entry follows the hue/value/saturation pattern: value steps 100/65/50/30/15 %, odd entries half saturated
            for (int i = 10; i < 250; i++) { DxfText.AciRgb(i, out rgb); Assert.InRange(rgb.Max(), 0x26, 0xFF); }
        }

        // --- hatch boundaries -> bounding boxes
        static string Hatch(int aci, string pathData) => G(0, "HATCH", 8, "0", 62, aci, 10, 0, 20, 0, 30, 0, 2, "SOLID", 70, 1, 71, 0, 91, 1) + pathData + G(97, 0, 75, 1, 76, 1, 98, 1, 10, 0, 20, 0);

        [Fact]
        public void HatchPolylineBoundaryBbox()
        {
            string path = G(92, 3, 72, 0, 73, 1, 93, 4, 10, 200, 20, 0, 10, 300, 20, 0, 10, 300, 20, 100, 10, 200, 20, 100);
            var h = With(Dxf(Hatch(1, path)), DxfText.ReadHatches).Single();
            Assert.Equal(200 * Mm, h.MinX, 6); Assert.Equal(300 * Mm, h.MaxX, 6); Assert.Equal(100 * Mm, h.MaxY, 6); Assert.Equal(255, h.R);
        }

        [Fact]
        public void HatchCircleAsBulgePolylineHasTheCircleExtents()
        {
            string path = G(92, 7, 72, 1, 73, 1, 93, 2, 10, 200, 20, 50, 42, 1, 10, 300, 20, 50, 42, 1);
            var h = With(Dxf(Hatch(5, path)), DxfText.ReadHatches).Single();
            Assert.Equal(200 * Mm, h.MinX, 4); Assert.Equal(300 * Mm, h.MaxX, 4); Assert.Equal(0 * Mm, h.MinY, 4); Assert.Equal(100 * Mm, h.MaxY, 4);
        }

        [Fact]
        public void HatchEdgePathEndingInAnArcIgnoresTheSeedPoint()
        {
            // rounded corner: lines + one arc; the seed point (10/20 after group 98) must not be read as an arc centre
            string path = G(92, 1, 93, 3, 72, 1, 10, 0, 20, 0, 11, 80, 21, 0, 72, 2, 10, 80, 20, 10, 40, 10, 50, 270, 51, 360, 73, 1, 72, 1, 10, 90, 20, 10, 11, 90, 21, 40);
            var h = With(Dxf(G(0, "HATCH", 8, "0", 62, 3, 10, 0, 20, 0, 30, 0, 2, "SOLID", 70, 1, 71, 0, 91, 1) + path + G(97, 0, 75, 1, 76, 1, 98, 1, 10, 500, 20, 500)), DxfText.ReadHatches).Single();
            Assert.Equal(0 * Mm, h.MinX, 4); Assert.Equal(90 * Mm, h.MaxX, 4); Assert.Equal(40 * Mm, h.MaxY, 4);   // the seed at (500,500) would have grown this
        }

        [Fact]
        public void HatchInsideAnInsertedBlockIsExpanded()
        {
            string blocks = G(0, "BLOCK", 2, "HB", 10, 0, 20, 0) + Hatch(3, G(92, 3, 72, 0, 73, 1, 93, 4, 10, 0, 20, 0, 10, 100, 20, 0, 10, 100, 20, 40, 10, 0, 20, 40)) + G(0, "ENDBLK");
            string ents = G(0, "INSERT", 2, "HB", 10, 1000, 20, 0) + G(0, "INSERT", 2, "HB", 10, 1500, 20, 0, 41, 2, 42, 2, 50, 90);
            var hs = With(Dxf(ents, blocks), DxfText.ReadHatches).OrderBy(h => h.MinX).ToList();
            Assert.Equal(2, hs.Count);
            Assert.Equal(1000 * Mm, hs[0].MinX, 4); Assert.Equal(1100 * Mm, hs[0].MaxX, 4);
            Assert.Equal(1420 * Mm, hs[1].MinX, 4); Assert.Equal(1500 * Mm, hs[1].MaxX, 4); Assert.Equal(200 * Mm, hs[1].MaxY, 4);   // 90 deg + scale 2: x in [1500-80, 1500], y in [0, 200]
        }

        // --- per-entity overrides
        [Fact]
        public void OverrideSegmentsCarryColourLinetypeAndWeight()
        {
            string ents = G(0, "LINE", 8, "WALL", 62, 1, 10, 0, 20, 10, 11, 100, 21, 10) + G(0, "LINE", 8, "WALL", 6, "DASHED", 10, 0, 20, 30, 11, 100, 21, 30) + G(0, "LINE", 8, "WALL", 370, 0, 10, 0, 20, 40, 11, 100, 21, 40)
                + G(0, "LINE", 8, "WALL", 10, 0, 20, 99, 11, 100, 21, 99);   // by layer: no segment
            var s = With(Dxf(ents), DxfText.ReadColoredSegments);
            Assert.Equal(3, s.Count);
            Assert.True(s[0].HasColor); Assert.Equal(255, s[0].R);
            Assert.Equal("DASHED", s[1].Linetype);
            Assert.Equal(0, s[2].Lineweight);          // an explicit 0.00 mm is a real override
            Assert.Equal(-1, s[0].Lineweight);
        }

        [Fact]
        public void OverrideInsideABlockIsTransformed()
        {
            string blocks = G(0, "BLOCK", 2, "OV", 10, 0, 20, 0) + G(0, "LINE", 8, "BL", 62, 1, 10, 0, 20, 10, 11, 100, 21, 10) + G(0, "ENDBLK");
            string ents = G(0, "INSERT", 2, "OV", 10, 0, 20, 200) + G(0, "INSERT", 2, "OV", 10, 300, 20, 200, 41, 2, 42, 2, 50, 90);
            var s = With(Dxf(ents, blocks), DxfText.ReadColoredSegments);
            Assert.Equal(2, s.Count);
            Assert.Equal(210 * Mm, s[0].Y0, 6);
            Assert.Equal(280 * Mm, s[1].X0, 6); Assert.Equal(200 * Mm, s[1].Y0, 6); Assert.Equal(280 * Mm, s[1].X1, 6); Assert.Equal(400 * Mm, s[1].Y1, 6);   // (0,10)->(100,10) rotated 90, x2 about (300,200)
        }


        [Fact]
        public void EllipseOverrideSegments()
        {
            // full ellipse, centre (100,50), major axis (40,0), ratio 0.5: matched by the major-axis end points
            string full = G(0, "ELLIPSE", 8, "W", 62, 3, 10, 100, 20, 50, 11, 40, 21, 0, 40, 0.5, 41, 0, 42, 6.283185307179586);
            // quarter ellipse (parameters 0..pi/2): from (140,50) to (100, 50 + 20)
            string part = G(0, "ELLIPSE", 8, "W", 62, 5, 10, 100, 20, 50, 11, 40, 21, 0, 40, 0.5, 41, 0, 42, 1.5707963267948966);
            var s = With(Dxf(full + part), DxfText.ReadColoredSegments);
            Assert.Equal(2, s.Count);
            Assert.Equal(140 * Mm, s[0].X0, 6); Assert.Equal(60 * Mm, s[0].X1, 6); Assert.Equal(50 * Mm, s[0].Y0, 6);
            Assert.True(MatchRulesOk(s[0], 140 * Mm, 50 * Mm, 60 * Mm, 50 * Mm));
            Assert.Equal(140 * Mm, s[1].X0, 6); Assert.Equal(100 * Mm, s[1].X1, 6); Assert.Equal(70 * Mm, s[1].Y1, 6);
        }
        static bool MatchRulesOk(DxfText.Seg sg, double ax, double ay, double bx, double by) => RevitBallet.Core.Dxf.MatchRules.SegmentMatchesEnds(sg, ax, ay, bx, by);

        // --- encoding, DIMLFAC and robustness
        [Fact]
        public void PreR2007DxfIsReadAsLatin1()
        {
            var bytes = new List<byte>(Encoding.ASCII.GetBytes(Dxf(Text(0, 0, "CAF!"), version: "AC1015")));
            string s = Encoding.ASCII.GetString(bytes.ToArray()); int k = s.IndexOf("CAF!", StringComparison.Ordinal);
            var raw = bytes.ToArray(); raw[k + 3] = 0xE9;           // 8-bit e-acute
            var p = Path.Combine(Path.GetTempPath(), "dxfenc-" + Guid.NewGuid().ToString("N") + ".dxf"); File.WriteAllBytes(p, raw);
            try { Assert.Equal("CAF\u00E9", DxfText.Read(p).Single().Text); } finally { File.Delete(p); }
        }

        [Fact]
        public void DimlfacScalesTextAndNegativeUsesTheAbsoluteValue()
        {
            string pos = G(9, "$DIMLFAC", 40, 2.0), neg = G(9, "$DIMLFAC", 40, -2.0);
            Assert.Equal(40 * Mm, With(Dxf(Text(0, 20, "T"), header: pos), DxfText.Read).Single().Y, 6);
            Assert.Equal(40 * Mm, With(Dxf(Text(0, 20, "T"), header: neg), DxfText.Read).Single().Y, 6);
        }

        [Fact]
        public void GarbageAndTruncatedFilesNeverThrow()
        {
            var rnd = new Random(7);
            string good = Dxf(Text(1, 2, "A") + G(0, "MTEXT", 10, 0, 20, 0, 40, 3, 71, 5, 1, "x\\Py") + G(0, "INSERT", 2, "LBL", 10, 1, 20, 1) + Hatch(2, G(92, 3, 72, 0, 73, 1, 93, 3, 10, 0, 20, 0, 10, 5, 20, 0, 10, 5, 20, 5))
                + G(0, "LINE", 8, "W", 62, 3, 10, 0, 20, 0, 11, 1, 21, 1), G(0, "BLOCK", 2, "LBL", 10, 0, 20, 0) + Text(1, 1, "B") + G(0, "ENDBLK"));
            var variants = new List<string> { "", "0\nEOF\n", "abc", "  0\nSECTION\n  2\nENTITIES\n  0\nTEXT\n 10\nnotanumber\n 20\n1.#INF\n  1\nx\n" };
            for (int i = 0; i < 300; i++)
            {
                var sb = new StringBuilder(good);
                switch (rnd.Next(4))
                {
                    case 0: sb.Length = rnd.Next(sb.Length); break;                                            // truncate
                    case 1: for (int m = 0; m < 5; m++) sb[rnd.Next(sb.Length)] = (char)rnd.Next(32, 127); break; // flip characters
                    case 2: { int a = rnd.Next(sb.Length), n = rnd.Next(1, 40); sb.Remove(a, Math.Min(n, sb.Length - a)); break; } // delete a chunk
                    default: { var lines = good.Split('\n').ToList(); lines.RemoveAt(rnd.Next(lines.Count)); sb.Clear(); sb.Append(string.Join("\n", lines)); break; } // odd line count shifts the pairs
                }
                variants.Add(sb.ToString());
            }
            foreach (var v in variants)
            {
                var p = File_(v);
                try
                {
                    var ex = Record.Exception(() => { DxfText.Read(p); DxfText.ReadHatches(p); DxfText.ReadColoredSegments(p); });
                    Assert.True(ex == null, "reader threw " + ex?.GetType().Name + ": " + ex?.Message + " on:\n" + v.Substring(0, Math.Min(200, v.Length)));
                }
                finally { File.Delete(p); }
            }
        }
    }

    /// <summary>Randomised block/insert transforms against an independently written expectation (translate, base point, scale incl. negative, rotation, nesting).</summary>
    public class DxfTransformPropertyTests
    {
        const double Mm = 1.0 / 304.8;
        static string G(params object[] kv) { var sb = new StringBuilder(); for (int i = 0; i < kv.Length; i += 2) sb.Append(kv[i].ToString().PadLeft(3)).Append('\n').Append(Convert.ToString(kv[i + 1], System.Globalization.CultureInfo.InvariantCulture)).Append('\n'); return sb.ToString(); }
        static string Wrap(string ents, string blocks)
            => G(0, "SECTION", 2, "HEADER", 9, "$ACADVER", 1, "AC1027", 9, "$INSUNITS", 70, 4, 0, "ENDSEC", 0, "SECTION", 2, "BLOCKS") + blocks + G(0, "ENDSEC", 0, "SECTION", 2, "ENTITIES") + ents + G(0, "ENDSEC", 0, "EOF");

        // expected transform of a point p (block units) by an insert (ox,oy, sx,sy, rot degrees) of a block with base b
        static (double x, double y) Tf(double px, double py, double bx, double by, double ox, double oy, double sx, double sy, double rotDeg)
        {
            double lx = (px - bx) * sx, ly = (py - by) * sy, r = rotDeg * Math.PI / 180, c = Math.Cos(r), s = Math.Sin(r);
            return (ox + lx * c - ly * s, oy + lx * s + ly * c);
        }

        [Fact]
        public void RandomInsertsOfTextBlocks()
        {
            var rnd = new Random(2026);
            double[] rots = { 0, 30, 45, 90, 180, 270, 12.5 }, scales = { 0.5, 1, 2, -1, -2 };
            for (int iter = 0; iter < 60; iter++)
            {
                double bx = rnd.Next(-20, 20), by = rnd.Next(-20, 20);
                var pts = Enumerable.Range(0, rnd.Next(1, 4)).Select(_ => (x: (double)rnd.Next(-50, 50), y: (double)rnd.Next(-50, 50))).ToList();
                var blocks = G(0, "BLOCK", 2, "B", 10, bx, 20, by);
                for (int k = 0; k < pts.Count; k++) blocks += G(0, "TEXT", 8, "0", 10, pts[k].x, 20, pts[k].y, 40, 4, 1, "t" + k);
                blocks += G(0, "ENDBLK");
                var ents = ""; var inserts = new List<(double ox, double oy, double sx, double sy, double rot)>();
                for (int n = rnd.Next(1, 4); n > 0; n--)
                {
                    var ins = (ox: (double)rnd.Next(-500, 500), oy: (double)rnd.Next(-500, 500), sx: scales[rnd.Next(scales.Length)], sy: 0.0, rot: rots[rnd.Next(rots.Length)]);
                    ins.sy = rnd.Next(2) == 0 ? ins.sx : scales[rnd.Next(scales.Length)];
                    inserts.Add(ins);
                    ents += G(0, "INSERT", 2, "B", 10, ins.ox, 20, ins.oy, 41, ins.sx, 42, ins.sy, 50, ins.rot);
                }
                var path = Path.Combine(Path.GetTempPath(), "dxfprop-" + Guid.NewGuid().ToString("N") + ".dxf"); File.WriteAllText(path, Wrap(ents, blocks), new UTF8Encoding(false));
                try
                {
                    var got = DxfText.Read(path);
                    Assert.Equal(pts.Count * inserts.Count, got.Count);
                    foreach (var ins in inserts)
                        for (int k = 0; k < pts.Count; k++)
                        {
                            var e = Tf(pts[k].x, pts[k].y, bx, by, ins.ox, ins.oy, ins.sx, ins.sy, ins.rot);
                            Assert.Contains(got, t => t.Text == "t" + k && Math.Abs(t.X - e.x * Mm) < 1e-9 && Math.Abs(t.Y - e.y * Mm) < 1e-9 && Math.Abs(t.Height - 4 * Math.Abs(ins.sy) * Mm) < 1e-9);
                        }
                }
                finally { File.Delete(path); }
            }
        }

        [Fact]
        public void RandomNestedInserts()
        {
            var rnd = new Random(11);
            for (int iter = 0; iter < 40; iter++)
            {
                double ix = rnd.Next(-30, 30), iy = rnd.Next(-30, 30), px = rnd.Next(-20, 20), py = rnd.Next(-20, 20);
                double s1 = new[] { 1.0, 2.0, 0.5 }[rnd.Next(3)], r1 = new[] { 0.0, 90, 180, 33 }[rnd.Next(4)];
                double s2 = new[] { 1.0, 2.0, -1 }[rnd.Next(3)], r2 = new[] { 0.0, 90, 270, 45 }[rnd.Next(4)];
                double o1x = rnd.Next(-100, 100), o1y = rnd.Next(-100, 100), o2x = rnd.Next(-500, 500), o2y = rnd.Next(-500, 500);
                var blocks = G(0, "BLOCK", 2, "INNER", 10, 0, 20, 0) + G(0, "TEXT", 8, "0", 10, px, 20, py, 40, 3, 1, "n") + G(0, "ENDBLK")
                           + G(0, "BLOCK", 2, "OUTER", 10, 0, 20, 0) + G(0, "INSERT", 2, "INNER", 10, o1x, 20, o1y, 41, s1, 42, s1, 50, r1) + G(0, "ENDBLK");
                var ents = G(0, "INSERT", 2, "OUTER", 10, o2x, 20, o2y, 41, s2, 42, s2, 50, r2);
                var path = Path.Combine(Path.GetTempPath(), "dxfnest-" + Guid.NewGuid().ToString("N") + ".dxf"); File.WriteAllText(path, Wrap(ents, blocks), new UTF8Encoding(false));
                try
                {
                    var t = DxfText.Read(path).Single();
                    var inner = Tf(px, py, 0, 0, o1x, o1y, s1, s1, r1);           // inside OUTER
                    var e = Tf(inner.x, inner.y, 0, 0, o2x, o2y, s2, s2, r2);      // in the drawing
                    Assert.Equal(e.x * Mm, t.X, 9); Assert.Equal(e.y * Mm, t.Y, 9); Assert.Equal(3 * Math.Abs(s1 * s2) * Mm, t.Height, 9);
                }
                finally { File.Delete(path); }
            }
        }
    }

    /// <summary>Randomised insert transforms for override segments (any rotation, scale, mirror) and hatch bounding boxes (90 degree steps), against an independent expectation.</summary>
    public class DxfSegmentHatchPropertyTests
    {
        const double Mm = 1.0 / 304.8;
        static string G(params object[] kv) { var sb = new StringBuilder(); for (int i = 0; i < kv.Length; i += 2) sb.Append(kv[i].ToString().PadLeft(3)).Append('\n').Append(Convert.ToString(kv[i + 1], System.Globalization.CultureInfo.InvariantCulture)).Append('\n'); return sb.ToString(); }
        static string Wrap(string ents, string blocks)
            => G(0, "SECTION", 2, "HEADER", 9, "$ACADVER", 1, "AC1027", 9, "$INSUNITS", 70, 4, 0, "ENDSEC", 0, "SECTION", 2, "BLOCKS") + blocks + G(0, "ENDSEC", 0, "SECTION", 2, "ENTITIES") + ents + G(0, "ENDSEC", 0, "EOF");
        static (double x, double y) Tf(double px, double py, double bx, double by, double ox, double oy, double sx, double sy, double rotDeg)
        { double lx = (px - bx) * sx, ly = (py - by) * sy, r = rotDeg * Math.PI / 180, c = Math.Cos(r), s = Math.Sin(r); return (ox + lx * c - ly * s, oy + lx * s + ly * c); }
        static string WriteTmp(string text) { var p = Path.Combine(Path.GetTempPath(), "dxfprop2-" + Guid.NewGuid().ToString("N") + ".dxf"); File.WriteAllText(p, text, new UTF8Encoding(false)); return p; }

        [Fact]
        public void RandomLineOverridesInsideBlocks()
        {
            var rnd = new Random(77);
            double[] rots = { 0, 30, 45, 90, 180, 270, 12.5 }, scales = { 0.5, 1, 2, -1, -2 };
            for (int iter = 0; iter < 60; iter++)
            {
                double bx = rnd.Next(-20, 20), by = rnd.Next(-20, 20), x0 = rnd.Next(-50, 50), y0 = rnd.Next(-50, 50), x1 = rnd.Next(-50, 50), y1 = rnd.Next(-50, 50);
                if (x0 == x1 && y0 == y1) x1 += 7;
                string blocks = G(0, "BLOCK", 2, "B", 10, bx, 20, by) + G(0, "LINE", 8, "L", 62, 1, 10, x0, 20, y0, 11, x1, 21, y1) + G(0, "ENDBLK");
                double ox = rnd.Next(-500, 500), oy = rnd.Next(-500, 500), sx = scales[rnd.Next(scales.Length)], sy = rnd.Next(2) == 0 ? sx : scales[rnd.Next(scales.Length)], rot = rots[rnd.Next(rots.Length)];
                string ents = G(0, "INSERT", 2, "B", 10, ox, 20, oy, 41, sx, 42, sy, 50, rot);
                var p = WriteTmp(Wrap(ents, blocks));
                try
                {
                    var seg = DxfText.ReadColoredSegments(p).Single();
                    var a = Tf(x0, y0, bx, by, ox, oy, sx, sy, rot); var b = Tf(x1, y1, bx, by, ox, oy, sx, sy, rot);
                    Assert.Equal(a.x * Mm, seg.X0, 9); Assert.Equal(a.y * Mm, seg.Y0, 9); Assert.Equal(b.x * Mm, seg.X1, 9); Assert.Equal(b.y * Mm, seg.Y1, 9);
                    Assert.True(RevitBallet.Core.Dxf.MatchRules.SegmentMatchesEnds(seg, a.x * Mm, a.y * Mm, b.x * Mm, b.y * Mm));
                }
                finally { File.Delete(p); }
            }
        }

        [Fact]
        public void RandomCircleOverridesInsideBlocksKeepCentreAndScaledRadius()
        {
            var rnd = new Random(78);
            for (int iter = 0; iter < 40; iter++)
            {
                double cx = rnd.Next(-30, 30), cy = rnd.Next(-30, 30), r = rnd.Next(1, 20), s = new[] { 0.5, 1.0, 2.0, -1.0, -2.0 }[rnd.Next(5)], rot = new[] { 0.0, 30, 90, 217 }[rnd.Next(4)];
                double ox = rnd.Next(-300, 300), oy = rnd.Next(-300, 300);
                string blocks = G(0, "BLOCK", 2, "B", 10, 0, 20, 0) + G(0, "CIRCLE", 8, "L", 62, 5, 10, cx, 20, cy, 40, r) + G(0, "ENDBLK");
                var p = WriteTmp(Wrap(G(0, "INSERT", 2, "B", 10, ox, 20, oy, 41, s, 42, s, 50, rot), blocks));
                try
                {
                    var seg = DxfText.ReadColoredSegments(p).Single();
                    var c = Tf(cx, cy, 0, 0, ox, oy, s, s, rot);
                    Assert.True(seg.IsArc);
                    Assert.Equal(c.x * Mm, seg.X0, 9); Assert.Equal(c.y * Mm, seg.Y0, 9); Assert.Equal(r * Math.Abs(s) * Mm, seg.Rad, 9);
                }
                finally { File.Delete(p); }
            }
        }

        [Fact]
        public void RandomHatchBoxesInsideBlocksAtRightAngles()
        {
            var rnd = new Random(79);
            for (int iter = 0; iter < 60; iter++)
            {
                double w = rnd.Next(10, 100), h = rnd.Next(10, 100), bx = rnd.Next(-10, 10), by = rnd.Next(-10, 10), hx = rnd.Next(-30, 30), hy = rnd.Next(-30, 30);
                double ox = rnd.Next(-500, 500), oy = rnd.Next(-500, 500), s = new[] { 0.5, 1.0, 2.0, -1.0 }[rnd.Next(4)], rot = new[] { 0.0, 90, 180, 270 }[rnd.Next(4)];
                string hatch = G(0, "HATCH", 8, "0", 62, 3, 10, 0, 20, 0, 30, 0, 2, "SOLID", 70, 1, 71, 0, 91, 1) + G(92, 3, 72, 0, 73, 1, 93, 4, 10, hx, 20, hy, 10, hx + w, 20, hy, 10, hx + w, 20, hy + h, 10, hx, 20, hy + h) + G(97, 0, 75, 1, 76, 1, 98, 1, 10, hx + 1, 20, hy + 1);
                string blocks = G(0, "BLOCK", 2, "B", 10, bx, 20, by) + hatch + G(0, "ENDBLK");
                var p = WriteTmp(Wrap(G(0, "INSERT", 2, "B", 10, ox, 20, oy, 41, s, 42, s, 50, rot), blocks));
                try
                {
                    var hb = DxfText.ReadHatches(p).Single();
                    var cs = new[] { Tf(hx, hy, bx, by, ox, oy, s, s, rot), Tf(hx + w, hy, bx, by, ox, oy, s, s, rot), Tf(hx + w, hy + h, bx, by, ox, oy, s, s, rot), Tf(hx, hy + h, bx, by, ox, oy, s, s, rot) };
                    Assert.Equal(cs.Min(q => q.x) * Mm, hb.MinX, 9); Assert.Equal(cs.Max(q => q.x) * Mm, hb.MaxX, 9);
                    Assert.Equal(cs.Min(q => q.y) * Mm, hb.MinY, 9); Assert.Equal(cs.Max(q => q.y) * Mm, hb.MaxY, 9);
                }
                finally { File.Delete(p); }
            }
        }
    }

    public class DxfPerformanceTests
    {
        [Fact]
        public void HundredThousandEntitiesAreReadInSeconds()
        {
            var sb = new System.Text.StringBuilder();
            sb.Append("  0\nSECTION\n  2\nENTITIES\n");
            for (int i = 0; i < 40000; i++)
            {
                sb.Append("  0\nTEXT\n  8\nL" + (i % 50) + "\n 10\n" + (i % 500) + ".0\n 20\n" + (i / 500) + ".0\n 30\n0.0\n 40\n2.5\n  1\nT" + i + "\n");
                sb.Append("  0\nLINE\n  8\nL" + (i % 50) + "\n 62\n" + (i % 250 + 1) + "\n 10\n" + i + ".0\n 20\n0.0\n 11\n" + i + ".0\n 21\n5.0\n");
                if (i % 2 == 0) sb.Append("  0\nIMAGE\n  8\n0\n");
            }
            sb.Append("  0\nENDSEC\n  0\nEOF\n");
            var f = System.IO.Path.GetTempFileName();
            try
            {
                System.IO.File.WriteAllText(f, sb.ToString());
                var sw = System.Diagnostics.Stopwatch.StartNew();
                var items = RevitBallet.Core.Dxf.DxfText.Read(f);
                var segs = RevitBallet.Core.Dxf.DxfText.ReadColoredSegments(f);
                var hatches = RevitBallet.Core.Dxf.DxfText.ReadHatches(f);
                var uns = MatchRules.CountUnsupported(RevitBallet.Core.Dxf.DxfText.ReadDxfLines(f));
                sw.Stop();
                Assert.Equal(40000, items.Count); Assert.Equal(40000, segs.Count); Assert.Empty(hatches); Assert.Equal(20000, uns["IMAGE"]);
                Assert.True(sw.Elapsed.TotalSeconds < 15, "took " + sw.Elapsed.TotalSeconds + " s");
            }
            finally { System.IO.File.Delete(f); }
        }
    }

    public class DxfLineEndingTests
    {
        static string Doc()
        {
            var sb = new StringBuilder();
            void P(string c, string v) { sb.Append(c.PadLeft(3)).Append('\n').Append(v).Append('\n'); }
            P("0", "SECTION"); P("2", "ENTITIES");
            P("0", "TEXT"); P("8", "0"); P("10", "5.0"); P("20", "6.0"); P("40", "2.5"); P("1", "Hello world");
            P("0", "TEXT"); P("8", "0"); P("10", "7.0"); P("20", "8.0"); P("40", "2.5"); P("1", "Second");
            P("0", "ENDSEC"); P("0", "EOF");
            return sb.ToString();
        }
        static string Sig(string dxf)
        {
            var p = Path.Combine(Path.GetTempPath(), "dxfle-" + Guid.NewGuid().ToString("N") + ".dxf");
            try { File.WriteAllText(p, dxf, new UTF8Encoding(false)); return string.Join("|", DxfText.Read(p).OrderBy(i => i.Text).Select(i => i.Text + "@" + i.X + "," + i.Y)); }
            finally { File.Delete(p); }
        }
        [Fact] public void CrlfGivesTheSameItems() => Assert.Equal(Sig(Doc()), Sig(Doc().Replace("\n", "\r\n")));
        [Fact] public void MissingFinalNewlineGivesTheSameItems() => Assert.Equal(Sig(Doc()), Sig(Doc().TrimEnd('\n')));
        [Fact] public void Utf8BomGivesTheSameItems() => Assert.Equal(Sig(Doc()), Sig("\uFEFF" + Doc()));
        [Fact] public void TrailingSpacesOnCodeAndValueLinesGiveTheSameItems() => Assert.Equal(Sig(Doc()), Sig(Doc().Replace("\n", "  \n")));
        [Fact] public void ItemsAreFound() { var s = Sig(Doc()); Assert.Contains("Hello world@", s); Assert.Contains("|Second@", s); }
    }
}
