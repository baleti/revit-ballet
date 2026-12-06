using RevitBallet.Core.Dxf;
using Xunit;

namespace RevitBallet.Core.Tests
{
    public class MatchRulesTests
    {
        [Theory]
        [InlineData("WALL", "WALL")]
        [InlineData("A[1]", "A_1_")]
        [InlineData("A{B}", "A_B_")]
        [InlineData("a|b;c<d>e?f`g~h\\i:j", "a_b_c_d_e_f_g_h_i_j")]
        [InlineData("  spaced  ", "spaced")]
        [InlineData("", "0")]
        [InlineData("   ", "0")]
        [InlineData(null, "0")]
        [InlineData("café-日本", "café-日本")]
        public void StyleNames(string raw, string expected) => Assert.Equal(expected, MatchRules.SanitizeStyleName(raw));

        // measured on Revit's DWG import: 0.00-0.53 -> 1, 0.60-0.80 -> 2, 0.90-1.20 -> 3, 1.40-1.58 -> 4, 2.00-2.11 -> 5
        [Theory]
        [InlineData(0, 1)] [InlineData(5, 1)] [InlineData(25, 1)] [InlineData(53, 1)] [InlineData(56, 1)]
        [InlineData(57, 2)] [InlineData(60, 2)] [InlineData(80, 2)] [InlineData(85, 2)]
        [InlineData(86, 3)] [InlineData(90, 3)] [InlineData(100, 3)] [InlineData(120, 3)] [InlineData(130, 3)]
        [InlineData(131, 4)] [InlineData(140, 4)] [InlineData(158, 4)] [InlineData(179, 4)]
        [InlineData(180, 5)] [InlineData(200, 5)] [InlineData(211, 5)]
        public void RevitWeightThresholds(int lw, int expected) => Assert.Equal(expected, MatchRules.RevitWeight(lw));

        static DxfText.Hatch H(double x0, double x1, double y0, double y1) => new DxfText.Hatch { MinX = x0, MaxX = x1, MinY = y0, MaxY = y1, R = 1 };

        [Fact]
        public void HatchMatchingTolerance()
        {
            // small hatch: absolute tolerance 0.01 ft (about 3 mm)
            Assert.True(MatchRules.HatchMatchesFace(H(0, 1, 0, 1), 0.005, 1.005, 0.005, 1.005));
            Assert.False(MatchRules.HatchMatchesFace(H(0, 1, 0, 1), 0.02, 1.02, 0.02, 1.02));
            // large hatch: 2 % of its size absorbs tessellation of a curved boundary
            Assert.True(MatchRules.HatchMatchesFace(H(0, 100, 0, 100), 1.5, 99, 1.5, 99));
            Assert.False(MatchRules.HatchMatchesFace(H(0, 100, 0, 100), 3, 100, 0, 100));
            // a different position never matches
            Assert.False(MatchRules.HatchMatchesFace(H(0, 1, 0, 1), 10, 11, 0, 1));
        }

        [Fact]
        public void FirstMatchingHatchWins()
        {
            var list = new[] { H(5, 6, 5, 6), H(0, 1, 0, 1), H(0, 1, 0, 1) };
            Assert.Equal(1, MatchRules.FindHatch(list, 0, 1, 0, 1));
            Assert.Equal(-1, MatchRules.FindHatch(list, 50, 51, 50, 51));
            Assert.Equal(-1, MatchRules.FindHatch(new DxfText.Hatch[0], 0, 1, 0, 1));
        }

        [Fact]
        public void SegmentEndPointsMatchInBothDirectionsAndArcsOnlyByCentreAndRadius()
        {
            var line = new DxfText.Seg { X0 = 0, Y0 = 0, X1 = 1, Y1 = 1 };
            Assert.True(MatchRules.SegmentMatchesEnds(line, 0, 0, 1, 1));
            Assert.True(MatchRules.SegmentMatchesEnds(line, 1, 1, 0, 0));               // reversed
            Assert.True(MatchRules.SegmentMatchesEnds(line, 0.001, 0, 1, 1.001));       // within 0.002 ft
            Assert.False(MatchRules.SegmentMatchesEnds(line, 0, 0, 1, 1.01));
            Assert.False(MatchRules.SegmentMatchesEnds(line, 0, 1, 1, 0));              // other diagonal
            var arc = new DxfText.Seg { IsArc = true, X0 = 5, Y0 = 5, Rad = 2 };
            Assert.False(MatchRules.SegmentMatchesEnds(arc, 5, 5, 2, 0));               // an arc never matches as a line
            Assert.True(MatchRules.SegmentMatchesArc(arc, 5, 5, 2));
            Assert.False(MatchRules.SegmentMatchesArc(arc, 5, 5, 2.01));
            Assert.False(MatchRules.SegmentMatchesArc(line, 0, 0, 1));
        }
    }

    public class BulgeAndOverrideArcTests
    {
        [Fact]
        public void BulgeOneIsASemicircle()
        {
            Assert.True(MatchRules.BulgeArc(0, 0, 10, 0, 1, out var cx, out var cy, out var r));
            Assert.Equal(5, cx, 9); Assert.Equal(0, cy, 9); Assert.Equal(5, r, 9);
        }

        [Fact]
        public void NegativeBulgeMirrorsTheCentre()
        {
            MatchRules.BulgeArc(0, 0, 10, 0, 0.5, out var cx1, out var cy1, out var r1);
            MatchRules.BulgeArc(0, 0, 10, 0, -0.5, out var cx2, out var cy2, out var r2);
            Assert.Equal(r1, r2, 9); Assert.Equal(cx1, cx2, 9); Assert.Equal(cy1, -cy2, 9);
            Assert.Equal(3.75, cy1, 9);                    // d*(1-b^2)/(4b) = 10*0.75/2
        }

        [Fact]
        public void StraightSegmentIsNotAnArc()
        {
            Assert.False(MatchRules.BulgeArc(0, 0, 10, 0, 0, out _, out _, out _));
            Assert.False(MatchRules.BulgeArc(1, 1, 1, 1, 1, out _, out _, out _));
        }

        [Fact]
        public void QuarterCircleBulge()
        {
            // bulge tan(90/4 deg) = 0.41421356: chord (0,0)-(10,0) is a quarter of a circle of radius 10/sqrt(2)
            MatchRules.BulgeArc(0, 0, 10, 0, System.Math.Tan(System.Math.PI / 8), out var cx, out var cy, out var r);
            Assert.Equal(5, cx, 9); Assert.Equal(10 / System.Math.Sqrt(2), r, 9);
            Assert.Equal(5, cy, 6);                          // centre sits at (5, +5), left of the chord direction
        }
    }

    public class ExtentTests
    {
        static string[] Pairs(params object[] kv) { var l = new System.Collections.Generic.List<string>(); for (int i = 0; i < kv.Length; i += 2) { l.Add(kv[i].ToString()); l.Add(System.Convert.ToString(kv[i + 1], System.Globalization.CultureInfo.InvariantCulture)); } return l.ToArray(); }
        static string[] Ents(params object[] kv) { var head = new object[] { 0, "SECTION", 2, "ENTITIES" }; var all = new System.Collections.Generic.List<object>(head); all.AddRange(kv); all.AddRange(new object[] { 0, "ENDSEC" }); return Pairs(all.ToArray()); }

        [Fact]
        public void LargestCoordinateOfAnyXYGroupInEntities()
        {
            Assert.Equal(250, MatchRules.MaxAbsCoordinate(Ents(0, "LINE", 10, 100, 20, -250, 11, 5, 21, 7, 40, 99999, 62, 3)), 9);   // 40 (radius) and 62 (colour) are not coordinates
            Assert.Equal(1e9 + 100, MatchRules.MaxAbsCoordinate(Ents(10, 1e9 + 100, 20, 1e9)), 3);
            Assert.Equal(0, MatchRules.MaxAbsCoordinate(new string[0]), 9);
            Assert.Equal(0, MatchRules.MaxAbsCoordinate(Ents(10, "junk", 20, "1.#INF")), 9);
        }

        [Fact]
        public void HeaderPlaceholdersAreIgnored()
        {
            var lines = Pairs(0, "SECTION", 2, "HEADER", 9, "$EXTMAX", 10, 1e20, 20, 1e20, 0, "ENDSEC", 0, "SECTION", 2, "ENTITIES", 0, "LINE", 10, 5, 20, 6, 0, "ENDSEC");
            Assert.Equal(6, MatchRules.MaxAbsCoordinate(lines), 9);
        }

        [Fact]
        public void BlocksCountToo()
        {
            var lines = Pairs(0, "SECTION", 2, "BLOCKS", 0, "BLOCK", 10, 2e9, 20, 0, 0, "ENDSEC");
            Assert.True(MatchRules.MaxAbsCoordinate(lines) >= MatchRules.RevitImportExtentLimit);
        }

        [Fact]
        public void LimitConstantIsRevitsOneE9()
        {
            Assert.True(MatchRules.RevitImportExtentLimit <= 1e9 + 1);
            Assert.True(MatchRules.MaxAbsCoordinate(Ents(10, 1e9 + 100)) >= MatchRules.RevitImportExtentLimit);
            Assert.True(MatchRules.MaxAbsCoordinate(Ents(10, 1e7)) < MatchRules.RevitImportExtentLimit);
        }
    }

    public class VerifyCountsTests
    {
        [Fact] public void ExactMatchPasses() => Assert.Null(MatchRules.VerifyCounts(15, 1, 1, 0, 11, 1, 1));
        [Fact] public void SurplusCurvesAreNormalBecauseRegionsHaveBoundaryCurves() => Assert.Null(MatchRules.VerifyCounts(22, 1, 2, 0, 14, 1, 2));
        [Fact] public void MissingCurvesAreRefused() => Assert.Contains("curves 10 < 11", MatchRules.VerifyCounts(10, 1, 1, 0, 11, 1, 1));
        [Fact] public void RegionAndTextCountsMustMatchExactly()
        {
            Assert.NotNull(MatchRules.VerifyCounts(15, 2, 1, 0, 11, 1, 1));
            Assert.NotNull(MatchRules.VerifyCounts(15, 0, 1, 0, 11, 1, 1));
            Assert.NotNull(MatchRules.VerifyCounts(15, 1, 0, 0, 11, 1, 1));
            Assert.NotNull(MatchRules.VerifyCounts(15, 1, 2, 0, 11, 1, 1));
        }
        [Fact] public void LeftoverImportIsRefused() => Assert.Contains("imports 1", MatchRules.VerifyCounts(15, 1, 1, 1, 11, 1, 1));
        [Fact] public void EmptyRunAgainstEmptyFileIsNotThisRulesJob() => Assert.Null(MatchRules.VerifyCounts(0, 0, 0, 0, 0, 0, 0));   // the 'nothing produced' refusal is separate
    }

    public class OneToOneHatchTests
    {
        static DxfText.Hatch H(int r) => new DxfText.Hatch { MinX = 0, MaxX = 1, MinY = 0, MaxY = 1, R = r };
        [Fact]
        public void TwoFacesWithTheSameBoxGetTheirOwnHatch()
        {
            var list = new[] { H(1), H(2) }; var used = new System.Collections.Generic.HashSet<int>();
            Assert.Equal(0, MatchRules.FindHatch(list, 0, 1, 0, 1, used));
            Assert.Equal(1, MatchRules.FindHatch(list, 0, 1, 0, 1, used));
            Assert.Equal(0, MatchRules.FindHatch(list, 0, 1, 0, 1, used));     // a third face reuses the first rather than staying uncoloured
        }
        [Fact] public void WithoutAUsedSetItStaysTheFirstMatch() { var list = new[] { H(1), H(2) }; Assert.Equal(0, MatchRules.FindHatch(list, 0, 1, 0, 1)); Assert.Equal(0, MatchRules.FindHatch(list, 0, 1, 0, 1)); }
    }

    public class UnsupportedEntityTests
    {
        static string[] Pairs(params object[] kv) { var l = new System.Collections.Generic.List<string>(); for (int i = 0; i < kv.Length; i += 2) { l.Add(kv[i].ToString()); l.Add(kv[i + 1].ToString()); } return l.ToArray(); }
        [Fact]
        public void CountsOnlyEntitiesSectionTypesThatCannotBeRecreated()
        {
            var lines = Pairs(0, "SECTION", 2, "BLOCKS", 0, "BLOCK", 0, "IMAGE", 0, "ENDSEC",                            // inside a block definition: not counted
                              0, "SECTION", 2, "ENTITIES", 0, "LINE", 0, "IMAGE", 0, "IMAGE", 0, "MESH", 0, "TEXT", 0, "WIPEOUT", 0, "ENDSEC", 0, "EOF");
            var r = MatchRules.CountUnsupported(lines);
            Assert.Equal(2, r["IMAGE"]); Assert.Equal(1, r["MESH"]); Assert.Equal(1, r["WIPEOUT"]); Assert.Equal(3, r.Count);
        }
        [Fact] public void NothingUnsupportedGivesAnEmptyResult() => Assert.Empty(MatchRules.CountUnsupported(Pairs(0, "SECTION", 2, "ENTITIES", 0, "LINE", 0, "ARC", 0, "ENDSEC")));
        [Fact] public void GarbageDoesNotThrow() => Assert.Empty(MatchRules.CountUnsupported(new[] { "x", "y", "0" }));
    }

    public class UnsupportedEntityFileTests
    {
        [Fact]
        public void RealDxfLayoutWithBlocksAndHeaderIsCountedFromEntitiesOnly()
        {
            var dxf = "  0\nSECTION\n  2\nHEADER\n  9\n$EXTMAX\n 10\n1E20\n  0\nENDSEC\n"
                    + "  0\nSECTION\n  2\nBLOCKS\n  0\nBLOCK\n  2\nB1\n  0\nWIPEOUT\n  5\nA1\n  0\nENDBLK\n  0\nENDSEC\n"
                    + "  0\nSECTION\n  2\nENTITIES\n  0\nLINE\n  8\n0\n  0\nIMAGE\n  8\n0\n  0\nIMAGE\n  8\n0\n  0\n3DSOLID\n  8\n0\n  0\nENDSEC\n  0\nEOF\n";
            var f = System.IO.Path.GetTempFileName();
            try
            {
                System.IO.File.WriteAllText(f, dxf);
                var r = MatchRules.CountUnsupported(RevitBallet.Core.Dxf.DxfText.ReadDxfLines(f));
                Assert.Equal(2, r["IMAGE"]); Assert.Equal(1, r["3DSOLID"]); Assert.False(r.ContainsKey("WIPEOUT")); Assert.Equal(2, r.Count);
            }
            finally { System.IO.File.Delete(f); }
        }
    }

    public class SiblingStaleTests
    {
        static readonly System.DateTime T = new System.DateTime(2026, 11, 11, 10, 0, 0, System.DateTimeKind.Utc);
        [Fact] public void DxfWrittenAfterDwgIsFresh() => Assert.False(MatchRules.SiblingIsStale(T, T.AddMinutes(1)));
        [Fact] public void SameSecondIsFresh() => Assert.False(MatchRules.SiblingIsStale(T, T));
        [Fact] public void DxfSlightlyOlderWithinToleranceIsFresh() => Assert.False(MatchRules.SiblingIsStale(T, T.AddSeconds(-1.5)));
        [Fact] public void DxfOlderByAnHourIsStale() => Assert.True(MatchRules.SiblingIsStale(T, T.AddHours(-1)));
    }

    public class BinaryDxfTests
    {
        static string Tmp(byte[] b) { var f = System.IO.Path.GetTempFileName(); System.IO.File.WriteAllBytes(f, b); return f; }
        [Fact]
        public void SentinelIsDetected()
        {
            var f = Tmp(System.Text.Encoding.ASCII.GetBytes("AutoCAD Binary DXF\r\n\x1a\0rest"));
            try { Assert.True(MatchRules.IsBinaryDxf(f)); } finally { System.IO.File.Delete(f); }
        }
        [Fact]
        public void AsciiShortAndMissingFilesAreNotBinary()
        {
            var a = Tmp(System.Text.Encoding.ASCII.GetBytes("  0\nSECTION\n  2\nHEADER\n  0\nENDSEC\n  0\nEOF\n")); var s = Tmp(new byte[3]);
            try { Assert.False(MatchRules.IsBinaryDxf(a)); Assert.False(MatchRules.IsBinaryDxf(s)); Assert.False(MatchRules.IsBinaryDxf("/nonexistent/x.dxf")); }
            finally { System.IO.File.Delete(a); System.IO.File.Delete(s); }
        }
    }

    public class DxfSizeGuardTests
    {
        [Fact]
        public void SmallFileIsNotTooLargeAndMissingFileIsNot()
        {
            var f = System.IO.Path.GetTempFileName();
            try { System.IO.File.WriteAllText(f, "x"); Assert.False(MatchRules.DxfTooLarge(f)); Assert.False(MatchRules.DxfTooLarge("/nonexistent/a.dxf")); } finally { System.IO.File.Delete(f); }
        }
        [Fact]
        public void SparseFileAboveTheLimitIsTooLarge()
        {
            var f = System.IO.Path.GetTempFileName();
            try { using (var fs = new System.IO.FileStream(f, System.IO.FileMode.Open)) fs.SetLength(MatchRules.MaxDxfBytes + 1); Assert.True(MatchRules.DxfTooLarge(f)); } finally { System.IO.File.Delete(f); }
        }
    }

    public class XrefListTests
    {
        static string[] Pairs(params object[] kv) { var l = new System.Collections.Generic.List<string>(); for (int i = 0; i < kv.Length; i += 2) { l.Add(kv[i].ToString()); l.Add(kv[i + 1].ToString()); } return l.ToArray(); }
        [Fact]
        public void OnlyBlocksWithTheXrefFlagAreListed()
        {
            var lines = Pairs(0, "SECTION", 2, "BLOCKS",
                0, "BLOCK", 2, "PLAIN", 70, 0, 1, "ignored.dwg", 0, "ENDBLK",
                0, "BLOCK", 2, "OTHER", 70, 20, 3, "OTHER", 1, "C:\\x\\other-sheet.dwg", 0, "ENDBLK",
                0, "BLOCK", 2, "OTHER2", 70, 4, 1, "C:\\x\\other-sheet.dwg", 0, "ENDBLK",
                0, "BLOCK", 2, "OVERLAY", 70, 12, 1, "..\\b.dwg", 0, "ENDBLK", 0, "ENDSEC", 0, "EOF");
            var r = MatchRules.ListXrefs(lines);
            Assert.Equal(2, r.Count); Assert.Equal("C:\\x\\other-sheet.dwg", r[0]); Assert.Equal("..\\b.dwg", r[1]);
        }
        [Fact] public void NoBlocksAndGarbageGiveNothing() { Assert.Empty(MatchRules.ListXrefs(Pairs(0, "SECTION", 2, "ENTITIES", 0, "ENDSEC"))); Assert.Empty(MatchRules.ListXrefs(new[] { "x", "y", "0" })); }
    }

    public class PaperSpaceCountTests
    {
        static string[] Pairs(params object[] kv) { var l = new System.Collections.Generic.List<string>(); for (int i = 0; i < kv.Length; i += 2) { l.Add(kv[i].ToString()); l.Add(kv[i + 1].ToString()); } return l.ToArray(); }
        [Fact]
        public void CountsOnlyEntitiesWithGroup67EqualOneInTheEntitiesSection()
        {
            var lines = Pairs(0, "SECTION", 2, "BLOCKS", 0, "BLOCK", 0, "LINE", 67, 1, 0, "ENDBLK", 0, "ENDSEC",
                0, "SECTION", 2, "ENTITIES", 0, "LINE", 8, "0", 0, "LINE", 67, 1, 8, "0", 0, "TEXT", 8, "0", 67, 1, 0, "CIRCLE", 67, 0, 0, "ENDSEC", 0, "EOF");
            Assert.Equal(2, MatchRules.CountPaperSpace(lines));
        }
        [Fact] public void NothingAndGarbageGiveZero() { Assert.Equal(0, MatchRules.CountPaperSpace(Pairs(0, "SECTION", 2, "ENTITIES", 0, "LINE", 0, "ENDSEC"))); Assert.Equal(0, MatchRules.CountPaperSpace(new[] { "x", "y", "0" })); }
    }

    public class InsUnitsTests
    {
        static string[] Pairs(params object[] kv) { var l = new System.Collections.Generic.List<string>(); for (int i = 0; i < kv.Length; i += 2) { l.Add(kv[i].ToString()); l.Add(kv[i + 1].ToString()); } return l.ToArray(); }
        [Fact] public void ReadsTheHeaderValue() => Assert.Equal(4, MatchRules.InsUnits(Pairs(0, "SECTION", 2, "HEADER", 9, "$ACADVER", 1, "AC1027", 9, "$INSUNITS", 70, 4, 0, "ENDSEC", 0, "EOF")));
        [Fact] public void MissingVariableAndZeroAreUnitless() { Assert.Equal(0, MatchRules.InsUnits(Pairs(0, "SECTION", 2, "HEADER", 9, "$ACADVER", 1, "AC1027", 0, "ENDSEC"))); Assert.Equal(0, MatchRules.InsUnits(Pairs(0, "SECTION", 2, "HEADER", 9, "$INSUNITS", 70, 0, 0, "ENDSEC"))); }
        [Fact] public void ValuesOutsideTheHeaderAreIgnoredAndGarbageIsZero() { Assert.Equal(0, MatchRules.InsUnits(Pairs(0, "SECTION", 2, "ENTITIES", 9, "$INSUNITS", 70, 6, 0, "ENDSEC"))); Assert.Equal(0, MatchRules.InsUnits(new[] { "x", "y", "0" })); }
    }
}
