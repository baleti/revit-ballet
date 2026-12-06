using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using RevitBallet.Core.Safe;
using Xunit;

namespace RevitBallet.Core.Tests
{
    /// <summary>The save path of the DWG-to-detail-family command at file level (real files in a temp folder).</summary>
    public class SafeFileSwapTests : IDisposable
    {
        readonly string dir = Path.Combine(Path.GetTempPath(), "swap-" + Guid.NewGuid().ToString("N"));
        public SafeFileSwapTests() { Directory.CreateDirectory(dir); }
        public void Dispose() { try { Directory.Delete(dir, true); } catch { } }

        string P(string n) => Path.Combine(dir, n);
        static string H(string f) => BitConverter.ToString(SHA256.Create().ComputeHash(File.ReadAllBytes(f)));
        string Tmp(string content) { var t = SafeFileSwap.NewTempPath(P("t.rfa")); File.WriteAllText(t, content); return t; }

        [Fact]
        public void FirstWriteCreatesTheTarget()
        {
            var t = Tmp("one");
            Assert.Null(SafeFileSwap.Commit(t, P("x.rfa")));
            Assert.Equal("one", File.ReadAllText(P("x.rfa")));
            Assert.False(File.Exists(t)); Assert.False(File.Exists(P("x.rfa.bak")));
        }

        [Fact]
        public void FiveRunsKeepThreeGenerationsAndDropTheOldest()
        {
            var target = P("x.rfa"); var hashes = new System.Collections.Generic.List<string>();
            foreach (var c in new[] { "1", "2", "3", "4" }) { Assert.Null(SafeFileSwap.Commit(Tmp(c), target)); }
            Assert.Equal("4", File.ReadAllText(target));
            Assert.Equal("3", File.ReadAllText(target + ".bak"));
            Assert.Equal("2", File.ReadAllText(target + ".bak.1"));
            Assert.Equal("1", File.ReadAllText(target + ".bak.2"));
            Assert.Null(SafeFileSwap.Commit(Tmp("5"), target));
            Assert.Equal("5", File.ReadAllText(target)); Assert.Equal("4", File.ReadAllText(target + ".bak"));
            Assert.Equal("3", File.ReadAllText(target + ".bak.1")); Assert.Equal("2", File.ReadAllText(target + ".bak.2"));
            Assert.False(File.Exists(target + ".bak.3")); Assert.False(File.Exists(target + ".bak.2.dropped"));
        }

        [Fact]
        public void MissingTempLeavesEverythingUntouched()
        {
            var target = P("x.rfa");
            SafeFileSwap.Commit(Tmp("1"), target); SafeFileSwap.Commit(Tmp("2"), target); SafeFileSwap.Commit(Tmp("3"), target);
            string h = H(target), h0 = H(target + ".bak"), h1 = H(target + ".bak.1");
            var err = SafeFileSwap.Commit(P("~dwg2fam-doesnotexist.rfa"), target);
            Assert.NotNull(err);
            Assert.Equal(h, H(target)); Assert.Equal(h0, H(target + ".bak")); Assert.Equal(h1, H(target + ".bak.1"));
        }

        [Fact]
        public void FailureInTheMiddleOfTheSwapUndoesTheRotation()
        {
            var target = P("x.rfa");
            foreach (var c in new[] { "1", "2", "3", "4" }) SafeFileSwap.Commit(Tmp(c), target);
            // a DIRECTORY named like the temp file: File.Replace fails after the rotation has happened
            var badTmp = P("~dwg2fam-dir.rfa"); Directory.CreateDirectory(badTmp);
            var err = SafeFileSwap.Commit(badTmp, target);
            Assert.NotNull(err);
            Assert.Equal("4", File.ReadAllText(target)); Assert.Equal("3", File.ReadAllText(target + ".bak"));
            Assert.Equal("2", File.ReadAllText(target + ".bak.1")); Assert.Equal("1", File.ReadAllText(target + ".bak.2"));
        }

        [Theory]
        [InlineData("out.rfa", "must be absolute")]
        [InlineData("/tmp/out.txt", "must be a .rfa")]
        [InlineData("/tmp/out.rfa.bak", "must be a .rfa")]
        [InlineData("", "no output path")]
        public void ValidateRefuses(string path, string expected) => Assert.Contains(expected, SafeFileSwap.ValidateOutput(path));

        [Fact]
        public void ValidateRefusesTheSourceDrawingAndAcceptsAFreshRfa()
        {
            Assert.Contains("equals the source", SafeFileSwap.ValidateOutput("/tmp/a.rfa", "/tmp/a.rfa"));
            Assert.Contains("equals the source", SafeFileSwap.ValidateOutput("/tmp/A.RFA", "/tmp/a.rfa"));   // case-insensitive like Windows
            Assert.Null(SafeFileSwap.ValidateOutput("/tmp/a.rfa", "/tmp/a.dwg", "/tmp/a.dxf"));
        }

        [Fact]
        public void ProbeCreatesMissingFoldersAndRefusesUnwritableOnes()
        {
            Assert.Null(SafeFileSwap.ProbeFolder(P("sub/deeper/x.rfa")));
            Assert.True(Directory.Exists(P("sub/deeper")));
            Assert.Empty(Directory.GetFiles(P("sub/deeper")));               // the probe file is removed
            // a file where a folder is needed
            File.WriteAllText(P("blocker"), "x");
            Assert.Contains("not writable", SafeFileSwap.ProbeFolder(P("blocker/x.rfa")));
        }

        [Fact]
        public void SweepRemovesOnlyOldOwnTempFiles()
        {
            File.WriteAllText(P("~dwg2fam-old.rfa"), "x"); File.SetLastWriteTimeUtc(P("~dwg2fam-old.rfa"), DateTime.UtcNow.AddDays(-3));
            File.WriteAllText(P("~dwg2fam-new.rfa"), "x");
            File.WriteAllText(P("~other-old.rfa"), "x"); File.SetLastWriteTimeUtc(P("~other-old.rfa"), DateTime.UtcNow.AddDays(-3));
            File.WriteAllText(P("keep.txt"), "x"); File.SetLastWriteTimeUtc(P("keep.txt"), DateTime.UtcNow.AddDays(-3));
            File.WriteAllText(P("~dwg2fam-old2.rfa.bak"), "x"); File.SetLastWriteTimeUtc(P("~dwg2fam-old2.rfa.bak"), DateTime.UtcNow.AddDays(-3));
            Assert.Equal(1, SafeFileSwap.SweepStaleTemps(dir, TimeSpan.FromDays(1)));
            Assert.False(File.Exists(P("~dwg2fam-old.rfa")));
            Assert.True(File.Exists(P("~dwg2fam-new.rfa"))); Assert.True(File.Exists(P("~other-old.rfa"))); Assert.True(File.Exists(P("keep.txt"))); Assert.True(File.Exists(P("~dwg2fam-old2.rfa.bak")));
        }

        [Fact]
        public void LeftoverDroppedOldestIsRestoredWhenItsSlotIsFree()
        {
            var target = P("x.rfa"); File.WriteAllText(target, "cur"); File.WriteAllText(target + ".bak", "b0"); File.WriteAllText(target + ".bak.1", "b1");
            File.WriteAllText(target + ".bak.2.dropped", "oldest");        // crash after moving .bak.2 aside
            Assert.Null(SafeFileSwap.Commit(Tmp("new"), target));
            Assert.Equal("new", File.ReadAllText(target)); Assert.Equal("cur", File.ReadAllText(target + ".bak"));
            Assert.Equal("b0", File.ReadAllText(target + ".bak.1")); Assert.Equal("b1", File.ReadAllText(target + ".bak.2"));
            Assert.False(File.Exists(target + ".bak.2.dropped"));
        }

        [Fact]
        public void LeftoverDroppedIsDeletedWhenTheSlotIsTaken()
        {
            var target = P("x.rfa"); File.WriteAllText(target, "cur"); File.WriteAllText(target + ".bak", "b0"); File.WriteAllText(target + ".bak.2", "b2");
            File.WriteAllText(target + ".bak.2.dropped", "stale");
            SafeFileSwap.RecoverLeftover(target);
            Assert.False(File.Exists(target + ".bak.2.dropped")); Assert.Equal("b2", File.ReadAllText(target + ".bak.2"));
        }

        [Fact]
        public void CrashAfterTheNewestBackupWasMovedAwayPutsItBack()
        {
            var target = P("x.rfa"); File.WriteAllText(target, "cur"); File.WriteAllText(target + ".bak.1", "was-b0"); File.WriteAllText(target + ".bak.2", "was-b1");   // .bak gone: rotation died before the replace
            Assert.Null(SafeFileSwap.Commit(Tmp("new"), target));
            Assert.Equal("new", File.ReadAllText(target)); Assert.Equal("cur", File.ReadAllText(target + ".bak"));
            Assert.Equal("was-b0", File.ReadAllText(target + ".bak.1")); Assert.Equal("was-b1", File.ReadAllText(target + ".bak.2"));
        }

        [Fact]
        public void FailedReplaceAfterTheRenameGetsTheTargetBack()
        {
            // state after: b2->dropped, b1->b2, b0->b1 and then File.Replace renamed target->.bak and failed (target missing)
            var target = P("x.rfa");
            File.WriteAllText(target + ".bak", "T");        // the old target now lives under the backup name
            File.WriteAllText(target + ".bak.1", "B0"); File.WriteAllText(target + ".bak.2", "B1"); File.WriteAllText(target + ".bak.2.dropped", "B2");
            SafeFileSwap.UndoFailedSwap(target, true, true, target + ".bak.2.dropped");
            Assert.Equal("T", File.ReadAllText(target));
            Assert.Equal("B0", File.ReadAllText(target + ".bak")); Assert.Equal("B1", File.ReadAllText(target + ".bak.1")); Assert.Equal("B2", File.ReadAllText(target + ".bak.2"));
            Assert.False(File.Exists(target + ".bak.2.dropped"));
        }

        [Fact]
        public void SecondProcessIsRefusedWhileTheFirstHoldsTheSwapLock()
        {
            var target = P("x.rfa"); SafeFileSwap.Commit(Tmp("1"), target);
            using (new FileStream(target + ".swap.lock", FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None))
            {
                var err = SafeFileSwap.Commit(Tmp("2"), target);
                Assert.Contains("another process", err);
                Assert.Equal("1", File.ReadAllText(target));
            }
            Assert.Null(SafeFileSwap.Commit(Tmp("3"), target));      // lock released: works, and the lock file is gone afterwards
            Assert.Equal("3", File.ReadAllText(target)); Assert.False(File.Exists(target + ".swap.lock"));
        }

        [Fact]
        public void RecoveryShiftsTheChainBackBeforeRestoringTheDroppedOldest()
        {
            // crash after the full rotation, before the replace: dropped=oldest, b2=old b1, b1=old b0, b0 missing
            var target = P("x.rfa"); File.WriteAllText(target, "cur");
            File.WriteAllText(target + ".bak.2.dropped", "oldest"); File.WriteAllText(target + ".bak.2", "old-b1"); File.WriteAllText(target + ".bak.1", "old-b0");
            SafeFileSwap.RecoverLeftover(target);
            Assert.Equal("old-b0", File.ReadAllText(target + ".bak")); Assert.Equal("old-b1", File.ReadAllText(target + ".bak.1")); Assert.Equal("oldest", File.ReadAllText(target + ".bak.2"));
            Assert.False(File.Exists(target + ".bak.2.dropped"));
        }

        [Fact]
        public void ReadOnlyOwnBackupsDoNotWedgeTheSwap()
        {
            var target = P("x.rfa");
            foreach (var c in new[] { "1", "2", "3", "4" }) SafeFileSwap.Commit(Tmp(c), target);
            File.SetAttributes(target + ".bak.2", FileAttributes.ReadOnly);     // the oldest generation is read-only (copied from an archive)
            Assert.Null(SafeFileSwap.Commit(Tmp("5"), target));
            Assert.Equal("5", File.ReadAllText(target)); Assert.Equal("2", File.ReadAllText(target + ".bak.2"));
        }

        [Fact]
        public void SweepRemovesOldProbesAndNeverThrows()
        {
            File.WriteAllText(P("~dwg2fam-probe-abc123.tmp"), "x"); File.SetLastWriteTimeUtc(P("~dwg2fam-probe-abc123.tmp"), DateTime.UtcNow.AddDays(-3));
            File.WriteAllText(P("~dwg2fam-probe-new.tmp"), "x");
            Assert.Equal(1, SafeFileSwap.SweepStaleTemps(dir, TimeSpan.FromDays(1)));
            Assert.False(File.Exists(P("~dwg2fam-probe-abc123.tmp"))); Assert.True(File.Exists(P("~dwg2fam-probe-new.tmp")));
            Assert.Equal(0, SafeFileSwap.SweepStaleTemps(P("no/such/folder"), TimeSpan.FromDays(1)));
        }

        [Fact]
        public void FirstWriteAlsoRepairsLeftoversOfAnEarlierCrash()
        {
            var target = P("x.rfa");                                                   // target missing, an old chain with a gap
            File.WriteAllText(target + ".bak.1", "b1"); File.WriteAllText(target + ".bak.2.dropped", "b2");
            Assert.Null(SafeFileSwap.Commit(Tmp("first"), target));
            Assert.Equal("first", File.ReadAllText(target));
            Assert.True(File.Exists(target + ".bak")); Assert.False(File.Exists(target + ".bak.2.dropped"));
        }

        [Theory]
        [InlineData("C:foo.rfa")]
        [InlineData("\\foo.rfa")]
        public void ValidateRefusesDriveRelativeAndRootRelative(string path) => Assert.Contains("absolute", SafeFileSwap.ValidateOutput(path));

        [Fact]
        public void ValidateNeverThrowsAndRefusesLongNames()
        {
            var ex = Record.Exception(() => SafeFileSwap.ValidateOutput("/tmp/a*b?.rfa\0x.rfa"));   // illegal characters: refused or accepted per platform, but never an exception
            Assert.Null(ex);
            Assert.Contains("too long", SafeFileSwap.ValidateOutput("/tmp/" + new string('a', 245) + ".rfa"));
            Assert.Null(SafeFileSwap.ValidateOutput("/tmp/short.rfa"));
        }
    }

    public class SymlinkTargetTests
    {
        [Fact]
        public void SymlinkedTargetNeverLosesDataAndNewBytesAreReachable()
        {
            var dir = Path.Combine(Path.GetTempPath(), "swl-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(dir);
            try
            {
                var real = Path.Combine(dir, "real.rfa"); var link = Path.Combine(dir, "link.rfa"); var tmp = Path.Combine(dir, "new.tmp");
                File.WriteAllText(real, "OLD"); File.WriteAllText(tmp, "NEW");
                try { File.CreateSymbolicLink(link, real); } catch { return; } // no symlink support here
                var err = SafeFileSwap.Commit(tmp, link);
                if (err != null) { Assert.Equal("OLD", File.ReadAllText(real)); return; }       // refusing is acceptable
                Assert.Equal("NEW", File.ReadAllText(link));                                    // success: the new bytes are what the path reads. Measured on Linux: the symlink itself is renamed to .bak and the path becomes a regular file; the link target (real.rfa) keeps the OLD bytes
                Assert.True(File.ReadAllText(real) == "NEW" || File.ReadAllText(real) == "OLD"); // the original is never emptied
                var baks = Directory.GetFiles(dir, "*.bak*");
                Assert.True(baks.Length >= 1 && baks.Any(b => File.ReadAllText(b) == "OLD"), "previous bytes must survive in a backup");
            }
            finally { try { Directory.Delete(dir, true); } catch { } }
        }
    }

    public class ValidateOutputGapTests
    {
        [Theory]
        [InlineData("/tmp/CON.rfa")] [InlineData("/tmp/nul.rfa")] [InlineData("/tmp/Com1.rfa")] [InlineData("/tmp/LPT9.RFA")]
        public void ReservedDeviceNamesAreRefused(string p) => Assert.NotNull(SafeFileSwap.ValidateOutput(p));
        [Fact] public void ConsoleLikeButNotReservedIsAccepted() => Assert.Null(SafeFileSwap.ValidateOutput("/tmp/CONSOLE.rfa"));
        [Fact]
        public void ExistingFolderNamedLikeAFamilyIsRefused()
        {
            var d = Path.Combine(Path.GetTempPath(), "vg-" + Guid.NewGuid().ToString("N") + ".rfa"); Directory.CreateDirectory(d);
            try { Assert.Contains("folder", SafeFileSwap.ValidateOutput(d)); } finally { Directory.Delete(d); }
        }
    }

    public class ValidateOutputExtensionTrickTests
    {
        [Theory]
        [InlineData("/tmp/x.rfa.")] [InlineData("/tmp/x.rfa ")] [InlineData("/tmp/x.rfa:stream")] [InlineData("/tmp/x.rfa.txt")] [InlineData("/tmp/x.rfa\\y")]
        public void ExtensionTricksAreRefused(string p) => Assert.NotNull(SafeFileSwap.ValidateOutput(p));
        [Fact] public void UpperCaseExtensionIsFine() => Assert.Null(SafeFileSwap.ValidateOutput("/tmp/X.RFA"));
    }

    public class CommitMisuseTests
    {
        static string Dir() { var d = Path.Combine(Path.GetTempPath(), "cm-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(d); return d; }
        [Fact]
        public void SamePathIsRefusedAndNothingChanges()
        {
            var d = Dir(); try { var f = Path.Combine(d, "a.rfa"); File.WriteAllText(f, "KEEP"); Assert.NotNull(SafeFileSwap.Commit(f, f)); Assert.Equal("KEEP", File.ReadAllText(f)); Assert.Single(Directory.GetFiles(d)); } finally { Directory.Delete(d, true); }
        }
        [Fact]
        public void EmptyTempNeverReplacesAGoodTarget()
        {
            var d = Dir(); try { var f = Path.Combine(d, "a.rfa"); var t = Path.Combine(d, "t.tmp"); File.WriteAllText(f, "KEEP"); File.WriteAllBytes(t, new byte[0]); Assert.NotNull(SafeFileSwap.Commit(t, f)); Assert.Equal("KEEP", File.ReadAllText(f)); Assert.False(File.Exists(f + ".bak")); } finally { Directory.Delete(d, true); }
        }
        [Fact]
        public void MissingTempAndDirectoryTempAreRefused()
        {
            var d = Dir(); try { var f = Path.Combine(d, "a.rfa"); File.WriteAllText(f, "KEEP"); Directory.CreateDirectory(Path.Combine(d, "dir.tmp"));
                Assert.NotNull(SafeFileSwap.Commit(Path.Combine(d, "none.tmp"), f)); Assert.NotNull(SafeFileSwap.Commit(Path.Combine(d, "dir.tmp"), f)); Assert.Equal("KEEP", File.ReadAllText(f)); } finally { Directory.Delete(d, true); }
        }
    }

    public class CrashStateSubsetTests
    {
        [Fact]
        public void EveryLeftoverSubsetCommitsAndKeepsThePreviousTarget()
        {
            string[] suffix = { "", ".bak", ".bak.1", ".bak.2", ".bak.2.dropped" };
            for (int mask = 0; mask < 32; mask++)
            {
                var d = Path.Combine(Path.GetTempPath(), "cs-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(d);
                try
                {
                    var target = Path.Combine(d, "a.rfa");
                    for (int i = 0; i < 5; i++) if ((mask & (1 << i)) != 0) File.WriteAllText(target + suffix[i], "OLD" + i);
                    var tmp = Path.Combine(d, "n.tmp"); File.WriteAllText(tmp, "NEW");
                    string err = null;
                    var ex = Record.Exception(() => err = SafeFileSwap.Commit(tmp, target));
                    Assert.Null(ex);
                    Assert.Null(err);
                    Assert.Equal("NEW", File.ReadAllText(target));
                    if ((mask & 1) != 0)   // a previous target existed: its bytes must still be in a backup
                        Assert.True(Directory.GetFiles(d, "a.rfa.bak*").Any(f => File.ReadAllText(f) == "OLD0"), "previous target lost, mask " + mask);
                    Assert.Empty(Directory.GetFiles(d, "*.swap.lock"));
                }
                finally { try { Directory.Delete(d, true); } catch { } }
            }
        }
    }

    public class SoakTests
    {
        [Fact]
        public void TwoHundredCommitsKeepExactlyTheThreePreviousGenerations()
        {
            var d = Path.Combine(Path.GetTempPath(), "soak-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(d);
            try
            {
                var target = Path.Combine(d, "a.rfa");
                for (int i = 1; i <= 200; i++)
                {
                    var tmp = Path.Combine(d, "n" + i + ".tmp"); File.WriteAllText(tmp, "GEN" + i);
                    Assert.Null(SafeFileSwap.Commit(tmp, target));
                    Assert.Equal("GEN" + i, File.ReadAllText(target));
                    if (i >= 2) Assert.Equal("GEN" + (i - 1), File.ReadAllText(target + ".bak"));
                    if (i >= 3) Assert.Equal("GEN" + (i - 2), File.ReadAllText(target + ".bak.1"));
                    if (i >= 4) Assert.Equal("GEN" + (i - 3), File.ReadAllText(target + ".bak.2"));
                    Assert.True(Directory.GetFiles(d).Length <= 4, "extra files at run " + i);
                }
                Assert.Equal(4, Directory.GetFiles(d).Length);
            }
            finally { try { Directory.Delete(d, true); } catch { } }
        }
    }
}
