using System;
using System.IO;
using System.Text.RegularExpressions;

namespace RevitBallet.Core.Safe
{
    /// <summary>
    /// File-level part of the "never damage the existing file" write path of the DWG-to-detail-family command, without any Revit type so it can be tested anywhere:
    /// validate the output, probe the folder, sweep stale temp files, and swap a verified temp file in with three backup generations.
    /// </summary>
    public static class SafeFileSwap
    {
        public const string TempPrefix = "~dwg2fam-";
        const int MaxDerivedPath = 247;   // the longest name we derive from the target ('.bak.2.dropped', 14 chars) must stay below the classic 260 character limit

        static readonly System.Collections.Generic.HashSet<string> ReservedNames = new System.Collections.Generic.HashSet<string> { "CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9" };
        static readonly Regex FullyQualified = new Regex(@"^([A-Za-z]:[\\/]|\\\\|/)", RegexOptions.Compiled);

        /// <summary>Error text if the output path must be refused (not fully qualified, not a .rfa, too long for the derived backup names, or equal to one of the source drawings), else null. Never throws.</summary>
        public static string ValidateOutput(string rfaPath, params string[] sources)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(rfaPath)) return "no output path given";
                if (!string.Equals(Path.GetExtension(rfaPath), ".rfa", StringComparison.OrdinalIgnoreCase)) return "output must be a .rfa file: " + rfaPath;
                // 'C:foo.rfa' and '\foo.rfa' are 'rooted' but resolve against a current drive/directory: refuse them like relative paths
                if (!FullyQualified.IsMatch(rfaPath)) return "output path must be absolute (a relative path would resolve against Revit's working directory): " + rfaPath;
                string full = Path.GetFullPath(rfaPath);
                if (full.Length + ".bak.2.dropped".Length > MaxDerivedPath) return "output path is too long for the backup file names (limit " + (MaxDerivedPath - 14) + " characters): " + rfaPath;
                if (Directory.Exists(full)) return "output path is an existing folder: " + rfaPath;
                if (ReservedNames.Contains(Path.GetFileNameWithoutExtension(full).TrimEnd(' ', '.').ToUpperInvariant())) return "output file name is a reserved Windows device name: " + rfaPath;
                foreach (var src in sources ?? new string[0])
                    if (!string.IsNullOrEmpty(src) && string.Equals(Path.GetFullPath(src), full, StringComparison.OrdinalIgnoreCase)) return "output path equals the source drawing; refusing to overwrite it";
                return null;
            }
            catch (Exception ex) { return "output path is not usable (" + ex.GetType().Name + "): " + rfaPath; }
        }

        /// <summary>Creates the folder if needed and proves it is writable by creating and deleting a probe file. Error text or null.</summary>
        public static string ProbeFolder(string rfaFullPath)
        {
            try
            {
                var dir = Path.GetDirectoryName(rfaFullPath);
                Directory.CreateDirectory(dir);
                var probe = Path.Combine(dir, TempPrefix + "probe-" + Guid.NewGuid().ToString("N").Substring(0, 6) + ".tmp");
                File.WriteAllText(probe, "x"); File.Delete(probe);
                return null;
            }
            catch (Exception ex) { return "output folder is not writable: " + ex.Message; }
        }

        /// <summary>A fresh temp file name beside the target.</summary>
        public static string NewTempPath(string rfaFullPath) => Path.Combine(Path.GetDirectoryName(rfaFullPath), TempPrefix + Guid.NewGuid().ToString("N").Substring(0, 8) + ".rfa");

        /// <summary>Deletes leftovers of crashed runs: files named "~dwg2fam-*.rfa" (temp families) or "~dwg2fam-probe-*.tmp" (folder probes) older than maxAge. One undeletable file never stops the rest; an unreadable folder is not an error. Returns how many were removed.</summary>
        public static int SweepStaleTemps(string folder, TimeSpan maxAge)
        {
            int n = 0;
            string[] files;
            try { files = Directory.GetFiles(folder, TempPrefix + "*"); } catch { return 0; }
            foreach (var old in files)
            {
                try
                {
                    bool ours = old.EndsWith(".rfa", StringComparison.OrdinalIgnoreCase) || (Path.GetFileName(old).StartsWith(TempPrefix + "probe-", StringComparison.Ordinal) && old.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase));
                    if (ours && DateTime.UtcNow - File.GetLastWriteTimeUtc(old) > maxAge) { ForceDelete(old); n++; }
                }
                catch { }
            }
            return n;
        }

        /// <summary>Deletes one of OUR OWN files, clearing a read-only attribute first (only ever used on temp and backup files we created).</summary>
        static void ForceDelete(string path)
        {
            try { var a = File.GetAttributes(path); if ((a & FileAttributes.ReadOnly) != 0) File.SetAttributes(path, a & ~FileAttributes.ReadOnly); } catch { }
            File.Delete(path);
        }

        /// <summary>
        /// A process killed in the middle of a backup rotation can leave '&lt;target&gt;.bak.2.dropped' (the oldest generation, moved aside) and/or a gap in the chain.
        /// Called before every swap: first a gap at the front is closed (the newest backup goes back to .bak), then the dropped oldest generation is put back into .bak.2 when
        /// that slot is free, otherwise it is deleted. Never overwrites an existing file.
        /// </summary>
        public static void RecoverLeftover(string target)
        {
            string b0 = target + ".bak", b1 = target + ".bak.1", b2 = target + ".bak.2", dropped = b2 + ".dropped";
            try
            {
                // rotation died after moving .bak away and before the replace: shift the younger generations back to the front
                if (!File.Exists(b0) && File.Exists(b1)) { File.Move(b1, b0); if (!File.Exists(b1) && File.Exists(b2)) File.Move(b2, b1); }
                if (File.Exists(dropped))
                {
                    if (!File.Exists(b2)) File.Move(dropped, b2); else ForceDelete(dropped);
                }
            }
            catch { }
        }

        /// <summary>
        /// Undo after a swap that failed: when File.Replace died after it had already renamed the target to the .bak name, the target is missing and .bak holds it: put it back first,
        /// then undo the backup rotation. Public for tests.
        /// </summary>
        public static void UndoFailedSwap(string target, bool movedB1ToB2, bool movedB0ToB1, string dropped)
        {
            string b0 = target + ".bak", b1 = target + ".bak.1", b2 = target + ".bak.2";
            try { if (!File.Exists(target) && File.Exists(b0)) File.Move(b0, target); } catch { }                 // Replace renamed target -> .bak and then failed
            try { if (movedB0ToB1 && File.Exists(b1) && !File.Exists(b0)) File.Move(b1, b0); } catch { }
            try { if (movedB1ToB2 && File.Exists(b2) && !File.Exists(b1)) File.Move(b2, b1); } catch { }
            try { if (dropped != null && File.Exists(dropped) && !File.Exists(b2)) File.Move(dropped, b2); } catch { }
        }

        /// <summary>
        /// Puts the verified temp file in place of the target. An existing target is kept as .bak with two older generations (.bak.1, .bak.2; the oldest is dropped).
        /// Another process swapping the same target at the same time is refused (lock file). On any failure the rotation is undone and the target is left as it was.
        /// Returns null on success, else the error text.
        /// </summary>
        public static string Commit(string tmp, string target)
        {
            FileStream gate = null;
            try
            {
                if (!File.Exists(tmp)) return "the verified temp file is missing: " + tmp;
                if (string.Equals(Path.GetFullPath(tmp), Path.GetFullPath(target), StringComparison.OrdinalIgnoreCase)) return "the temp file and the target are the same path; refusing to swap a file with itself";
                if (new FileInfo(tmp).Length == 0) return "the verified temp file is empty; refusing to replace the target with it";
                try { gate = new FileStream(target + ".swap.lock", FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None, 1, FileOptions.DeleteOnClose); }
                catch (IOException) { return "another process is writing this family right now; try again in a moment"; }
                RecoverLeftover(target);
                if (!File.Exists(target)) { File.Move(tmp, target); return null; }
                string b0 = target + ".bak", b1 = target + ".bak.1", b2 = target + ".bak.2";
                string dropped = null; bool m1 = false, m0 = false;
                try
                {
                    if (File.Exists(b0))
                    {
                        if (File.Exists(b2)) { dropped = b2 + ".dropped"; if (File.Exists(dropped)) ForceDelete(dropped); File.Move(b2, dropped); }
                        if (File.Exists(b1)) { File.Move(b1, b2); m1 = true; }
                        File.Move(b0, b1); m0 = true;
                    }
                    File.Replace(tmp, target, b0, true);
                    if (dropped != null) try { ForceDelete(dropped); } catch { }
                    return null;
                }
                catch (Exception ex)
                {
                    UndoFailedSwap(target, m1, m0, dropped);
                    return "could not swap the new file in, target and backups left as they were: " + ex.Message;
                }
            }
            catch (Exception ex) { return "could not write the target: " + ex.Message; }
            finally { try { gate?.Dispose(); } catch { } }
        }
    }
}
