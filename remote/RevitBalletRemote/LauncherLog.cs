using System;
using System.IO;

namespace RevitBalletRemote
{
    /// <summary>A small text log (%LOCALAPPDATA%\revit-ballet\launcher.log, trimmed at 256 KB) so "the key did nothing" can be diagnosed afterwards.</summary>
    internal static class LauncherLog
    {
        private static readonly object sync = new object();
        private static string Path_ { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "revit-ballet", "launcher.log"); } }

        public static string PathOf { get { return Path_; } }

        public static void Write(string message)
        {
            try
            {
                lock (sync)
                {
                    var path = Path_;
                    Directory.CreateDirectory(Path.GetDirectoryName(path));
                    var fi = new FileInfo(path);
                    if (fi.Exists && fi.Length > 256 * 1024) File.Delete(path);
                    File.AppendAllText(path, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + "  " + message + Environment.NewLine);
                }
            }
            catch (Exception) { /* logging must never hurt */ }
        }
    }
}
