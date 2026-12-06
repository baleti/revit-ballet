using System;
using System.Collections.Generic;

// What the shared grid sources expect from the add-in they normally live in. Outside Revit there is no log file and no search history.
namespace RevitBallet.Commands
{
    internal static class Log
    {
        public static void Info(string area, string message) { RevitBalletRemote.LauncherLog.Write("[" + area + "] " + message); }
    }

    internal static class PathHelper
    {
        public static string RuntimeDirectory { get { return System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "revit-ballet", "runtime"); } }
    }

    public partial class CustomGUIs
    {
        internal static class SearchQueryHistory
        {
            public static void RecordQuery(string command, string query) { }
            public static List<string> GetQueryHistory(string command) { return new List<string>(); }
        }
    }
}
