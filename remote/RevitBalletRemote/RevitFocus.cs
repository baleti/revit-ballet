using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;

namespace RevitBalletRemote
{
    /// <summary>What Windows says about the foreground window: is it Revit's main window, and which Revit.</summary>
    internal static class RevitFocus
    {
        private static readonly Dictionary<uint, bool> isRevit = new Dictionary<uint, bool>();

        /// <summary>The pid of Revit when its MAIN window (title "Autodesk Revit ...") is the foreground window, else 0. A dialog, a family editor or another
        /// application never counts, so the hotkeys cannot swallow keys while you type somewhere else or answer a Revit dialog.</summary>
        public static int ForegroundRevitPid(out IntPtr hwnd)
        {
            hwnd = Native.GetForegroundWindow();
            if (hwnd == IntPtr.Zero) return 0;
            uint pid; Native.GetWindowThreadProcessId(hwnd, out pid);
            if (pid == 0 || !IsRevitProcess(pid)) return 0;
            var sb = new StringBuilder(256);
            Native.GetWindowText(hwnd, sb, sb.Capacity);
            return sb.ToString().StartsWith("Autodesk Revit", StringComparison.Ordinal) ? (int)pid : 0;
        }

        private static bool IsRevitProcess(uint pid)
        {
            lock (isRevit)
            {
                bool known;
                if (isRevit.TryGetValue(pid, out known)) return known;
                bool yes = false;
                try { using (var p = Process.GetProcessById((int)pid)) yes = string.Equals(p.ProcessName, "Revit", StringComparison.OrdinalIgnoreCase); } catch (Exception) { }
                if (isRevit.Count > 200) isRevit.Clear();
                isRevit[pid] = yes;
                return yes;
            }
        }
    }
}
