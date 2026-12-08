using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Windows.Forms;

namespace RevitBalletRemote
{
    internal static class Program
    {
        /// <summary>
        /// RevitBalletRemote.exe [--show]
        /// Runs in the tray, owns the global hotkey (default Win+`, change "hotkey" in %APPDATA%\revit-ballet\remote.json) and shows the picker.
        /// A second start does not run a second copy: with --show it asks the first one to open the picker.
        /// </summary>
        [STAThread]
        private static void Main(string[] args)
        {
            if (Array.IndexOf(args, "--child") >= 0) { RunPicker(args); return; }
            Supervise(args);
        }

        /// <summary>
        /// Recovery: the picker runs in a child process and this thin parent restarts it if it dies abnormally. 2026-12-07 the whole process was
        /// killed by a NullReferenceException inside the .NET UI Automation focus tracker (a native WinEvent callback no try/catch of ours can see)
        /// and Win+` stayed dead until someone noticed. After 3 crashes within 5 minutes the child starts with --no-uia (focus tracking off,
        /// the hotkey keeps working with the weaker text-field detection).
        /// </summary>
        private static void Supervise(string[] args)
        {
            bool show = Array.IndexOf(args, "--show") >= 0;
            bool first;
            using (var sup = new Mutex(true, @"Local\RevitBalletRemote.supervisor", out first))
            {
                if (!first)
                {
                    if (show) using (var ev = new EventWaitHandle(false, EventResetMode.AutoReset, @"Local\RevitBalletRemote.show")) ev.Set();
                    return;
                }
                var crashes = new List<DateTime>();
                string exe = Process.GetCurrentProcess().MainModule.FileName;
                while (true)
                {
                    bool noUia = crashes.Count >= 3;
                    var psi = new ProcessStartInfo(exe, "--child" + (show ? " --show" : "") + (noUia ? " --no-uia" : "")) { UseShellExecute = false };
                    int code;
                    try
                    {
                        using (var child = Process.Start(psi)) { child.WaitForExit(); code = child.ExitCode; }
                    }
                    catch (Exception ex) { LauncherLog.Write("supervisor: cannot start picker: " + ex.Message); code = -1; }
                    if (code == 0) return; // tray Exit
                    LauncherLog.Write("supervisor: picker exited with code " + code + ", restarting");
                    var now = DateTime.UtcNow;
                    crashes.Add(now);
                    crashes.RemoveAll(t => (now - t).TotalMinutes > 5);
                    show = false;
                    Thread.Sleep(crashes.Count > 6 ? 30000 : 1500);
                }
            }
        }

        /// <summary>True when UI Automation focus tracking was disabled by the supervisor after repeated crashes.</summary>
        internal static bool NoUia;

        private static void RunPicker(string[] args)
        {
            bool show = Array.IndexOf(args, "--show") >= 0;
            NoUia = Array.IndexOf(args, "--no-uia") >= 0;
            AppDomain.CurrentDomain.UnhandledException += (s, e) => LauncherLog.Write("UNHANDLED " + (e.ExceptionObject as Exception));
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += (s, e) => LauncherLog.Write("ThreadException (continuing): " + e.Exception);
            bool first;
            using (var mutex = new Mutex(true, @"Local\RevitBalletRemote", out first))
            using (var showEvent = new EventWaitHandle(false, EventResetMode.AutoReset, @"Local\RevitBalletRemote.show"))
            {
                if (!first)
                {
                    if (show) showEvent.Set();
                    return;
                }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                var app = new TrayApp(show);
                var watcher = new Thread(() => { while (true) { showEvent.WaitOne(); app.Show(); } }) { IsBackground = true, Name = "show-requests" };
                watcher.Start();
                Application.Run(app);
            }
        }
    }
}
