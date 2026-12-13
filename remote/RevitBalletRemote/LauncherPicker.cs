using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Forms.Integration;
using System.Windows.Interop;
using System.Windows.Threading;
using RevitBallet.Commands.GridUi;
using RevitBallet.Core.Grid;
using RevitBallet.Core.Remote;

namespace RevitBalletRemote
{
    /// <summary>
    /// The launcher's windows: the very same grid window as the DataGrid in Revit (flat search line, no window frame, counts on the bottom line),
    /// in Revit's theme (or Windows' when no Revit is known). One window at a time; pressing a key again while it is open closes it.
    /// </summary>
    internal sealed class LauncherPicker
    {
        private GridWindow current;

        public event Action<RemoteRow> Invoked;

        /// <summary>Palette for a target Revit: its own theme as the agent reports it; Windows' apps theme when there is none.</summary>
        public static GridTheme ThemeFor(string revitTheme)
        {
            return string.IsNullOrEmpty(revitTheme) ? GridTheme.ForWindows() : GridTheme.ForRevitTheme(revitTheme);
        }

        /// <summary>Builds one window off-screen and closes it, so the first real one does not pay for loading WPF and JIT-compiling the grid.</summary>
        public void Prewarm()
        {
            try
            {
                var rows = new List<Dictionary<string, object>> { new Dictionary<string, object> { ["command"] = "x", ["input"] = "", ["output"] = "" } };
                var win = new GridWindow(new GridSession(rows, new[] { "command", "input", "output" }, null, "__id__"), GridTheme.ForWindows(), "", "")
                { ShowInTaskbar = false, ShowActivated = false, WindowStartupLocation = WindowStartupLocation.Manual, Left = -32000, Top = -32000, Width = 300, Height = 200 };
                win.Show();
                win.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
                win.Close();
            }
            catch (Exception) { /* only an optimisation */ }
        }

        public bool Visible { get { return current != null; } }
        public void Close() { if (current != null) current.Close(); }

        private static Dictionary<string, object> Entry(RemoteRow r, params string[] fields)
        {
            var e = new Dictionary<string, object>();
            foreach (var f in fields) { object v; e[f] = r.Fields.TryGetValue(f, out v) ? v : ""; }
            return e;
        }

        /// <summary>One list: pick a command, Enter runs it. The instance column appears only when more than one Revit is listed.</summary>
        public void ShowSingle(string heading, List<RemoteRow> rows, string note, GridTheme theme)
        {
            bool several = rows.Select(r => (string)r.Fields[RemoteRows.FieldInstance]).Distinct().Count() > 1;
            var cols = new List<string> { RemoteRows.FieldCommand, RemoteRows.FieldInput, RemoteRows.FieldOutput };
            if (several) cols.Add(RemoteRows.FieldInstance);
            var entries = new List<Dictionary<string, object>>();
            var byEntry = new Dictionary<object, RemoteRow>(new RefEq());
            foreach (var r in rows) { var e = Entry(r, cols.ToArray()); entries.Add(e); byEntry[e] = r; }
            // empty columns (a Revit command has no input/output) only waste room
            cols = cols.Where(c => c == RemoteRows.FieldCommand || entries.Any(e => !string.IsNullOrEmpty((string)e[c]))).ToList();
            var session = new GridSession(entries, cols, null, "__id__");
            var win = Open(session, theme, heading, note);
            win.Closed += (s, e) =>
            {
                current = null;
                LauncherLog.Write("window closed, accepted=" + win.WasAccepted + ", selected=" + session.SelectedEntries().Count + ", view=" + session.View.Count);
                if (!win.WasAccepted) return;
                var picked = session.SelectedEntries().FirstOrDefault() ?? (session.View.Count > 0 ? session.View[0] : null);
                RemoteRow row;
                if (picked != null && byEntry.TryGetValue(picked, out row)) { LauncherLog.Write("invoke " + row.Command + " port " + row.Port); Raise(row); }
                else LauncherLog.Write("accepted but no row resolved");
            };
            win.Show();
            Foreground(win);
        }

        /// <summary>Two lists side by side: commands on the left, the Revit instances that can run them on the right. Enter runs the selected command in every selected instance.</summary>
        public void ShowNetwork(string heading, List<RemoteRow> commandRows, List<LocalAgent.Instance> instances, int preselectPid, string note, GridTheme theme,
            Func<RemoteRow, LocalAgent.Instance, RemoteRow> retarget)
        {
            var cols = new List<string> { RemoteRows.FieldCommand, RemoteRows.FieldInput, RemoteRows.FieldOutput };
            var entries = new List<Dictionary<string, object>>();
            var byEntry = new Dictionary<object, RemoteRow>(new RefEq());
            foreach (var r in commandRows) { var e = Entry(r, cols.ToArray()); entries.Add(e); byEntry[e] = r; }
            cols = cols.Where(c => c == RemoteRows.FieldCommand || entries.Any(e => !string.IsNullOrEmpty((string)e[c]))).ToList();

            var icols = new List<string> { "instance", "state" };
            var ientries = new List<Dictionary<string, object>>();
            var byInstance = new Dictionary<object, LocalAgent.Instance>(new RefEq());
            var preselect = new List<int>();
            foreach (var inst in instances)
            {
                var e = new Dictionary<string, object> { ["instance"] = inst.Label, ["state"] = string.IsNullOrEmpty(inst.Dialog) ? inst.State : "dialog: " + inst.Dialog };
                if (inst.Pid == preselectPid) preselect.Add(ientries.Count);
                ientries.Add(e); byInstance[e] = inst;
            }
            icols = icols.Where(c => c == "instance" || ientries.Any(e => !string.IsNullOrEmpty((string)e[c]))).ToList();

            var session = new GridSession(entries, cols, null, "__id__");
            var side = new GridSession(ientries, icols, null, "__id__");
            if (preselect.Count > 0) side.SelectInitial(preselect);
            var win = Open(session, theme, heading, note);
            LauncherLog.Write("network window: " + entries.Count + " commands, " + ientries.Count + " instances");
            win.AddSidePane(side, "instances");
            win.Closed += (s, e) =>
            {
                current = null;
                if (!win.WasAccepted) return;
                var cmd = session.SelectedEntries().FirstOrDefault() ?? (session.View.Count > 0 ? session.View[0] : null);
                RemoteRow row;
                if (cmd == null || !byEntry.TryGetValue(cmd, out row)) return;
                var chosen = side.SelectedEntries().Select(x => { LocalAgent.Instance i; return byInstance.TryGetValue(x, out i) ? i : null; }).Where(i => i != null).ToList();
                foreach (var inst in chosen) Raise(retarget(row, inst));
            };
            win.Show();
            LauncherLog.Write("network window shown");
            Foreground(win);
        }

        private GridWindow Open(GridSession session, GridTheme theme, string heading, string note)
        {
            if (current != null) { try { current.Close(); } catch (Exception) { } }
            var win = new GridWindow(session, theme, "", "") { ShowInTaskbar = false, Note = note };
            win.Title = heading;
            ElementHost.EnableModelessKeyboardInterop(win);          // WPF keys inside the WinForms message loop of the tray program
            win.SourceInitialized += (s, e) =>
            {
                var screen = System.Windows.Forms.Screen.FromPoint(System.Windows.Forms.Cursor.Position);
                win.PlaceOn(screen.WorkingArea, false);
            };
            win.Activated += (s, e) => LauncherLog.Write("window activated");
            win.Deactivated += (s, e) => LauncherLog.Write("window deactivated");
            win.PreviewKeyDown += (s, e) => LauncherLog.Write("key " + e.Key);
            win.PreviewTextInput += (s, e) => LauncherLog.Write("text " + e.Text);
            current = win;
            return win;
        }

        /// <summary>SetForegroundWindow is refused while another process owns the foreground; sharing the input queue of the foreground thread lifts that.</summary>
        private static void TakeForeground(IntPtr h)
        {
            var fg = Native.GetForegroundWindow();
            uint pid; uint fgThread = fg == IntPtr.Zero ? 0 : Native.GetWindowThreadProcessId(fg, out pid);
            uint me = Native.GetCurrentThreadId();
            bool attached = fgThread != 0 && fgThread != me && Native.AttachThreadInput(me, fgThread, true);
            try { Native.BringWindowToTop(h); Native.SetForegroundWindow(h); }
            finally { if (attached) Native.AttachThreadInput(me, fgThread, false); }
        }

        private static void Foreground(GridWindow win)
        {
            win.Topmost = true;
            win.Activate();
            TakeForeground(win.Handle);
            win.FocusSearch();
            // Windows sometimes refuses the first attempt (the key that opened us was seen by a hook, not delivered to us): try again until we really are in front
            int tries = 0;
            var retry = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(80) };
            retry.Tick += (s, e) =>
            {
                if (Native.GetForegroundWindow() == win.Handle || ++tries > 8) { retry.Stop(); return; }
                TakeForeground(win.Handle); win.FocusSearch();
            };
            retry.Start();
            var t = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(600) };
            t.Tick += (s, e) => { t.Stop(); LauncherLog.Write("focus: active=" + win.IsActive + " kbfocus=" + System.Windows.Input.Keyboard.FocusedElement + " fg=" + (Native.GetForegroundWindow() == win.Handle)); };
            t.Start();
            win.Dispatcher.BeginInvoke((Action)(() => { win.Topmost = false; }), DispatcherPriority.ApplicationIdle);
        }

        private void Raise(RemoteRow row) { var h = Invoked; if (h != null) h(row); }

        private sealed class RefEq : IEqualityComparer<object>
        {
            public new bool Equals(object x, object y) { return ReferenceEquals(x, y); }
            public int GetHashCode(object o) { return System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(o); }
        }
    }
}
