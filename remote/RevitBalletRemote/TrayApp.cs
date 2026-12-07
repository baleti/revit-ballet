using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using Newtonsoft.Json.Linq;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using Timer = System.Windows.Forms.Timer;
using RevitBallet.Core.Remote;

namespace RevitBalletRemote
{
    /// <summary>Tray icon + global hotkey + the picker. Runs for the whole Windows session (started by the installer's opt-in Run entry).</summary>
    internal sealed class TrayApp : ApplicationContext
    {
        private readonly NotifyIcon icon = new NotifyIcon();
        private readonly HotkeyWindow hotkey = new HotkeyWindow();
        private readonly HotkeyWindow altBacktick = new HotkeyWindow(), altQ = new HotkeyWindow(), ctrlAltBacktick = new HotkeyWindow(), ctrlAltQ = new HotkeyWindow();   // global: Revit commands / Revit Ballet commands, wherever you are
        private KeyGate gate;                                  // only while Revit is in focus: ` and Q`
        private readonly Timer focusWatch = new Timer { Interval = 700 };
        private int lastRevitPid;                              // the Revit that was in focus last: where a global hotkey goes
        private readonly RemoteService service = new RemoteService();
        private readonly LauncherPicker picker = new LauncherPicker();
        private readonly Control ui = new Control();            // lives on the UI thread, so background tasks can BeginInvoke back

        public TrayApp(bool showAtStart)
        {
            ui.CreateControl(); var _ = ui.Handle;
            picker.Invoked += OnInvoked;

            icon.Icon = LoadIcon();
            icon.Text = "Revit Ballet - remote commands";
            var menu = new ContextMenuStrip();
            menu.Items.Add("Open command picker", null, (s, e) => TogglePicker(true));
            menu.Items.Add("Settings...", null, (s, e) => { using (var f = new SettingsForm()) f.ShowDialog(); });
            menu.Items.Add("Edit remote.json", null, (s, e) => EditConfig());
            menu.Items.Add("Show recent messages (log)", null, (s, e) => { try { Process.Start(new ProcessStartInfo("notepad.exe", "\"" + LauncherLog.PathOf + "\"") { UseShellExecute = true }); } catch (Exception) { } });
            menu.Items.Add("Quit", null, (s, e) => Exit());
            icon.ContextMenuStrip = menu;
            icon.MouseClick += (s, e) => { if (e.Button == MouseButtons.Left) TogglePicker(true); };
            icon.Visible = true;

            hotkey.Pressed += () => TogglePicker(false);
            HotkeySpec spec;
            if (!HotkeySpec.TryParse(service.Config.Hotkey, out spec)) { Notify("Remote commands", "\"" + service.Config.Hotkey + "\" in remote.json is not a hotkey; using Win+`.", ToolTipIcon.Warning); HotkeySpec.TryParse("Win+`", out spec); }
            if (!hotkey.Register(spec))
                Notify("Remote commands", "Could not register " + spec + ": " + hotkey.Error + ". The tray icon still opens the picker; change \"hotkey\" in remote.json.", ToolTipIcon.Warning);

            altBacktick.Pressed += () => ShowKind(PickerKind.RevitCommands, 0);
            altQ.Pressed += () => ShowKind(PickerKind.AddinCommands, 0);
            ctrlAltBacktick.Pressed += () => ShowNetwork(PickerKind.RevitCommands);
            ctrlAltQ.Pressed += () => ShowNetwork(PickerKind.AddinCommands);
            RegisterGlobal(altBacktick, "Alt+`");
            RegisterGlobal(altQ, "Alt+Q");
            RegisterGlobal(ctrlAltBacktick, "Ctrl+Alt+`");
            RegisterGlobal(ctrlAltQ, "Ctrl+Alt+Q");

            if (service.KeyHook)
            {
                ShortcutTable table = null;
                if (service.Shortcuts) { try { table = ShortcutTable.LoadEmbedded(); } catch (Exception ex) { LauncherLog.Write("shortcut table failed: " + ex.Message); } }
                TextFocus.Start();
                gate = new KeyGate(ui, table);
                LauncherLog.Write("shortcut table: " + (table == null ? 0 : table.Count) + " sequences");
                gate.ShortcutTriggered += RunShortcut;
                LauncherLog.Write("key hook " + (gate.Error ?? "installed"));
                gate.Triggered += ShowKind;
                if (gate.Error != null) Notify("Remote commands", gate.Error + ". The Alt hotkeys and the tray icon still work.", ToolTipIcon.Warning);
            }
            focusWatch.Tick += (s, e) => { IntPtr h; int pid = RevitFocus.ForegroundRevitPid(out h); if (pid != 0) lastRevitPid = pid; };
            focusWatch.Start();

            var warm = new Timer { Interval = 1500 };
            warm.Tick += (s, e) => { warm.Stop(); warm.Dispose(); picker.Prewarm(); };
            warm.Start();

            if (showAtStart) TogglePicker(true);
        }

        private void RegisterGlobal(HotkeyWindow window, string text)
        {
            HotkeySpec spec;
            bool ok = HotkeySpec.TryParse(text, out spec) && window.Register(spec);
            LauncherLog.Write("hotkey " + text + (ok ? " registered (mods " + spec.Modifiers + ")" : " NOT registered: " + window.Error));
            if (!ok)
                Notify("Remote commands", "Could not register " + text + (window.Error == null ? "" : ": " + window.Error) + ". The key works only while Revit is in focus.", ToolTipIcon.Warning);
        }

        /// <summary>One list for one Revit: the one in focus (pid from the key hook) or the one that was in focus last (global hotkey).</summary>
        private void ShowKind(PickerKind kind, int pid)
        {
            LauncherLog.Write("picker " + kind + " requested (revit pid " + pid + ")");
            if (picker.Visible) { picker.Close(); return; }             // the same key again closes it
            if (pid == 0) pid = lastRevitPid;
            else lastRevitPid = pid;
            string heading = kind == PickerKind.RevitCommands ? "Revit commands" : "Revit Ballet commands";
            Background("list " + heading, () =>
            {
                string problem;
                var found = LocalAgent.Discover(out problem);
                var pick = found.Where(i => i.Pid == pid).ToList();
                if (pick.Count == 0) pick = found;                       // that Revit is gone or unknown: every instance, the instance column tells them apart
                var rows = new List<RemoteRow>(); var notes = new List<string>();
                if (found.Count == 0) notes.Add(problem ?? NoRevit);
                foreach (var inst in pick)
                {
                    try
                    {
                        rows.AddRange(kind == PickerKind.RevitCommands ? LocalAgent.RevitRows(inst) : LocalAgent.AddinRows(inst));
                        AddStateNote(notes, inst);
                    }
                    catch (Exception ex) { notes.Add(inst.Label + ": " + ex.Message); }
                }
                string theme = pick.Select(i => i.Theme).FirstOrDefault(t => !string.IsNullOrEmpty(t));
                ui.BeginInvoke((Action)(() => Safely("show " + heading, () => Present(heading, rows, string.Join("   ", notes), LauncherPicker.ThemeFor(theme)))));
            });
        }

        /// <summary>Gathers a list off the UI thread; a failure is logged and shown, never lost.</summary>
        private void Background(string what, Action work)
        {
            Task.Run(() =>
            {
                try { work(); }
                catch (Exception ex) { LauncherLog.Write(what + " failed: " + ex); ui.BeginInvoke((Action)(() => Notify("Revit Ballet launcher", what + " failed: " + ex.Message, ToolTipIcon.Error))); }
            });
        }

        /// <summary>Runs UI work and, if it throws, logs it and tells the user instead of leaving a key that "did nothing".</summary>
        private void Safely(string what, Action action)
        {
            try { action(); }
            catch (Exception ex) { LauncherLog.Write(what + " failed: " + ex); Notify("Revit Ballet launcher", what + " failed: " + ex.Message, ToolTipIcon.Error); }
        }

        private const string NoRevit = "no Revit with Revit Ballet is running here (is the add-in loaded? An unsigned add-in needs \"Always Load\" at Revit's first start)";

        private static void AddStateNote(List<string> notes, LocalAgent.Instance inst)
        {
            if (!string.IsNullOrEmpty(inst.Dialog)) notes.Add("Revit " + inst.Pid + " shows the dialog \"" + inst.Dialog + "\": close it first");
            else if (inst.State == "busy") notes.Add("Revit " + inst.Pid + " is busy: a command waits until it is free");
        }

        private void Present(string heading, List<RemoteRow> rows, string note, RevitBallet.Commands.GridUi.GridTheme theme)
        {
            if (rows.Count == 0) { Notify(heading, note.Length > 0 ? note : "nothing to list", ToolTipIcon.Warning); return; }
            picker.ShowSingle(heading, rows, note, theme);
        }

        /// <summary>Ctrl+Alt+`/Q: commands on the left, every open Revit on the right; Enter runs the command in each selected instance.
        /// For Q only the commands made for several instances (their names end in InNetwork) are listed.</summary>
        private void ShowNetwork(PickerKind kind)
        {
            LauncherLog.Write("network picker " + kind + " requested");
            if (picker.Visible) { picker.Close(); return; }
            int focused = lastRevitPid;
            Background("list network commands", () =>
            {
                string problem;
                var found = LocalAgent.Discover(out problem);
                if (found.Count == 0) { ui.BeginInvoke((Action)(() => Notify("Commands across Revits", problem ?? NoRevit, ToolTipIcon.Warning))); return; }
                var notes = new List<string>();
                var inst = found.FirstOrDefault(i => i.Pid == focused) ?? found[0];     // the command list comes from one Revit; every Revit of this version runs the same add-in
                List<RemoteRow> rows = new List<RemoteRow>();
                try
                {
                    rows = kind == PickerKind.RevitCommands ? LocalAgent.RevitRows(inst) : LocalAgent.AddinRows(inst).Where(r => r.Command.EndsWith("InNetwork", StringComparison.OrdinalIgnoreCase)).ToList();
                }
                catch (Exception ex) { notes.Add(inst.Label + ": " + ex.Message); }
                foreach (var i in found) AddStateNote(notes, i);
                LauncherLog.Write("network: " + found.Count + " instance(s), " + rows.Count + " command(s) from " + inst.Label);
                string theme = inst.Theme;
                string heading = kind == PickerKind.RevitCommands ? "Revit commands in several Revits" : "Revit Ballet commands across Revits";
                ui.BeginInvoke((Action)(() => Safely("show " + heading, () =>
                {
                    if (rows.Count == 0) { Notify(heading, notes.Count > 0 ? string.Join("   ", notes) : "no such commands", ToolTipIcon.Warning); return; }
                    picker.ShowNetwork(heading, rows, found, focused, string.Join("   ", notes), LauncherPicker.ThemeFor(theme), Retarget);
                })));
            });
        }

        /// <summary>The same command, aimed at another Revit instance.</summary>
        private static RemoteRow Retarget(RemoteRow row, LocalAgent.Instance inst)
        {
            var copy = new RemoteRow { Id = "local|" + inst.Port + "|" + row.Command, Preview = row.Preview, Target = "local", Port = inst.Port, Command = row.Command };
            foreach (var kv in row.Fields) copy.Fields[kv.Key] = kv.Value;
            copy.Fields[RemoteRows.FieldInstance] = inst.Label; copy.Fields[RemoteRows.FieldPid] = inst.Pid.ToString(); copy.Fields[RemoteRows.FieldYear] = inst.Year.ToString();
            return copy;
        }

        /// <summary>Another start of the program asked this one to open the picker.</summary>
        public void Show() { ui.BeginInvoke((Action)(() => TogglePicker(true))); }

        /// <summary>Win+` and the tray icon: Revit Ballet's commands in every Revit on every configured target (this machine and the ssh ones in remote.json).</summary>
        private void TogglePicker(bool forceOpen)
        {
            if (!forceOpen && picker.Visible) { picker.Close(); return; }
            Background("list all commands", () =>
            {
                var snap = service.Refresh();
                string note = snap.Errors.Count == 0 ? "" : snap.Errors.Count + " target(s) unreachable: " + snap.Errors[0];
                string theme = snap.Rows.Count == 0 ? null : LocalAgent.Discover(out _).Select(i => i.Theme).FirstOrDefault(t => !string.IsNullOrEmpty(t));
                ui.BeginInvoke((Action)(() => Present("Revit Ballet commands", snap.Rows, note, LauncherPicker.ThemeFor(theme))));
            });
        }

        private void OnInvoked(RemoteRow row)
        {
            if (row.Target == "local") { InvokeLocal(row); return; }
            Notify(row.Preview + " (" + row.Fields["instance"] + ")", "running...", ToolTipIcon.Info);
            Task.Run(() => service.Invoke(row)).ContinueWith(t =>
            {
                string word, detail;
                if (t.Exception != null) { word = "failed"; detail = t.Exception.GetBaseException().Message; }
                else RemoteOutcome.Describe(t.Result, out word, out detail);
                ui.BeginInvoke((Action)(() => Notify(row.Preview + " (" + row.Fields["instance"] + "): " + word, detail.Length > 250 ? detail.Substring(0, 247) + "..." : detail,
                    word == "done" || word == "cancelled" ? ToolTipIcon.Info : ToolTipIcon.Error)));
            });
        }

        /// <summary>Runs a command in a Revit on this machine without ever blocking: refuse while a dialog blocks Revit, hand Revit the focus back, submit, then watch
        /// the job and tell only what went wrong (a quiet success is the normal case for a hotkey).</summary>
        private void InvokeLocal(RemoteRow row)
        {
            LauncherLog.Write("InvokeLocal " + row.Command + " port " + row.Port);
            int pid = 0; int.TryParse(row.Fields.ContainsKey("pid") ? (string)row.Fields["pid"] : "0", out pid);
            Task.Run(() =>
            {
                string what = row.Preview;
                try
                {
                    var info = LocalAgent.Get(row.Port, "/v1/info");
                    var dlg = info == null || info["ui"] == null ? null : info["ui"]["modalDialog"] as JObject;
                    if (dlg != null) { Tell(what, "Revit is showing the dialog \"" + (string)dlg["title"] + "\". Close it, then run the command again.", ToolTipIcon.Warning); return; }
                    ui.BeginInvoke((Action)(() => FocusRevit(pid)));
                    var job = LocalAgent.Submit(row);
                    LauncherLog.Write("submitted: " + job.ToString(Newtonsoft.Json.Formatting.None));
                    var err = job["error"] as JObject;
                    string id = (string)job["id"];
                    if (id == null) { Tell(what, err == null ? "Revit did not accept the command" : (string)err["message"], ToolTipIcon.Error); return; }
                    WatchJob(row, id, what);
                }
                catch (Exception ex) { Tell(what, "cannot reach Revit: " + ex.Message, ToolTipIcon.Error); }
            });
        }

        private readonly Dictionary<int, LocalAgent.Instance> instanceByPid = new Dictionary<int, LocalAgent.Instance>();
        private int instancesAt;

        /// <summary>A key sequence from the shortcut table: run that command in the Revit the keys were typed into.</summary>
        private void RunShortcut(Shortcut sc, int pid)
        {
            Background("shortcut " + sc.Sequence, () =>
            {
                LocalAgent.Instance inst;
                bool fresh = unchecked(Environment.TickCount - instancesAt) < 5000;
                if (!fresh || !instanceByPid.TryGetValue(pid, out inst))
                {
                    string problem; instanceByPid.Clear();
                    foreach (var i in LocalAgent.Discover(out problem)) instanceByPid[i.Pid] = i;
                    instancesAt = Environment.TickCount;
                    if (!instanceByPid.TryGetValue(pid, out inst)) { Tell(sc.Sequence, "Revit " + pid + " has no Revit Ballet agent (is the add-in loaded?)", ToolTipIcon.Warning); return; }
                }
                var row = new RemoteRow { Id = "shortcut|" + sc.Sequence, Preview = sc.Command, Target = "local", Port = inst.Port, Command = sc.Command };
                row.Fields["kind"] = sc.Revit ? "revit" : "addin";
                row.Fields[RemoteRows.FieldInstance] = inst.Label; row.Fields[RemoteRows.FieldPid] = inst.Pid.ToString();
                InvokeLocal(row);
            });
        }

        private void WatchJob(RemoteRow row, string id, string what)
        {
            int failures = 0; var started = Stopwatch.StartNew(); bool toldQueued = false;
            while (true)
            {
                JObject job;
                try { job = LocalAgent.Job(row.Port, id); failures = 0; }
                catch (Exception) { if (++failures >= 5) { Tell(what, "lost contact with Revit while the command was running", ToolTipIcon.Error); return; } System.Threading.Thread.Sleep(1000); continue; }
                string state = (string)job["state"];
                if (state == "queued" || state == "compiling" || state == "running")
                {
                    // A dialog open while the job runs is normal here: the person who picked the command is at the keyboard and the command often shows
                    // its own window (grids, prompts). Only agent clients that cannot see the screen need the "blocked by a dialog" report, so no toast for it.
                    if (!toldQueued && state == "queued" && started.ElapsedMilliseconds > 3000)
                    { toldQueued = true; Tell(what, "waiting: Revit is busy with another job", ToolTipIcon.Info); }
                    System.Threading.Thread.Sleep(400);
                    continue;
                }
                string word, detail;
                RemoteOutcome.Describe(job, out word, out detail);
                if (word != "done" && word != "cancelled") Tell(what, word + (detail.Length > 0 ? ": " + detail : ""), ToolTipIcon.Error);
                return;
            }
        }

        private void Tell(string title, string text, ToolTipIcon kind)
        {
            ui.BeginInvoke((Action)(() => Notify(title, text.Length > 250 ? text.Substring(0, 247) + "..." : text, kind)));
        }

        /// <summary>Back to Revit's window, so the posted command runs in the application the user is looking at.</summary>
        private static void FocusRevit(int pid)
        {
            try { if (pid != 0) using (var p = Process.GetProcessById(pid)) if (p.MainWindowHandle != IntPtr.Zero) Native.SetForegroundWindow(p.MainWindowHandle); } catch (Exception) { }
        }

        private void Notify(string title, string text, ToolTipIcon kind)
        {
            LauncherLog.Write("notice [" + kind + "] " + title + ": " + text);     // balloons vanish and Windows keeps no history: the log does
            icon.ShowBalloonTip(8000, title, string.IsNullOrEmpty(text) ? " " : text, kind);
        }

        private void EditConfig()
        {
            try
            {
                string path = RemoteService.ConfigPath;
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                if (!File.Exists(path)) File.WriteAllText(path, "{\n  \"hotkey\": \"Win+`\",\n  \"local\": true,\n  \"targets\": [\n  ]\n}\n");
                Process.Start(new ProcessStartInfo("notepad.exe", "\"" + path + "\"") { UseShellExecute = true });
            }
            catch (Exception ex) { Notify("Remote commands", ex.Message, ToolTipIcon.Error); }
        }

        private static Icon LoadIcon()
        {
            try { var exe = System.Reflection.Assembly.GetExecutingAssembly().Location; var i = Icon.ExtractAssociatedIcon(exe); if (i != null) return i; } catch (Exception) { }
            return SystemIcons.Application;
        }

        private void Exit()
        {
            icon.Visible = false; icon.Dispose(); hotkey.Dispose(); altBacktick.Dispose(); altQ.Dispose(); ctrlAltBacktick.Dispose(); ctrlAltQ.Dispose(); if (gate != null) gate.Dispose(); TextFocus.Stop(); focusWatch.Stop();
            ExitThread();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { icon.Dispose(); hotkey.Dispose(); altBacktick.Dispose(); altQ.Dispose(); ctrlAltBacktick.Dispose(); ctrlAltQ.Dispose(); if (gate != null) gate.Dispose(); focusWatch.Dispose(); ui.Dispose(); }
            base.Dispose(disposing);
        }
    }
}
