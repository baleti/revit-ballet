using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace RevitBalletRemote
{
    internal enum PickerKind { RevitCommands, AddinCommands }

    /// <summary>
    /// The two keys that only exist while Revit is in focus: the key left of 1 (backtick, scan code 0x29, the same on every layout) opens Revit's own
    /// commands, and Q followed by it within a second opens Revit Ballet's. Nothing else is looked at or stored, and the key is only swallowed when Revit's
    /// main window is in the foreground and no modifier is held. A low-level keyboard hook has to answer fast, so the callback only decides and posts.
    /// </summary>
    internal sealed class KeyGate : IDisposable
    {
        private const uint ScanBacktick = 0x29, ScanQ = 0x10;
        private const int QWindowMs = 1000;

        private readonly Native.LowLevelKeyboardProc proc;      // kept in a field: the delegate must not be collected while hooked
        private readonly Control ui;
        private IntPtr hook;
        private int lastQ;                                       // Environment.TickCount of the last bare Q in Revit, 0 = none
        private bool swallowedDown;

        // shortcut sequences (the former KeyboardShortcuts file): letters swallowed while they might still become one
        private readonly ShortcutTable table;
        private readonly System.Text.StringBuilder typed = new System.Text.StringBuilder();
        private readonly List<uint> pendingVk = new List<uint>();
        private readonly HashSet<uint> swallowedVk = new HashSet<uint>();
        private readonly Timer settle;
        private int pendingPid;
        private int replayInFlight;                                  // keys handed back to Revit but not yet typed: later keys must queue behind them, or Revit sees them out of order
        private int lastPassed;                                      // Environment.TickCount of the last plain letter let through to Revit, 0 = none
        private const int RevitSequenceMs = 1000;
        private static readonly IntPtr OwnMark = (IntPtr)0x52425348;          // "RBSH": on every key this program types itself, never taken again
        // Test aid: a file next to the program makes keys typed by other programs (SendKeys, the VM test scripts) count as real ones.
        private readonly bool acceptInjected = System.IO.File.Exists(System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "accept-injected"));

        public event Action<Shortcut, int> ShortcutTriggered;   // sequence, Revit pid

        public event Action<PickerKind, int> Triggered;         // kind, Revit pid
        public string Error { get; private set; }

        public KeyGate(Control ui, ShortcutTable table)
        {
            this.ui = ui;
            this.table = table != null && table.Count > 0 ? table : null;
            settle = new Timer();
            settle.Tick += (s, e) => { settle.Stop(); OnSettle(); };
            proc = Callback;
            hook = Native.SetWindowsHookEx(Native.WH_KEYBOARD_LL, proc, Native.GetModuleHandle(null), 0);
            if (hook == IntPtr.Zero) Error = "Windows refused the keyboard hook (error " + Marshal.GetLastWin32Error() + ")";
        }

        private static bool ModifierDown()
        {
            return (Native.GetAsyncKeyState(0x10) & 0x8000) != 0 || (Native.GetAsyncKeyState(0x11) & 0x8000) != 0 || (Native.GetAsyncKeyState(0x12) & 0x8000) != 0
                || (Native.GetAsyncKeyState(0x5B) & 0x8000) != 0 || (Native.GetAsyncKeyState(0x5C) & 0x8000) != 0;
        }

        private IntPtr Callback(int code, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (code >= 0)
                {
                    var k = (Native.KBDLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(Native.KBDLLHOOKSTRUCT));
                    bool injected = (k.flags & 0x10) != 0 && (k.dwExtraInfo == OwnMark || !acceptInjected);          // keys sent by programs (SendKeys, other tools) are never ours
                    int msg = wParam.ToInt32();
                    bool down = msg == Native.WM_KEYDOWN || msg == Native.WM_SYSKEYDOWN;
                    bool up = msg == Native.WM_KEYUP || msg == Native.WM_SYSKEYUP;
                    if (!injected)
                    {
                        if (up && swallowedVk.Remove(k.vkCode)) return (IntPtr)1;     // the release of a key we took
                        if (down && swallowedVk.Contains(k.vkCode)) return (IntPtr)1;  // auto-repeat of a key we took
                        if (k.scanCode == ScanBacktick)
                        {
                            if (down)
                            {
                                IntPtr hwnd; int pid;
                                if (!ModifierDown() && (pid = RevitFocus.ForegroundRevitPid(out hwnd)) != 0 && !TextFocus.IsTyping(hwnd, pid))
                                {
                                    if (typed.Length > 0) ReplayPending();
                                    bool chord = lastQ != 0 && unchecked(Environment.TickCount - lastQ) <= QWindowMs;
                                    lastQ = 0; swallowedDown = true;
                                    var kind = chord ? PickerKind.AddinCommands : PickerKind.RevitCommands;
                                    ui.BeginInvoke((Action)(() => { var h = Triggered; if (h != null) h(kind, pid); }));
                                    return (IntPtr)1;
                                }
                            }
                            else if (up && swallowedDown) { swallowedDown = false; return (IntPtr)1; }
                        }
                        else if (down && table != null && HandleSequenceKey(k)) return (IntPtr)1;
                        else if (down)
                        {
                            IntPtr hwnd;
                            if (k.scanCode == ScanQ && !ModifierDown() && RevitFocus.ForegroundRevitPid(out hwnd) != 0) lastQ = Environment.TickCount == 0 ? 1 : Environment.TickCount;
                            else lastQ = 0;
                        }
                    }
                }
            }
            catch (Exception) { /* a hook must never throw: the key then passes through */ }
            return Native.CallNextHookEx(hook, code, wParam, lParam);
        }

        // ------------------------------------------------------------------ sequences

        private static char KeyChar(uint vk)
        {
            bool main = (vk >= 0x30 && vk <= 0x39) || (vk >= 0x41 && vk <= 0x5A) || vk == 0xDB || vk == 0xDD;
            return main ? char.ToUpperInvariant((char)(Native.MapVirtualKey(vk, 2) & 0x7FFF)) : '\0';
        }

        /// <summary>True when the key was taken (it may still become a shortcut, or is replayed to Revit later). Runs inside the hook: no waiting here.</summary>
        private bool HandleSequenceKey(Native.KBDLLHOOKSTRUCT k)
        {
            IntPtr hwnd; int pid = RevitFocus.ForegroundRevitPid(out hwnd);
            bool context = pid != 0 && !ModifierDown() && !TextFocus.IsTyping(hwnd, pid);
            char ch = context ? KeyChar(k.vkCode) : '\0';
            if (acceptInjected) LauncherLog.Write("seq key vk=" + k.vkCode + " pid=" + pid + " mod=" + ModifierDown() + " typing=" + (pid != 0 && TextFocus.IsTyping(hwnd, pid)) + " ch=" + ch);
            bool plain = ch != '\0' && ShortcutTable.IsPlainChar(ch);
            if (replayInFlight > 0 && context)
            {
                // keys we gave back to Revit are still on their way (typed on the UI thread): this one follows them in order, whatever it is
                swallowedVk.Add(k.vkCode);
                QueueSend(new[] { k.vkCode });
                return true;
            }
            if (typed.Length == 0)
            {
                if (!plain) { lastPassed = 0; return false; }
                int now = Environment.TickCount == 0 ? 1 : Environment.TickCount;
                // A letter that went to Revit a moment ago may be the first key of one of Revit's own sequences (MV, VG, ...): the next letter belongs to Revit too,
                // even when it could start one of ours. Holding it back for our timeout made Revit's second key arrive too late.
                bool revitMidSequence = lastPassed != 0 && unchecked(now - lastPassed) <= RevitSequenceMs;
                if (revitMidSequence || !table.IsPrefixOrExact(ch.ToString())) { lastPassed = now; return false; }
                lastPassed = 0;
                Take(k.vkCode, ch, pid); return true;
            }
            if (plain && table.IsPrefixOrExact(typed.ToString() + ch)) { Take(k.vkCode, ch, pid); return true; }
            // not a continuation: what was typed so far belongs to Revit after all
            ReplayPending();
            lastPassed = 0;           // the replayed key(s) are Revit's now, and this key continues them: it must not be held back again
            // the key itself follows the replay, in order (any held Ctrl/Alt is still down)
            swallowedVk.Add(k.vkCode);
            QueueSend(new[] { k.vkCode });
            return true;
        }

        private void Take(uint vk, char ch, int pid)
        {
            typed.Append(ch); pendingVk.Add(vk); swallowedVk.Add(vk); pendingPid = pid;
            string now = typed.ToString();
            var hit = table.Find(now);
            if (hit != null && !table.IsPrefix(now)) { Fire(hit); return; }
            settle.Stop(); settle.Interval = hit != null ? 600 : 1000; settle.Start();     // a longer sequence may follow; if not, decide when it stays quiet
        }

        private void OnSettle()
        {
            if (typed.Length == 0) return;
            var hit = table.Find(typed.ToString());
            if (hit != null) Fire(hit); else ReplayPending();
        }

        private void Fire(Shortcut hit)
        {
            int pid = pendingPid;
            typed.Clear(); pendingVk.Clear(); settle.Stop();
            LauncherLog.Write("shortcut " + hit.Sequence + " -> " + hit.Command);
            ui.BeginInvoke((Action)(() => { var h = ShortcutTriggered; if (h != null) h(hit, pid); }));
        }

        private void ReplayPending()
        {
            settle.Stop();
            var keys = pendingVk.ToArray();
            typed.Clear(); pendingVk.Clear();
            if (keys.Length > 0) { LauncherLog.Write("replay " + keys.Length + " key(s) to Revit"); QueueSend(keys); }
        }

        private void QueueSend(uint[] keys)
        {
            replayInFlight++;
            ui.BeginInvoke((Action)(() => { try { Send(keys); } finally { replayInFlight--; } }));
        }

        /// <summary>Types keys into the focused window as if pressed now. They are flagged as injected, so this hook lets them through.</summary>
        private static void Send(uint[] vks)
        {
            var list = new List<Native.INPUT>();
            foreach (var vk in vks)
            {
                ushort scan = (ushort)Native.MapVirtualKey(vk, 0);
                var down = new Native.INPUT { type = 1 }; down.u.ki = new Native.KEYBDINPUT { wVk = (ushort)vk, wScan = scan, dwExtraInfo = OwnMark };
                var up = new Native.INPUT { type = 1 }; up.u.ki = new Native.KEYBDINPUT { wVk = (ushort)vk, wScan = scan, dwFlags = Native.KEYEVENTF_KEYUP, dwExtraInfo = OwnMark };
                list.Add(down); list.Add(up);
            }
            if (list.Count == 0) return;
            uint sent = Native.SendInput((uint)list.Count, list.ToArray(), Marshal.SizeOf(typeof(Native.INPUT)));
            if (sent != list.Count) LauncherLog.Write("SendInput typed " + sent + " of " + list.Count + " events (error " + Marshal.GetLastWin32Error() + ", struct " + Marshal.SizeOf(typeof(Native.INPUT)) + ")");
        }

        public void Dispose()
        {
            settle.Stop(); settle.Dispose();
            if (hook != IntPtr.Zero) { Native.UnhookWindowsHookEx(hook); hook = IntPtr.Zero; }
        }
    }
}
