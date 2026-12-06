using System;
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

        public event Action<PickerKind, int> Triggered;         // kind, Revit pid
        public string Error { get; private set; }

        public KeyGate(Control ui)
        {
            this.ui = ui;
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
                    bool injected = (k.flags & 0x10) != 0;          // keys sent by programs (SendKeys, other tools) are never ours
                    int msg = wParam.ToInt32();
                    bool down = msg == Native.WM_KEYDOWN || msg == Native.WM_SYSKEYDOWN;
                    bool up = msg == Native.WM_KEYUP || msg == Native.WM_SYSKEYUP;
                    if (!injected)
                    {
                        if (k.scanCode == ScanBacktick)
                        {
                            if (down)
                            {
                                IntPtr hwnd; int pid;
                                if (!ModifierDown() && (pid = RevitFocus.ForegroundRevitPid(out hwnd)) != 0)
                                {
                                    bool chord = lastQ != 0 && unchecked(Environment.TickCount - lastQ) <= QWindowMs;
                                    lastQ = 0; swallowedDown = true;
                                    var kind = chord ? PickerKind.AddinCommands : PickerKind.RevitCommands;
                                    ui.BeginInvoke((Action)(() => { var h = Triggered; if (h != null) h(kind, pid); }));
                                    return (IntPtr)1;
                                }
                            }
                            else if (up && swallowedDown) { swallowedDown = false; return (IntPtr)1; }
                        }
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

        public void Dispose()
        {
            if (hook != IntPtr.Zero) { Native.UnhookWindowsHookEx(hook); hook = IntPtr.Zero; }
        }
    }
}
