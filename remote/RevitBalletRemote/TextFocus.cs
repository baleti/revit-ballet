using System;
using System.Text;
using System.Windows.Automation;

namespace RevitBalletRemote
{
    /// <summary>
    /// "Is the person typing text right now?" Asked before a key is swallowed, so a shortcut letter typed into a parameter field, a rename box or a
    /// search box is never taken. Three independent signs, any one of them says yes:
    ///   1. the Revit UI thread has a text caret (in-canvas text editing shows one);
    ///   2. the focused window is a classic edit control (Edit, RichEdit, ComboBox, Scintilla, a WinForms/Win32 text box);
    ///   3. UI Automation reports the focused element as an editable text field (Revit's ribbon, palettes and dialogs are WPF/custom and only show up there).
    /// Sign 3 is kept up to date by a focus-changed event, so the keyboard hook only reads a field. Anything not detectable (a custom canvas that paints
    /// its own caret) is not caught: that is the accepted gamble. When a sign cannot be read it counts as "not typing" only for the signs that failed.
    /// </summary>
    internal static class TextFocus
    {
        private static volatile bool uiaEditable;
        private static volatile int uiaPid;
        private static bool started;

        /// <summary>Starts the UI Automation focus tracking (cheap; one handler for the whole desktop).</summary>
        public static void Start()
        {
            if (started) return;
            started = true;
            if (Program.NoUia) { LauncherLog.Write("UI Automation focus tracking disabled (--no-uia after repeated crashes)"); return; }
            try { Automation.AddAutomationFocusChangedEventHandler(OnFocusChanged); }
            catch (Exception ex) { LauncherLog.Write("UI Automation focus tracking unavailable: " + ex.Message); }
        }

        public static void Stop()
        {
            if (!started) return;
            started = false;
            try { Automation.RemoveAutomationFocusChangedEventHandler(OnFocusChanged); } catch (Exception) { }
        }

        private static void OnFocusChanged(object sender, AutomationFocusChangedEventArgs e)
        {
            try
            {
                var el = sender as AutomationElement;
                if (el == null) { uiaEditable = false; return; }
                var info = el.Current;
                var type = info.ControlType;
                bool edit = false;
                if (type == ControlType.Edit || type == ControlType.Document || type == ControlType.ComboBox || type == ControlType.Spinner)
                {
                    object pat;
                    if (el.TryGetCurrentPattern(ValuePattern.Pattern, out pat)) edit = !((ValuePattern)pat).Current.IsReadOnly;
                    else edit = info.IsKeyboardFocusable;
                }
                uiaPid = info.ProcessId;
                uiaEditable = edit;
            }
            catch (Exception) { uiaEditable = false; }
        }

        private static bool ClassLooksLikeText(string cls)
        {
            if (string.IsNullOrEmpty(cls)) return false;
            string c = cls.ToLowerInvariant();
            return c == "edit" || c.StartsWith("richedit") || c.StartsWith("combobox") || c.Contains("scintilla") || c.Contains(".edit.") || c.EndsWith(".edit") || c.Contains("textbox")
                || c.Contains("comboboxex") || c.Contains("msctls_updown");
        }

        /// <summary>True when the foreground window of this Revit looks like it has a text field focused. Never throws.</summary>
        public static bool IsTyping(IntPtr foreground, int pid)
        {
            try
            {
                uint thread = Native.GetWindowThreadProcessId(foreground, out uint _);
                var gi = new Native.GUITHREADINFO(); gi.cbSize = System.Runtime.InteropServices.Marshal.SizeOf(typeof(Native.GUITHREADINFO));
                if (thread != 0 && Native.GetGUIThreadInfo(thread, ref gi))
                {
                    if (gi.hwndCaret != IntPtr.Zero) return true;
                    if (gi.hwndFocus != IntPtr.Zero)
                    {
                        var sb = new StringBuilder(128); Native.GetClassName(gi.hwndFocus, sb, sb.Capacity);
                        if (ClassLooksLikeText(sb.ToString())) return true;
                    }
                }
                if (uiaEditable && uiaPid == pid) return true;
            }
            catch (Exception) { }
            return false;
        }
    }
}
