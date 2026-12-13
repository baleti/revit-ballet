using System;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using Autodesk.Revit.UI.Events;

namespace RevitBallet.Commands
{
    /// <summary>
    /// Sets UIDocument.ActiveView, surviving Revit's transient
    /// "Setting active view is temporarily disabled." InvalidOperationException.
    /// Revit throws it while another view activation / UI operation is still in progress
    /// (fast repeated hotkey, ViewActivated handlers, ribbon still busy). The state clears
    /// once Revit returns to idle, so on that failure the switch is retried from Idling.
    /// </summary>
    internal static class ActiveViewSwitcher
    {
        private const int MaxIdleAttempts = 40;   // Idling fires many times per second when busy
        private static readonly TimeSpan MaxWait = TimeSpan.FromSeconds(5);

        /// <summary>True = switched now. False = deferred to Idling (will retry for up to 5 s). Other errors throw.</summary>
        public static bool SetActiveView(UIDocument uidoc, View view)
        {
            try
            {
                uidoc.ActiveView = view;
                return true;
            }
            catch (Autodesk.Revit.Exceptions.InvalidOperationException ex) when (IsTemporarilyDisabled(ex))
            {
                Defer(uidoc, view);
                return false;
            }
            catch (System.InvalidOperationException ex) when (IsTemporarilyDisabled(ex))
            {
                Defer(uidoc, view);
                return false;
            }
        }

        private static bool IsTemporarilyDisabled(Exception ex) =>
            ex.Message != null && ex.Message.IndexOf("temporarily disabled", StringComparison.OrdinalIgnoreCase) >= 0;

        private static void Defer(UIDocument uidoc, View view)
        {
            var handler = new DeferredSwitch(uidoc, view);
            handler.Event = ExternalEvent.Create(handler);
            handler.Event.Raise();
        }

        // Runs in a normal API context (like a command) once Revit has finished what it was doing.
        // Idling is NOT used: the ActiveView setter keeps failing there.
        private sealed class DeferredSwitch : IExternalEventHandler
        {
            private readonly UIDocument _uidoc;
            private readonly View _view;
            private readonly DateTime _deadline = DateTime.UtcNow + MaxWait;
            private int _attempts;
            public ExternalEvent Event;

            public DeferredSwitch(UIDocument uidoc, View view) { _uidoc = uidoc; _view = view; }

            public void Execute(UIApplication app)
            {
                _attempts++;
                try
                {
                    _uidoc.ActiveView = _view;
                    Event.Dispose();
                }
                catch (Exception ex)
                {
                   
                    if (IsTemporarilyDisabled(ex) && _attempts < MaxIdleAttempts && DateTime.UtcNow < _deadline)
                    {
                        System.Threading.Thread.Sleep(100);
                        Event.Raise();
                        return;
                    }
                    Event.Dispose();
                    if (!IsTemporarilyDisabled(ex)) return;
                    try { TaskDialog.Show("Switch view", "Revit stayed busy and refused the view switch. Try again. (" + _attempts + " attempts)"); } catch { }
                }
            }

            public string GetName() => "revit-ballet deferred view switch";
        }
    }
}
