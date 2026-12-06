using System;
using Autodesk.Revit.UI;
using RevitBallet.Agents;

namespace RevitBallet.Commands.Agent
{
    /// <summary>
    /// Lets a cancelled job stop Revit's own long operations (regenerating a model, opening or loading a view or link, exporting).
    /// A script that is inside one native call cannot reach a cancellation point of its own; Revit reports progress for those operations
    /// through Application.ProgressChanged and honours ProgressChangedEventArgs.Cancel(). The operation ends the way Revit ends a cancelled
    /// operation (an open Transaction is rolled back by Revit), nothing is aborted from outside. Does nothing while no job is cancelled.
    /// </summary>
    internal static class RevitProgress
    {
        private static UIApplication app;
        private static Func<bool> cancelRequested;

        /// <summary>Call from a Revit API context (the runtime is created inside one).</summary>
        public static void Attach(UIApplication application, Func<bool> cancelRequestedForRunningJob)
        {
            if (app != null) return;
            app = application;
            cancelRequested = cancelRequestedForRunningJob;
            application.Application.ProgressChanged += OnProgress;
        }

        public static void Detach()
        {
            if (app == null) return;
            try { app.Application.ProgressChanged -= OnProgress; } catch { }
            app = null; cancelRequested = null;
        }

        private static void OnProgress(object sender, Autodesk.Revit.DB.Events.ProgressChangedEventArgs e)
        {
            try
            {
                var wanted = cancelRequested;
                if (wanted != null && wanted()) { e.Cancel(); AgentLog.Write("[AGENT] cancelled a Revit operation (" + e.Stage + ": " + e.Caption + ")"); }
            }
            catch { }   // an event handler must never throw into Revit
        }
    }
}
