using System;
using System.Collections.Concurrent;
using Autodesk.Revit.UI;

namespace RevitBallet.Commands.GridUi
{
    /// <summary>
    /// Runs work in a valid Revit API context on behalf of a modeless window. A modeless grid lives on Revit's UI thread but is NOT inside a
    /// command, so every transaction, selection change or model read it triggers goes through one ExternalEvent. The queue is drained in order,
    /// each item guarded on its own, and nothing ever blocks the UI thread waiting for it.
    /// Created from a command (a valid API context is needed to create the ExternalEvent) the first time a modeless grid opens.
    /// </summary>
    internal sealed class ApiDispatcher : IExternalEventHandler
    {
        static ApiDispatcher instance;
        readonly ConcurrentQueue<Action<UIApplication>> queue = new ConcurrentQueue<Action<UIApplication>>();
        ExternalEvent raiser;

        public static ApiDispatcher Get()
        {
            if (instance == null)
            {
                var d = new ApiDispatcher();
                d.raiser = ExternalEvent.Create(d);   // throws outside a valid API context: the caller falls back to modal
                instance = d;
            }
            return instance;
        }

        /// <summary>Queue work for the next moment Revit accepts API calls (immediately when idle).</summary>
        public void Post(Action<UIApplication> work)
        {
            queue.Enqueue(work);
            raiser.Raise();
        }

        public int Pending { get { return queue.Count; } }

        public void Execute(UIApplication app)
        {
            Action<UIApplication> work;
            while (queue.TryDequeue(out work))
            {
                try { work(app); }
                catch (Exception ex) { Log.Info("DataGridModeless", "queued work failed: " + ex); }
            }
        }

        public string GetName() { return "revit-ballet data grid"; }
    }
}
