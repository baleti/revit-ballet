using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Threading;
using RevitBallet.Core.Grid;

namespace RevitBallet.Commands.GridUi
{
    /// <summary>
    /// The first grid of a Revit session used to pay for loading WPF, JIT-compiling the grid and building the font map (about 2 s).
    /// This builds one throw-away grid window off-screen on its own STA thread shortly after the add-in starts, so the user's first grid is
    /// as fast as the second. It never touches Revit's UI thread or any document, and any failure is only logged.
    /// </summary>
    internal static class GridPrewarm
    {
        static int started;

        public static void Start()
        {
            if (Interlocked.Exchange(ref started, 1) == 1) return;
            var t = new Thread(Run) { IsBackground = true, Name = "revit-ballet grid prewarm", Priority = ThreadPriority.BelowNormal };
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
        }

        static void Run()
        {
            var sw = Stopwatch.StartNew();
            try
            {
                Thread.Sleep(1500);   // let Revit finish its own start-up first
                var rows = new List<Dictionary<string, object>>();
                for (int i = 0; i < 20; i++) rows.Add(new Dictionary<string, object> { ["Name"] = "Row " + i, ["Category"] = "Doors", ["Id"] = i });
                var session = new GridSession(rows, new[] { "Name", "Category", "Id" }, null);
                session.SetSearch("row");
                var win = new GridWindow(session, GridTheme.For("revit"), "", "")
                {
                    ShowActivated = false, ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.Manual,
                    Left = -32000, Top = -32000, Width = 640, Height = 400
                };
                win.Show();
                win.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
                win.Close();
                Dispatcher.CurrentDispatcher.InvokeShutdown();
                Log.Info("DataGridPerf", "prewarm ms=" + sw.ElapsedMilliseconds);
            }
            catch (Exception ex) { Log.Info("DataGridPerf", "prewarm failed after " + sw.ElapsedMilliseconds + " ms: " + ex.GetType().Name + ": " + ex.Message); }
        }
    }
}
