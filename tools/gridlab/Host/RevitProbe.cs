using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace GridLab
{
    /// <summary>Entry points for driving a backend from inside Revit (loaded by an agent job): show modeless on Revit's UI thread, poke it, close it.</summary>
    public static class RevitProbe
    {
        static IGridBackend be; static GridData data;
        public static string Show(string backend, int rows, bool ownThread, long ownerHwnd)
        {
            UiMode.Ambient = !ownThread; UiMode.Owner = (IntPtr)ownerHwnd;
            be = Backends.Create(backend); data = GridData.Generate(rows, 20);
            var sw = System.Diagnostics.Stopwatch.StartNew();
            var t = be.OpenAsync(data, data.Rows);
            if (!ownThread) { return "opened (not awaited) in " + sw.ElapsedMilliseconds + " ms"; }
            t.Wait(60000); return "opened in " + sw.ElapsedMilliseconds + " ms";
        }
        public static string Focus() { be.FocusSearchAsync().Wait(15000); return "focused"; }
        static string lastText = "(not read)";
        /// <summary>Starts reading the search text without blocking the calling (UI) thread; read the answer with LastText() a moment later.</summary>
        public static string RequestSearchText() { lastText = "(pending)"; be.GetSearchTextAsync().ContinueWith(t => lastText = t.IsFaulted ? "EXC " + t.Exception.GetBaseException().Message : t.Result); return "requested"; }
        public static string LastText() { return lastText; }
        public static string Handle() { return be.GetHandleAsync().Result.ToInt64().ToString(); }
        public static string Close() { try { be.CloseAsync().Wait(15000); } catch (Exception e) { return e.Message; } be = null; return "closed"; }
    }
}
