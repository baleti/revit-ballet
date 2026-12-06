using System;
using System.Threading;
using System.Threading.Tasks;

namespace GridLab
{
    /// <summary>A dedicated STA thread running a Windows message loop, as Revit's UI thread does.</summary>
    internal static class UiMode
    {
        /// <summary>true = run on the calling thread (Revit's UI thread) instead of a private message-loop thread.</summary>
        public static bool Ambient;
        /// <summary>Native handle of the window to use as owner (Revit's main window), or zero.</summary>
        public static IntPtr Owner;
    }

    internal sealed class WinFormsThread
    {
        System.Windows.Forms.Control sync; readonly Thread thread; readonly ManualResetEventSlim ready = new ManualResetEventSlim();
        public WinFormsThread()
        {
            if (UiMode.Ambient) { sync = new System.Windows.Forms.Control(); var hh = sync.Handle; return; }
            thread = new Thread(() =>
            {
                System.Windows.Forms.Application.EnableVisualStyles();
                sync = new System.Windows.Forms.Control(); var h = sync.Handle; ready.Set();
                System.Windows.Forms.Application.Run();
            }) { IsBackground = true, Name = "gridlab-winforms-ui" };
            thread.SetApartmentState(ApartmentState.STA); thread.Start(); ready.Wait();
        }
        public Task Run(Action a) { if (UiMode.Ambient && !sync.InvokeRequired) { a(); return Task.FromResult(true); } var tcs = new TaskCompletionSource<bool>(); sync.BeginInvoke((Action)(() => { try { a(); tcs.SetResult(true); } catch (Exception e) { tcs.SetException(e); } })); return tcs.Task; }
        public Task<T> Run<T>(Func<T> f) { if (UiMode.Ambient && !sync.InvokeRequired) return Task.FromResult(f()); var tcs = new TaskCompletionSource<T>(); sync.BeginInvoke((Action)(() => { try { tcs.SetResult(f()); } catch (Exception e) { tcs.SetException(e); } })); return tcs.Task; }
        public void Stop() { if (!UiMode.Ambient) sync.BeginInvoke((Action)(() => System.Windows.Forms.Application.ExitThread())); }
    }

    internal sealed class WpfThread
    {
        public System.Windows.Threading.Dispatcher Dispatcher;
        readonly Thread thread; readonly ManualResetEventSlim ready = new ManualResetEventSlim();
        public WpfThread()
        {
            if (UiMode.Ambient) { Dispatcher = System.Windows.Threading.Dispatcher.CurrentDispatcher; return; }
            thread = new Thread(() => { Dispatcher = System.Windows.Threading.Dispatcher.CurrentDispatcher; ready.Set(); System.Windows.Threading.Dispatcher.Run(); }) { IsBackground = true, Name = "gridlab-wpf-ui" };
            thread.SetApartmentState(ApartmentState.STA); thread.Start(); ready.Wait();
        }
        public Task Run(Action a) { if (UiMode.Ambient && Dispatcher.CheckAccess()) { a(); return Task.FromResult(true); } return Dispatcher.InvokeAsync(a).Task; }
        public Task<T> Run<T>(Func<T> f) { if (UiMode.Ambient && Dispatcher.CheckAccess()) return Task.FromResult(f()); return Dispatcher.InvokeAsync(f).Task; }
        public void Stop() { Dispatcher.InvokeShutdown(); }
    }
}

namespace GridLab
{
    internal static class LabPaths
    {
        /// <summary>Folder of this assembly (inside Revit AppContext.BaseDirectory is Revit's own folder).</summary>
        public static readonly string BaseDir = System.IO.Path.GetDirectoryName(typeof(LabPaths).Assembly.Location);
    }
}
