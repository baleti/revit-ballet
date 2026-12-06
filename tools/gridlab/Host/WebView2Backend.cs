using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace GridLab
{
    /// <summary>WebView2 hosting an HTML/CSS/JS grid. Rows live in C#; the page asks for the window it needs (visible range +/- buffer) over the web-message channel.</summary>
    internal sealed class WebView2Backend : IGridBackend
    {
        public string Name { get { return "webview2"; } }
        readonly WpfThread ui = new WpfThread();
        Window win; WebView2 wv; GridData data; List<Dictionary<string, object>> rows; int[] widths;
        readonly Dictionary<int, TaskCompletionSource<bool>> ops = new Dictionary<int, TaskCompletionSource<bool>>(); int opSeq;
        static CoreWebView2Environment env;
        TaskCompletionSource<bool> ready;

        public long ExternalMemoryBytes
        {
            get { long sum = 0; foreach (var p in Process.GetProcessesByName("msedgewebview2")) { try { sum += p.PrivateMemorySize64; } catch { } } return sum; }
        }

        string CellText(Dictionary<string, object> r, string col) { object v; return r.TryGetValue(col, out v) && v != null ? Convert.ToString(v, System.Globalization.CultureInfo.InvariantCulture) : ""; }

        Task<bool> NewOp(out int id) { var tcs = new TaskCompletionSource<bool>(); id = ++opSeq; lock (ops) ops[id] = tcs; return tcs.Task; }

        public async Task OpenAsync(GridData d, List<Dictionary<string, object>> r)
        {
            data = d; rows = r; ready = new TaskCompletionSource<bool>();
            await ui.Run(() =>
            {
                wv = new WebView2();
                win = new Window { Left = 50, Top = 50, Width = 1000, Height = 700, Title = "webview2", Content = wv };
                if (UiMode.Owner != IntPtr.Zero) new System.Windows.Interop.WindowInteropHelper(win).Owner = UiMode.Owner;
                win.Show();
            });
            await ui.Run(async () =>
            {
                if (env == null) env = await CoreWebView2Environment.CreateAsync(null, Path.Combine(Path.GetTempPath(), "gridlab-wv2-" + Process.GetCurrentProcess().Id));
                await wv.EnsureCoreWebView2Async(env);
                var web = Path.Combine(LabPaths.BaseDir, "web");
                wv.CoreWebView2.SetVirtualHostNameToFolderMapping("gridlab.local", web, CoreWebView2HostResourceAccessKind.Allow);
                wv.CoreWebView2.WebMessageReceived += (s, e) => OnMessage(e.WebMessageAsJson);
                wv.CoreWebView2.Navigate("https://gridlab.local/grid.html");
            }).Unwrap();
            await ready.Task;
            widths = d.Columns.Select(c => (int)Math.Min(300, Math.Max(70, d.Rows.Take(300).Select(x => CellText(x, c).Length).DefaultIfEmpty(0).Max() * 7.6 + 24))).ToArray();
            int op; var t = NewOp(out op);
            Send(new { t = "init", columns = d.Columns, widths, total = rows.Count, op });
            await t;
        }

        void Send(object msg) { var json = JsonConvert.SerializeObject(msg); ui.Run(() => wv.CoreWebView2.PostWebMessageAsJson(json)); }

        void OnMessage(string json)
        {
            var m = JObject.Parse(json); string t = (string)m["t"];
            if (t == "ready") ready.TrySetResult(true);
            else if (t == "need")
            {
                int start = (int)m["start"], count = (int)m["count"]; var cols = data.Columns; var list = new List<string[]>(count);
                for (int i = start; i < start + count && i < rows.Count; i++) list.Add(cols.Select(c => CellText(rows[i], c)).ToArray());
                Send(new { t = "rows", start, data = list });
            }
            else if (t == "painted") { int op = (int)m["op"]; TaskCompletionSource<bool> tcs; lock (ops) { ops.TryGetValue(op, out tcs); ops.Remove(op); } if (tcs != null) tcs.TrySetResult(true); }
        }

        public Task SetRowsAsync(List<Dictionary<string, object>> r) { rows = r; int op; var t = NewOp(out op); Send(new { t = "total", n = r.Count, op }); return t; }
        public Task ScrollToAsync(int first) { int op; var t = NewOp(out op); Send(new { t = "scroll", row = first, op }); return t; }
        public Task SelectAllAsync() { int op; var t = NewOp(out op); Send(new { t = "selectAll", op }); return t; }
        public Task SelectRowsAsync(int[] r) { int op; var t = NewOp(out op); Send(new { t = "selectRows", rows = r, op }); return t; }
        string searchText = "";
        public Task FocusSearchAsync() { return ui.Run(() => { win.Activate(); wv.Focus(); }).ContinueWith(_ => ui.Run(() => wv.CoreWebView2.ExecuteScriptAsync("document.getElementById('q').focus()")).Unwrap()).Unwrap(); }
        public Task<string> GetSearchTextAsync() { return ui.Run(() => wv.CoreWebView2.ExecuteScriptAsync("document.getElementById('q').value")).Unwrap().ContinueWith(t => JsonConvert.DeserializeObject<string>(t.Result)); }
        public Task<IntPtr> GetHandleAsync() { return ui.Run(() => new System.Windows.Interop.WindowInteropHelper(win).Handle); }
        public Task CloseAsync() { return ui.Run(() => { win.Close(); wv.Dispose(); }); }
    }
}
