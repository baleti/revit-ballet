using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Newtonsoft.Json;

namespace GridLab
{
    internal static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            string backend = Arg(args, "--backend", "winforms-dgv"), outFile = Arg(args, "--out", "results-" + backend + ".json");
            int rows = int.Parse(Arg(args, "--rows", "50000")), cols = int.Parse(Arg(args, "--cols", "20"));
            int scrollSteps = int.Parse(Arg(args, "--scroll-steps", "150"));
            try
            {
                if (Array.IndexOf(args, "--show") >= 0)
                {
                    Task.Run(async () => { var be = Backends.Create(backend); var d = GridData.Generate(rows, cols); await be.OpenAsync(d, d.Rows); await be.SelectRowsAsync(new[] { 2, 3, 4, 9 }); await Task.Delay(int.Parse(Arg(args, "--show", "20")) * 1000); await be.CloseAsync(); }).GetAwaiter().GetResult();
                    return 0;
                }
                var res = Task.Run(() => Scenario.Run(Backends.Create(backend), rows, cols, scrollSteps)).GetAwaiter().GetResult();
                File.WriteAllText(outFile, JsonConvert.SerializeObject(res, Formatting.Indented));
                Console.WriteLine($"{res.Backend} rows={rows}: cold {res.ColdOpenMs:F0} ms, warm {res.WarmOpenMs:F0} ms, scroll {res.ScrollFps:F0} fps (p95 {res.ScrollP95Ms:F1} ms)");
                return 0;
            }
            catch (Exception ex)
            {
                File.WriteAllText(outFile, JsonConvert.SerializeObject(new { Backend = backend, Error = ex.ToString() }, Formatting.Indented));
                Console.Error.WriteLine(ex);
                return 1;
            }
        }
        static string Arg(string[] a, string name, string def) { int i = Array.IndexOf(a, name); return i >= 0 && i + 1 < a.Length ? a[i + 1] : def; }
    }

    public static class Backends
    {
        internal static IGridBackend Create(string name)
        {
            switch (name)
            {
                case "winforms-dgv": return new WinFormsDgvBackend();
                case "winforms-custom": return new WinFormsCustomBackend();
                case "wpf-custom": return new WpfCustomBackend();
                case "webview2": return new WebView2Backend();
                case "skia": return new SkiaBackend();
                case "avalonia": return new AvaloniaBackend();
                default: throw new ArgumentException("unknown backend " + name);
            }
        }
    }
}
