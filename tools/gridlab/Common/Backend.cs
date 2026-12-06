using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace GridLab
{
    /// <summary>What every UI technology must provide so the same scenario can drive it. Every awaited call completes when the result is ON SCREEN (painted).</summary>
    public interface IGridBackend
    {
        string Name { get; }
        /// <summary>Create and show the window with the data; completes at first paint.</summary>
        Task OpenAsync(GridData data, List<Dictionary<string, object>> rows);
        /// <summary>Replace the visible rows (after a filter); completes when painted.</summary>
        Task SetRowsAsync(List<Dictionary<string, object>> rows);
        /// <summary>Scroll so that row is first visible; completes when painted.</summary>
        Task ScrollToAsync(int firstRow);
        /// <summary>Select every visible row; completes when painted.</summary>
        Task SelectAllAsync();
        /// <summary>Select exactly these rows (for screenshots and selection tests); completes when painted.</summary>
        Task SelectRowsAsync(int[] rows);
        /// <summary>Give the search box keyboard focus, and read what is typed in it (keystroke tests: does the host application steal keys?).</summary>
        Task FocusSearchAsync();
        Task<string> GetSearchTextAsync();
        /// <summary>The native window handle (for owner/focus checks).</summary>
        Task<IntPtr> GetHandleAsync();
        Task CloseAsync();
        /// <summary>Extra process memory the backend owns outside this process (WebView2 child processes), bytes.</summary>
        long ExternalMemoryBytes { get; }
    }

    public sealed class Result
    {
        public string Backend, Framework; public int Rows, Cols;
        public double ColdOpenMs, WarmOpenMs, SelectAllMs;
        public double IndexBuildMs;
        public List<Dictionary<string, object>> Filters = new List<Dictionary<string, object>>();
        public double ScrollFps, ScrollP50Ms, ScrollP95Ms, ScrollMaxMs;
        public double MemAfterOpenMB, MemAfterCloseMB, MemBaselineMB, ExternalMB;
        public string Notes;
    }
}
