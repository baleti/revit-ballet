# DataGrid UI evaluation (2026-10-11)

Goal: replace the stock WinForms `DataGridView` grids (203 call sites, 164 files) with something that looks like the rest of the desktop
(dark Material You surface, rounded selection, JetBrains Mono), is faster, keeps every read/edit feature (F2 edit mode, paste, advanced edit,
the search DSL), and can be **modeless** so edits are applied through Revit transactions without closing the grid.

Everything below was measured, not assumed: `tools/gridlab` renders the *same* synthetic element data (`GridData`) through each technology, filters with
the *same* engine (`RevitBallet.Core` `FilterQueryParser`/`RowFilter`) and reports time-to-painted (not time-to-call-return). It ran on Windows 11 VMs on
host2 (4 vCPU, 6 GB, QXL, no GPU, offline), on .NET Framework 4.8 (Revit 2020-2024) and .NET 8 (Revit 2025-2026), and **inside real Revit 2026 and 2024**.

## Candidates

| id | what |
|---|---|
| `winforms-dgv` | the current approach: stock `DataGridView`, virtual mode, as in `DataGrid.Main.cs` (incl. its `AutoResizeColumns` rule) |
| `winforms-custom` | one double-buffered WinForms control, rows drawn with GDI+, theme colours |
| `wpf-custom` | one WPF `FrameworkElement`, rows drawn with `GlyphRun`s, WPF `TextBox` for the search field |
| `skia` | SkiaSharp 2.88 software surface inside WPF |
| `webview2` | WebView2 + a hand-written virtualised HTML/CSS/JS grid; rows stay in C# and are fetched by window over web messages |
| `avalonia` | Avalonia 11.1 (Skia renderer, Win32 platform), custom control |

## Results (50 000 rows x 20 columns unless noted)

| framework | rows x cols | backend | cold open | warm open | filter paint p50 | scroll p95 | select all | mem after open | external | after close |
|---|---|---|---|---|---|---|---|---|---|---|
| net48 | 5000 x 20 | skia | 447 ms | 48 ms | 3 ms | 12.2 ms | 10 ms | +28 MB | 0 MB | +32 MB |
| net48 | 5000 x 20 | webview2 | 2996 ms | 2451 ms | 28 ms | 71.6 ms | 32 ms | +23 MB | 83 MB | +25 MB |
| net48 | 5000 x 20 | winforms-custom | 102 ms | 26 ms | 10 ms | 14.6 ms | 19 ms | +1 MB | 0 MB | +2 MB |
| net48 | 5000 x 20 | winforms-dgv | 506 ms | 344 ms | 216 ms | 239.2 ms | 229 ms | +4 MB | 0 MB | +7 MB |
| net48 | 5000 x 20 | wpf-custom | 397 ms | 191 ms | 1 ms | 2.7 ms | 2 ms | +24 MB | 0 MB | +26 MB |
| net48 | 50000 x 12 | skia | 216 ms | 24 ms | 2 ms | 7.2 ms | 8 ms | +30 MB | 0 MB | +34 MB |
| net48 | 50000 x 12 | webview2 | 2977 ms | 2435 ms | 34 ms | 53.4 ms | 30 ms | +26 MB | 79 MB | +31 MB |
| net48 | 50000 x 12 | winforms-custom | 127 ms | 23 ms | 8 ms | 12.5 ms | 11 ms | +2 MB | 0 MB | -16 MB |
| net48 | 50000 x 12 | winforms-dgv | 52010 ms | 51856 ms | 294 ms | 299.2 ms | 317 ms | +7 MB | 0 MB | +7 MB |
| net48 | 50000 x 12 | wpf-custom | 300 ms | 179 ms | 1 ms | 2.0 ms | 1 ms | +27 MB | 0 MB | +33 MB |
| net48 | 50000 x 20 | avalonia | 2771 ms | 72 ms | 8 ms | 43.7 ms | 24 ms | +18 MB | 0 MB | -27 MB |
| net48 | 50000 x 20 | skia | 416 ms | 24 ms | 4 ms | 7.4 ms | 7 ms | +30 MB | 0 MB | +34 MB |
| net48 | 50000 x 20 | webview2 | 2888 ms | 2520 ms | 27 ms | 63.9 ms | 43 ms | +25 MB | 81 MB | +30 MB |
| net48 | 50000 x 20 | winforms-custom | 70 ms | 19 ms | 8 ms | 11.4 ms | 11 ms | +1 MB | 0 MB | +7 MB |
| net48 | 50000 x 20 | winforms-dgv | 420 ms | 324 ms | 223 ms | 213.1 ms | 226 ms | +5 MB | 0 MB | +12 MB |
| net48 | 50000 x 20 | wpf-custom | 268 ms | 164 ms | 1 ms | 2.0 ms | 1 ms | +27 MB | 0 MB | +30 MB |
| net48 | 200000 x 20 | skia | 521 ms | 34 ms | 2 ms | 8.0 ms | 7 ms | +30 MB | 0 MB | +34 MB |
| net48 | 200000 x 20 | webview2 | 4052 ms | 2495 ms | 29 ms | 53.7 ms | 30 ms | +26 MB | 86 MB | +32 MB |
| net48 | 200000 x 20 | winforms-custom | 87 ms | 19 ms | 8 ms | 9.5 ms | 11 ms | +2 MB | 0 MB | +8 MB |
| net48 | 200000 x 20 | winforms-dgv | 717 ms | 436 ms | 273 ms | 220.9 ms | 251 ms | +5 MB | 0 MB | +13 MB |
| net48 | 200000 x 20 | wpf-custom | 671 ms | 148 ms | 1 ms | 2.3 ms | 1 ms | +26 MB | 0 MB | +30 MB |
| net8.0-windows | 50000 x 20 | avalonia | 1714 ms | 55 ms | 28 ms | 58.0 ms | 39 ms | +36 MB | 0 MB | +46 MB |
| net8.0-windows | 50000 x 20 | skia | 627 ms | 48 ms | 5 ms | 8.5 ms | 7 ms | +25 MB | 0 MB | +32 MB |
| net8.0-windows | 50000 x 20 | webview2 | 3861 ms | 2509 ms | 36 ms | 67.6 ms | 23 ms | +16 MB | 81 MB | +22 MB |
| net8.0-windows | 50000 x 20 | winforms-custom | 182 ms | 34 ms | 7 ms | 11.8 ms | 10 ms | +1 MB | 0 MB | +11 MB |
| net8.0-windows | 50000 x 20 | winforms-dgv | 569 ms | 336 ms | 202 ms | 398.6 ms | 184 ms | +5 MB | 0 MB | +10 MB |
| net8.0-windows | 50000 x 20 | wpf-custom | 654 ms | 109 ms | 1 ms | 2.0 ms | 2 ms | +24 MB | 0 MB | +31 MB |
| net8.0-windows | 200000 x 20 | skia | 492 ms | 48 ms | 3 ms | 9.1 ms | 6 ms | +27 MB | 0 MB | +38 MB |
| net8.0-windows | 200000 x 20 | webview2 | 4962 ms | 2648 ms | 35 ms | 53.9 ms | 22 ms | +18 MB | 83 MB | +25 MB |
| net8.0-windows | 200000 x 20 | winforms-custom | 151 ms | 54 ms | 7 ms | 14.7 ms | 13 ms | +2 MB | 0 MB | +12 MB |
| net8.0-windows | 200000 x 20 | winforms-dgv | 900 ms | 318 ms | 229 ms | 239.4 ms | 214 ms | +9 MB | 0 MB | +17 MB |
| net8.0-windows | 200000 x 20 | wpf-custom | 858 ms | 102 ms | 1 ms | 1.7 ms | 2 ms | +24 MB | 0 MB | +34 MB |


(`filter paint` = median time from "filtered rows handed to the UI" to "painted"; the filter *engine* is the same for all and is measured separately, see below. `scroll p95` = page jumps, time to painted. Memory = private bytes of this process; `external` = WebView2 child processes.)

### What the numbers say

* **The stock grid is the slowest thing in every column.** Painting a filtered page takes ~200-270 ms and a random page jump ~210-400 ms (5 fps), against 2-15 ms for every custom-drawn option. Selecting all rows: ~250 ms vs 1-16 ms.
* **The current grid has a real defect, independent of the framework**: with fewer than 20 columns it calls `AutoResizeColumns()`, which in virtual mode measures every row.
  With 50 000 rows x 12 columns the window took **52 s** to open (76 s in an early run with 20 columns when the rule was not applied). Any custom grid sizes columns from a sample.
* **WebView2 is the best-looking but the heaviest**: 3-5 s cold, ~2.5 s for every further window (a new WebView per open), +80 MB in extra processes, 20 fps page jumps (IPC round trip + DOM rebuild). Could be improved with a pre-warmed instance, but it would still be the slowest and largest.
* **Avalonia works in Revit 2026 but crashes Revit 2024**: `TypeLoadException at Avalonia.Skia.SkiaPlatform.Initialize` was an *unhandled exception that killed the Revit process* (it conflicts with the Skia/other assemblies already loaded there). It is also slower than WPF (1.7-2.8 s cold, 25-32 fps) and adds ~15 MB of binaries. Rejected.
* **Skia works in Revit 2026 and 2024** and is fast, but needs native binaries and a SkiaSharp version that must not clash with whatever other add-ins load; it gives nothing WPF cannot do for a table of text. Rejected on risk.
* **winforms-custom vs wpf-custom** are both an order of magnitude better than the stock grid. WPF costs ~25 MB and a first-window JIT cost (0.3-0.85 s cold, 0.1-0.2 s warm, already warm inside Revit whose ribbon is WPF), WinForms-custom costs ~1 MB and opens in 70-180 ms.

### Filter engine (identical for all UI technologies)

Index build for 50 000 x 20 took 1.2-1.4 s (the current grid builds it before the first paint) and each query 70-130 ms.
After the grid itself stops being the bottleneck, these dominate. `RowFilter.Matches` recomputes the matching columns with LINQ **per row**, parses numbers
per cell per row, and indexes through `Dictionary<int,string>`. A compiled filter + lazy array index is a separate, differential-testable change (see "Next steps").

## In-Revit checks (Revit 2026 net8, Revit 2024 net48; real keystrokes from a helper in the interactive session)

For each candidate, shown modeless on Revit's UI thread ("ambient") and on its own UI thread, owned by Revit's main window:

| check | result |
|---|---|
| window opens, Revit stays usable | all candidates, both Revit versions, both modes (except Avalonia 2024: process crash) |
| typing `wt door` into the search box: arrives complete, Revit's own two-letter shortcut `WT` does not fire | all, both modes |
| `Transaction` (project name change) from an agent job while the grid is open and focused | works |
| modeless window and Revit's UI thread busy for 10 s | the grid freezes with Revit in ambient mode (same thread); keystrokes are queued and arrive when Revit is free |
| keys typed while Revit is busy and an *own-thread* grid is not foreground | they go to **Revit** and run as its shortcuts (a Load Family dialog opened in the test) |
| WebView2 | reading its state with `Task.Result` on the UI thread deadlocks Revit (test bug, but a real hazard for any async UI) |

Conclusions for modeless: use Revit's UI thread ("ambient") with `Owner` = Revit's main window; never block on tasks there; do Revit API work only through `ExternalEvent`.
An own-thread window is not safer: keystrokes can leak into Revit shortcuts when focus is not ours, and cross-thread ownership couples the two input queues.

## Decision

**WPF, one custom-drawn grid control (`wpf-custom` approach)**, because:

1. 100-200x faster paint/scroll/select than the stock grid, no per-open construction cost beyond the first window, 0 new dependencies (WPF is in Revit and on net46..net8 alike).
2. Everything around the grid - rounded `TextBox` for search/edit, popups for the history/suggestions, tooltips, DPI-aware scaling, themeable styles, animations - is what WPF is good at and what the WinForms controls cannot do.
3. It behaved correctly in both Revit generations (2024/net48, 2026/net8) in the keyboard/modeless/transaction checks.
4. The look matches the desktop: see `docs/datagrid-ui/shot-wpf-custom.png` next to `shot-winforms-dgv.png` (today).

The current grid stays available (setting `datagrid-ui=legacy`) until the new one has passed the full matrix; the call signature `CustomGUIs.DataGrid(...)` does not change.

## Reproduce

    dotnet build tools/gridlab/Host -c Release
    tools/gridlab/run-lab.sh <run dir of a held VM> net48 50000        # NOUPLOAD=1 COLS=12 ... for variants
    python3 tools/gridlab/summarize.py
    tools/gridlab/guest-probe.ps1   # in-Revit probe (needs Revit running with the agent)

Screenshots: `docs/datagrid-ui/shot-*.png` (same 400 rows, rows 2-4 and 9 selected).

## Outcome of the implementation (2026-10-11)

The decision was carried out: `docs/datagrid.md` describes the result. What was measured with the real grid, in real Revit 2026.1, VM with
4 vCPU and a QXL display (no GPU), the same data and the same search engine for both grids, `ui=legacy` is the WinForms grid of before:

| | legacy (DataGridView) | new (WPF) |
|---|---|---|
| 50,000 rows x 12 columns, until the window is shown | 48.5 s (+0.4 s index) | **0.16 - 0.26 s** |
| the same, each search while typing | 3 - 6 ms | 2 - 4 ms (index built in the background, 141 ms on 4 threads) |
| 3,000 rows x 6 columns, until shown | 1.5 - 1.9 s | **0.12 - 0.22 s** |
| 10 rows, until shown (first use of the code in a session, JIT) | 58 - 69 ms | 76 - 129 ms |

The 48 s are `AutoResizeColumns()` measuring every row of the virtual grid; the new grid sizes columns from the first 300 rows.

The search engine itself was made cheaper without changing a result: a search is compiled once instead of re-deriving column matches per
row, the index is an array built in parallel, and it is built after the window is up instead of before. `core/tests/RowFilterDifferentialTests.cs`
compares it with a frozen copy of the old matcher on 7,500 random queries over text, numbers, nulls, hidden cells, globs, exclusions,
column filters, comparisons, selection sets and OR groups, and on 45,000 rows for the parallel path.

Behaviour was compared with real keystrokes and mouse events in real Revit, the same scenarios against both grids (`tests/vm/grid/`):
search and selection, shift-range, Enter, Escape, Space-next, delete callback, initial selection, search DSL (column visibility, ordering,
comparisons), edit mode with paste and with the advanced editor against real sheets (the model is read back), cancel discards edits,
search history, zoom, Alt+S, mouse (sort, click, ctrl/shift click, drag, wheel, double click). A defect the unit tests did not find and
real typing did: Space typed quickly in the search box accepted the grid, because the "search box is empty" rule read the text of the last
applied search instead of what had been typed; it has a regression test now. The comparison also showed one latent bug of the old grid
that the new one does not copy: after Escape the old grid still returned the entries edited before the cancel.

Modeless operation was tested the same way: a modeless grid opened from a job returns at once; typing Revit shortcut letters into its
search box did not trigger Revit commands; edits pasted in edit mode were applied to the model while the grid stayed open; Enter ran the
action in an API context (a transaction and `RequestViewChange` both worked); an unrelated transaction run from outside while the grid was
open succeeded; the grid closed on request.

Screenshots: `docs/datagrid-ui/wpf-*.png` (new) and `legacy-*.png` (before), taken from the same scenarios.
