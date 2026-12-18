# The data grid

Every command that lets you pick, filter or edit rows (`CustomGUIs.DataGrid(...)`, 160+ call sites) shows this grid. There are two
implementations behind the same call:

| setting | value | what you get |
|---|---|---|
| `datagrid-ui` | `wpf` | the new grid: custom-drawn WPF, themed, fast, can be modeless |
| `datagrid-ui` | `legacy` | the old WinForms `DataGridView` grid, kept as a fallback |

Settings are read on every call from an environment variable or a one-word file in `%APPDATA%\revit-ballet\runtime\`:

| setting | file / environment variable | values | default |
|---|---|---|---|
| UI | `datagrid-ui` / `REVIT_BALLET_DATAGRID_UI` | `wpf`, `legacy` | `wpf` |
| theme | `datagrid-theme` / `REVIT_BALLET_DATAGRID_THEME` | `revit` (follow Revit light or dark), `dark`, `light`, `auto` (Windows apps theme) | `revit` |
| modeless | `datagrid-modeless` / `REVIT_BALLET_DATAGRID_MODELESS` | `true`, `false` | `true` (only used by commands that opted in, see below) |

If the WPF grid cannot even be created (font, window handle), `DataGrid()` logs the reason to `runtime\addin.log` and falls back to the
legacy grid for that call, so a command never fails because of the UI.

Why WPF and why custom-drawn: [datagrid-ui-evaluation.md](datagrid-ui-evaluation.md) (six technologies measured outside and inside Revit 2024/2026).

## Look

Same data, same Revit, taken by the test scenarios. Old grid left, new right.

| | before | now |
|---|---|---|
| browse, rows 5 and 7 selected | ![](datagrid-ui/legacy-in-revit-browse.png) | ![](datagrid-ui/wpf-in-revit-browse.png) |
| edit mode, three cells selected | ![](datagrid-ui/legacy-in-revit-edit-mode.png) | ![](datagrid-ui/wpf-in-revit-edit-mode.png) |

Search history (F4) and a modeless grid next to Revit, after an edit was applied live:
![](datagrid-ui/wpf-in-revit-history.png) ![](datagrid-ui/wpf-in-revit-modeless.png)

## Layers

```
core/Grid/GridSession*.cs      no UI at all: rows, search (DSL), column visibility and order, multi-sort, row and cell selection,
                               cursor, edit mode, paste, key bindings (GridSession.HandleKey -> GridCommand), CSV/clipboard text.
                               One instance per window, 60+ xunit tests (core/tests/GridSessionTests.cs).
core/Filtering/RowFilter.cs    the row matcher: a search is compiled once, then each row only does the cheap part; array index
                               built in parallel above 20,000 rows. Differential tests against a frozen copy of the original
                               implementation (core/tests/RowFilterDifferentialTests.cs, 7,500 random queries).
commands/DataGrid/Wpf/
  GridControl.cs               one FrameworkElement, GlyphRun text, scrollbars, mouse; knows nothing about Revit
  GridWindow.cs                borderless window (WindowChrome), caption with the counts, search box + history, hint line
  GridTheme.cs                 palettes and the embedded JetBrains Mono (SIL OFL) face; falls back to Consolas
  DataGrid.Wpf.cs              glue to the Revit side: pending edits (_pendingCellEdits), validation, AdvancedEditDialog, CSV export
  DataGrid.Modeless.cs         DataGridModeless / DataGridNavigator
  ApiDispatcher.cs             one ExternalEvent that runs queued work in a valid Revit API context
```

Keeping the logic in `core/` is what makes the keyboard behaviour testable on Linux in milliseconds; the Windows/Revit side only draws it
and forwards keys, mouse and clipboard.

## Keys

Same as the old grid, plus what is marked new.

| key | grid | edit mode |
|---|---|---|
| Up / Down, PageUp / PageDown, Home / End | move the selected row; Shift extends; Ctrl moves only the cursor | move the selected cell |
| Left / Right | scroll sideways (Shift: 20x more) | move to the previous / next editable column |
| Shift+arrows | extend the row range | extend a rectangle of cells from the anchor |
| Ctrl+arrows | | add the next cell to the selection |
| Shift+Space / Ctrl+Space | | select the rows / columns of the selected cells |
| Ctrl+A | select all rows | select all editable cells |
| Ctrl+C | copy the selected rows with a header line (tab separated) | copy the selected cells |
| Enter, double click | accept (return the selection) | accept (returns the modified entries) |
| Space (search box empty) | select the next row and accept; Shift+Space previous | |
| F2 or F5 (F5 is new) | edit mode on | open the advanced editor for the selected cells |
| Esc | cancel (nothing applied) | leave edit mode |
| Ctrl+V | | paste one value into all selected cells, or a block from the top left |
| Delete | call the command's delete callback with the selected rows (when it has one) | the same for the rows of the selected cells |
| Tab, Alt+D | swap between grid and search box | |
| Up / Down in the search box | move into the grid | |
| F4 / the arrow | search history | |
| Ctrl+E | export the current view as CSV | |
| Ctrl + / Ctrl - | zoom | |
| Alt+S | cycle over the monitors (1 monitor: maximise / restore) | |
| click a header, Shift+click | sort (three keys, newest first) / remove from the sort | |
| drag a header border, double click it | resize / fit the column | |
| mouse wheel, Shift+wheel, drag the thin scrollbars | scroll | |

The search box takes the whole query DSL (`docs/query-dsl.md` of the desktop repo; `core/Filtering/FilterQueryParser.cs`): terms,
`!exclude`, `"phrases"`, `e"exact"`, `glob*`, `$column:value`, `>50`, `$area:<100`, `#selection set`, `a || b`, `$column` to show only a
column, `2$column` to put it second.

## Differences from the old grid (deliberate)

* Entering edit mode selects the cell under the cursor (first editable column), so F2 twice opens the advanced editor straight away.
* Clicking a read-only cell in edit mode does nothing; arrows skip read-only columns following the *displayed* column order.
* Selected rows come back in view order (the old grid returned them in reverse selection order).
* Escape returns an empty list even when edits were made (the old grid returned the modified entries although it had discarded the edits).
* An empty search restores the natural column order (the old grid kept the last reordering).
* Cells changed in this session carry a small dot until they are applied.
* Text the monospace face lacks (CJK, symbols) is drawn with a fallback face; accents are fine.

## Modeless grids

A modal grid blocks Revit until it closes, so a command can only act after the user is done. A modeless grid stays open next to Revit.
It lives on Revit's UI thread, owned by Revit's main window (so it floats above Revit but not above other applications), and everything
that needs the Revit API goes through one `ExternalEvent` (`ApiDispatcher`); nothing ever blocks the UI thread waiting for it.

```csharp
// a command that only acts on the chosen rows: one call, modeless when available, blocking as before otherwise
CustomGUIs.DataGridNavigator(gridData, columns, initialSelectionIndices,
    selectedRows => { foreach (var v in CustomGUIs.ExtractOriginalObjects<View>(selectedRows)) uidoc.RequestViewChange(v); },
    onEditsApplied: () => ViewDataCache.InvalidateDocument(doc, "views"));
```

* Enter and double click call the action with the selection *inside a valid API context*, then close the grid. Ctrl+Space (outside edit mode) runs the same action and keeps the grid open; in edit mode Ctrl+Space / Ctrl+S apply the edits and select the rows, also keeping it open.
* In edit mode every paste or advanced edit is applied to the model at once in one transaction (`ApplyCellEditsToEntities`), then
  `onEditsApplied` runs. Only one grid can be in edit mode at a time because the pending-edit state is shared.
* Entries are tagged with the document the grid was opened for (`__Document`), so switching documents cannot send edits to the wrong one;
  a grid closes with its document.
* Calling the same command again brings the open window to the front instead of opening a second one. Exception: `DataGrid` (DD) opens a new grid every time (`allowMultiple`, cascaded 32 px down-right so they do not stack), so several tables can stay open side by side.
* `ModelessGrid` (returned by `DataGridModeless`) has `Close()`, `Activate()`, `Refresh(entries)` and a `Closed` event.
* Converted so far: `OpenViewInDocument`, `OpenSheetInDocument`, `OpenSheetsInDocument`. Commands whose code continues after the grid
  with a transaction on the result should keep the blocking `DataGrid()`; converting them means moving that code into the callback.

## Testing

| layer | where | how |
|---|---|---|
| session logic, keys, selection, paste, sort | `core/tests/GridSessionTests.cs` | `dotnet test core/tests` (no Windows needed) |
| filter engine equals the original | `core/tests/RowFilterDifferentialTests.cs`, `ReferenceRowFilter.cs` (frozen copy) | same |
| real keyboard and mouse in real Revit | `tests/vm/grid/` | see below |

`tests/vm/grid/run-all.sh` hot-reloads the current build into a warm VM (`tests/vm/ci.sh --hold`, Revit started with
`revit-up.ps1`), then runs every scenario in `tests/vm/grid/scenarios/` in **both** modes. A scenario is a job (C#, runs inside Revit and
opens the grid with synthetic or real data) plus a steps file (JSON, run in the interactive session with real `SendKeys` and mouse
events, checking the window title after each step) plus the result the job must return. The same scenario runs against the old and the
new grid, so a difference in behaviour shows up as a diff, not as a guess. Edit scenarios use real Revit sheets and check the model
afterwards.

```
RUN=<run id of your VM> tests/vm/grid/run-all.sh                 # everything, both modes
RUN=<run id> tests/vm/grid/run-scenario.sh nav wpf               # one scenario, one mode
RUN=<run id> tests/vm/grid/push-dev.sh --build                   # build + hot-reload only
```

`RevitBallet.Core` is now loaded privately by the hot-reloaded runtime on .NET 8 (Revit 2025+), so changes in `core/` hot-reload too; on
Revit 2024 and older they need `tests/vm/grid/install-dev.sh` (copies the build over the installed add-in and restarts that Revit) or the
normal `tests/vm/ci.sh` run.

## Verified

Last full run, 2026-10-11, HEAD of branch `datagrid-ui`: `core/tests` 137 passed, `tests/host` 50 passed, `commands` builds for 2020-2026, and the 17 real-input
scenarios of `tests/vm/grid/` (see its README) pass on **every Revit year 2020, 2021, 2022, 2023, 2024, 2025, 2026** with the new grid; on 2026 the 14 scenarios that
apply to both grids also pass against the legacy grid with the same expected results (a parity check, not a claim that both look alike).
Not covered: more than one monitor, display scaling other than 100 %, a real GPU (the VMs run without one), and the commands that
build their own `DataGridView` (`ExportToPDF`, `ExportToDWG`, `ListBoundingBoxCoordinates`, `ManageViewFiltersOnViewsOrViewTemplates`, ...), which were not touched.
