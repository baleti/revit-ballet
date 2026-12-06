# Data grid tests in real Revit

Real keyboard and mouse input against the real grid inside a real Revit, in a warm VM (your own: `tests/vm/ci.sh --hold`, never another
agent's). Every scenario runs against the new WPF grid (`wpf`) and, where it makes sense, against the old WinForms one (`legacy`), so a
difference in behaviour is a diff in the output, not a guess. The design and the keys are in `docs/datagrid.md`.

```
export RUN=<run id of your VM>                       # as printed by ci.sh --hold
tests/vm/grid/push-dev.sh --build                    # build + hot-reload (commands and RevitBallet.Core; Revit 2025+ only)
tests/vm/grid/run-all.sh --no-reload                 # every scenario, both modes
tests/vm/grid/run-all.sh --no-reload --modes wpf nav mouse
tests/vm/grid/run-scenario.sh edit-paste legacy      # one scenario, one mode
tests/vm/grid/run-matrix.sh --modes wpf 2024 2026    # per Revit year: install the build, restart that Revit, run everything
```

`install-dev.sh` (YEAR=2024 ...) copies the build over the installed add-in (signed with a throwaway certificate by
`../guest/trust-and-sign.ps1`) and restarts that year's Revit: needed once after the stable shell changes, and for every change in `core/`
on the .NET Framework years (2020-2024), because only the .NET 8 runtime context loads `RevitBallet.Core` from the hot-reload folder.

## A scenario

`scenarios/<name>.cs` is a C# job for the agent (runs inside Revit): it builds data (`MakeRows`, `MakeWide`, or real sheets/views from the
document), opens the grid (`Grid(...)`, `DataGridNavigator`, `DataGridModeless`) and returns a string. The shared helpers are in
`jobs-prelude.cs`.

`scenarios/<name>.steps.json` is what the user does, run by `guest/grid-steps.ps1` in the interactive session with real `SendKeys` and
mouse events. After a step the window title is checked against `expect` (a regex); the title carries the counts:
`Selected: 3, Filtered: 111, Total: 3000 [EDIT MODE] (2 pending edits)`. Steps: `waitwin`, `wait`, `keys`, `clip` (put text on the clipboard),
`click` / `dblclick` / `drag` / `wheel` (coordinates relative to the grid window), `mods` (shift/ctrl for the next click), `shot`,
`closeall`, `title`; `"only":"wpf"` or `"legacy"` limits a step to one grid.

`scenarios/<name>.expect` is a regex the job's return value must match; `scenarios/<name>.only` restricts the scenario to one grid;
`scenarios/<name>.after.cs` (modeless scenarios) is a second job that runs after the steps, inspects Revit and closes the grid.

Screenshots land in `out/` (git-ignored).

## Pitfalls that cost time

* One scenario at a time per VM. Do not run `gps.sh` / `gjob.sh` against the VM while a batch runs.
* Do not edit a bash script while it is running (bash reads it as it goes).
* A job that opens a modal grid blocks Revit until the grid closes: if a scenario fails half way, the next one starts with `closeall`.
* PowerShell variable names are case-insensitive: a local `$steps` silently replaced the `[string]$Steps` parameter once.
* Placeholder sheets (`ViewSheet.CreatePlaceholder`) cannot be opened with `RequestViewChange`; use real views for that.
