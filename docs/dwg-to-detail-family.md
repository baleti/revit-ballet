# DWG to detail-item family (`DwgToDetailFamily`)

Converts a DWG (selected linked import, or chosen in a file dialog) into a Generic Detail Item `.rfa`.

- Imports the DWG into a scratch family document (the project is never touched), reads the import geometry and recreates it:
  lines, arcs, circles (two arcs), polylines, splines as detail curves; planar hatch solids as filled regions.
- One line-style subcategory per DWG layer (names sanitized; `Options.LayerMap` maps layers to fewer styles, `StylePrefix` prefixes them).
- Text: Revit outlines DWG text on import, so strings are recovered from a DXF (the file itself, or a `.dxf` next to the DWG) as text notes.
- Saves the `.rfa`, reopens it and reports counts (curves, regions, text notes, leftover imports, styles); optional load into the active project.
- Skips curves shorter than Revit's short-curve tolerance; the report lists skipped items.

Automation: write `%APPDATA%\revit-ballet\runtime\dwg2family.json` (`{"dwg":..,"rfa":..,"load":false}`), invoke the command via `/v1/commands/DwgToDetailFamily/invoke`; the result lands in `runtime\dwg2family.result.txt`.
Test: `tests/dwg2family/` (synthetic DXF generator, guest script). Verified on Revit 2025 and 2026 in the offline VM.
Layer colour, weight and line pattern (dashed layers) are copied to the line styles. Text inside blocks follows the INSERT transform (position exact, also for mirrored inserts; a single-axis mirror cannot be reproduced because Revit text cannot be mirrored). Not covered: per-entity colour/lineweight/linetype overrides (Revit exposes that an override exists but not its values, so each distinct override becomes a separate line style "<layer> (override n)"; its colour is recovered from the sibling DXF for LINE, LWPOLYLINE, ARC, CIRCLE and SPLINE entities (a DXF linetype override maps to the matching IMPORT-<name> pattern; a lineweight override maps to Revit weights 1-5 with the thresholds measured on the import (<=0.56 mm 1, <=0.85 2, <=1.30 3, <=1.79 4, above 5))), hatch patterns, per-entity linetype overrides, blocks as nested families, DWG-only text.

## How to run it (manual)
1. For text, hatch colours and per-entity colours/linetypes/lineweights save a DXF copy with the same file name beside the DWG (`Sky-Frame.dwg` -> `Sky-Frame.dxf`): either `DXFOUT` in AutoCAD, or `powershell -ExecutionPolicy Bypass -File tools\dwg-to-dxf-sibling.ps1 "C:\path\Sky-Frame.dwg"` (uses the AutoCAD Core Console, never touches the DWG).
2. In Revit run **Dwg To Detail Family** (InvokeAddinCommand, or the keyboard shortcut once assigned), pick the DWG, then choose where to save the `.rfa`.
3. The command never writes into the project except the optional family load; the `.rfa` is written to a temp file, reopened and checked, then swapped in (an existing file is kept as `.rfa.bak`).
4. The report (also in `runtime\dwg2family.result.txt` for automation) lists curves, filled regions, texts, line styles and, if no `.dxf` was found, a note that text was not recreated.

Notes: hatch fill colour is read from the sibling DXF (HATCH entities; true colour or ACI 1-9/250-255, BYLAYER uses the layer colour) and matched to the imported solids by bounding box; all 255 palette colours are mapped. Revit's own import applies a DXF header `$DIMLFAC` to all geometry; the command inherits that (same as a direct import), so a drawing with DIMLFAC other than 1 comes in scaled, and the command applies the same factor to the DXF text and hatch positions. Text heights outside Revit's 0.2525-413.6451 mm range are clamped (Revit would otherwise open a blocking error dialog) and the report says so.

Layers that are off or frozen in the drawing are not converted (Revit import option VisibleLayersOnly for curves and hatches; the DXF text/hatch readers skip the same layers); Options.VisibleLayersOnly = false converts everything.

Safety summary: the output must be an absolute .rfa path in a writable folder and must not be open in Revit; a run that produced nothing, or that Revit rolled back, never replaces an existing family; the saved temp file is reopened and its counts checked before the swap; an existing target is kept as `.rfa.bak` with two older generations `.rfa.bak.1` and `.rfa.bak.2` (the third oldest is dropped); every refusal writes `%APPDATA%\revit-ballet\diagnostics\DwgToDetailFamily_<timestamp>.txt`. Test fault injection only works while `runtime\dwg2family.testfaults` exists.

## Verification and layout
- Verified in the offline Revit VM on Revit 2021, 2022, 2023, 2024, 2025 and 2026 (2020 compiles but the VM has no 2020 family templates). Suites: `tests/dwg2family/*.ps1` (safety, guard, sweep, verify, env, fulldisk, attr, text/hatch regression with 20 DXF fixtures, review-fixes, backup chain, concurrent, crash, open-every-output sweep); fixtures come from `tests/dwg2family/make_*.py` (ezdxf, synthetic only).
- Without Revit: `cd core/tests && dotnet test` runs the DXF reader tests (`core/Dxf/DxfText.cs`: text with INSERT/DIMENSION/MULTILEADER transforms, hatch boxes, override segments, layer table, palette; randomised transform tests; a fuzz test that must never throw), the matching rules (`core/Dxf/MatchRules.cs`) and the file-level save logic (`core/Safe/SafeFileSwap.cs`: validation, folder probe, stale-temp sweep, three backup generations with undo on failure).
- `tests/dwg2family/build-all-years.sh` builds 2020-2026 and must pass before a dll goes to a test VM; `tests/dwg2family/stage-lane.sh <year>` stages the guest folder and starts that Revit year on lane2 (kills the auto-started Revit 2024 first).
- Known limits: hatch patterns become solid regions (colour kept); per-entity overrides need the sibling DXF; text, hatch colours and overrides come only from a same-name .dxf next to a DWG; a drawing whose DXF header `$DIMLFAC` is not 1 imports scaled like a direct Revit import; single-axis mirrored text cannot be reproduced; with no automation arguments the command opens a file dialog (automation lanes create runtime\dwg2family.noui so such a job fails fast instead of blocking the agent).

Size limits (measured in the VM): Revit's curve creation cost grows with the number of curves already in the family, so time is roughly quadratic: 6000 curves 41 s, 10000 about 2 min, 20000 about 10 min. `Options.MaxCurves` (default 25000, args key `maxcurves`) refuses bigger drawings before any work is done. Drawings whose extents exceed 1E9 units (checked in the sibling DXF) are refused too: Revit's import would open a blocking dialog. Block nesting deeper than 4 levels is not expanded for text (the report says how many inserts were skipped).

Entities a detail family cannot hold (IMAGE, OLE objects, WIPEOUT, underlays, 3D solids/surfaces/meshes, lights) are counted from the sibling DXF and named in the report note (`not recreated ...: 2 IMAGE`), so nothing is lost silently.

If the output path is a symlink, the save replaces the link with a regular file holding the new family and keeps the old link as `.bak`; the file the link pointed to is not modified (measured on Linux; no data is lost).

On Windows (measured in the VM) a symlinked output file is refused by the OS replace call: the save reports the error and leaves the link and its target untouched. A folder junction works normally (new file lands in the real folder, backup beside it).

Loading into the active project never saves, synchronises or closes that project (only Revit's own load transaction touches it, so it is undoable); if a family of the same name is already in the project it is overwritten, including type parameter values, because the point of reloading is to replace it.

## Save safety guarantees (what the code enforces)
1. The output path is validated first and refused when: empty, not `.rfa` (also `x.rfa.`, `x.rfa:s`), relative or drive-relative, too long for the backup names, an existing folder, a reserved device name (CON, NUL, COM1...), the source drawing itself, a family currently open in Revit, or in an unwritable folder.
2. The new family is built and saved to a temp file `~dwg2fam-*.rfa` beside the target, reopened, and its counts compared with what was created. Any mismatch or Revit error leaves the target untouched.
3. Only then `SafeFileSwap.Commit` swaps it in: a cross-process `.swap.lock`, up to three backup generations (`.bak`, `.bak.1`, `.bak.2`), an empty or same-path temp is refused, a failed replace is undone (target restored first), and a crash mid-swap is repaired before the next save.
4. Stale temp and probe files are swept; the report names every written or skipped item and never claims success after a failure ("the family WAS written" when only the project load failed).
5. The user's project is never saved, synchronised or closed. Symlink output: refused by Windows (nothing changes); junctions work.

The sibling `.dxf` is matched by name only: if it is more than 2 seconds older than the `.dwg`, the report note carries a WARNING (the drawing changed after the DXF copy was made, so text, hatch colours and overrides may not match). Save a fresh DXF copy and run again.

Network folders: if the share disappears between the verified temp file and the swap, the existing family stays byte-identical and an error is reported (checked in the VM with a real SMB share); a leftover `~dwg2fam-*.rfa` temp is swept on the next save. Test-only faults (`count`, `error`, `pausecommit`, ...) are honoured only while `runtime\dwg2family.testfaults` exists.

## Size limits (all refuse or skip with a clear note, nothing half-written)
- Curves: at most 25000 (curve creation is quadratic; 6000 take ~41 s, 20000 ~10 min). Override: `maxcurves` in the arguments file.
- Filled areas (hatches): at most 10000 (2000 take ~38 s, 6000 ~167 s of build time). Override: `maxfaces`.
- Text notes: no limit (linear, 15000 notes in ~100 s).
- Sibling DXF: not read above 250 MB (the readers keep several copies in memory); extents above 1E9 are refused (Revit's own import would open a blocking dialog); binary DXF is reported, not read.

## Report notes (nothing is lost silently)
The report note names what was NOT carried into the family (or assumed): units (a drawing without $INSUNITS is taken as millimetres); layers that are off or frozen (left out); curves that could not be drawn (very short, infinite lines, 3D geometry not drawable flat: counted and noted); no sibling `.dxf` (text/colours missing); stale `.dxf` (older than the `.dwg`); binary DXF; DXF above 250 MB; external references (xrefs) that are not part of the drawing; entities in paper space (layouts); entity types a detail family cannot hold (IMAGE, OLE, WIPEOUT, underlays, 3D solids/meshes...); skipped short curves and unreadable hatch faces (counts).
