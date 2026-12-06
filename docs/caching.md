# Caching whole-model lists

Pickers (sheets, views, family types, levels, ...) show lists that take 50 ms to several seconds to build on a big model. They are cached between runs.

## Mechanism

- `commands/ModelCache.cs`: `ModelCache.GetOrBuild(doc, key, CacheKind, build)`. Rows hold plain values and `ElementId`s only (never `Element` references, they die on sync). The caller gets a clone.
- `commands/ViewDataCache.cs`: the older sheet/view cache (same idea, validated by `DocumentChanged` versions; fingerprint scan as fallback if the handler cannot attach).
- Kinds: `Views` (views, sheets, viewports, templates), `Types` (element types and families; also bumped by any element added or deleted because type lists show counts), `Catalog` (levels, groups, view filters, selection sets, revisions, links, materials).
- One `DocumentChanged` handler per Revit application. It does id lookups in HashSets and bumps a per-document, per-kind version. It reads no model data, except the class of up to 200 added elements; a bigger batch bumps every kind.
- A synchronise with central, or closing the model, drops everything for that document. Reload latest is part of a synchronise.
- Worksets are not elements and `DocumentChanged` does not report them: workset lists are not cached.
- Rebuild is lazy: on the next open, on the thread already running the command.
- Log lines: `[ModelCache] <key> hit|built in N ms` in `addin.log`.

## Measured (Revit 2022, 246 sheets, 1329 views)

| | cold | warm |
|---|---|---|
| Sheets list | 0.5 s | 16-25 ms |
| Family types list | 4.5 s first, 0.8 s after | 0 ms hit |
| Validity check (old fingerprint scan) | 90-120 ms | 0 ms (versions) |

## Background threads: not used, documented fallback

Default: **no model reads on a background thread.** The event handler only records what changed and rebuilds happen on the next open.

What was measured (Revit 2022, read-only): a plain background thread can call `FilteredElementCollector`, `GetElement`, read names and parameters, both inside a running script and later with no API context active. Reading view names for 3 s ran at about the same rate alone and in parallel with the UI thread doing the same (UI 60,244 reads alone, 57,247 in parallel; background 55,154 alone, 56,712 in parallel). So a busy UI thread does not lock a background reader, and the reader does not stall the UI.

What was NOT measured, and why it is not the default: Revit documents the API as main-thread only. A background read while the model is being modified or regenerated (synchronise, reload latest, undo, a long command) could return half-updated data or crash Revit. Other Revit years (2023-2026) are untested.

If a list ever gets too big to rebuild lazily, enable a background rebuild like this:

1. Snapshot at a version number; if the version changed during the read, discard and retry.
2. Pause during `DocumentSynchronizingWithCentral` ... `DocumentSynchronizedWithCentral` and while a transaction is open.
3. Wrap every read in try/catch; replace the cache entry only with a complete, clean snapshot.
4. Prefer a time-sliced rebuild on the `Idling` event over a thread (stays on the API thread, UI stays responsive).
5. Heavy derived data (interactive 2D displays, big element caches) belongs in the separate Revit Ballet process, fed from snapshots, never reading the live model.

Before turning any of it on: stress test on a separate VM (background reads while the UI thread edits and regenerates; count exceptions and crashes).
