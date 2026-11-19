# Rubberduck Performance & Memory Report

Branch `feature/editor-productivity`, based on `feature/logging-diagnostics`. Measured in **real Microsoft Access 2024 (16.0.20326) x64**, Windows 10 Pro x64, 4 logical CPUs, with MZ-Tools 8 loaded alongside. All numbers come from the reproducible benchmark below. Nothing was estimated.

## 1. Method

| Tool | Purpose |
|---|---|
| `development\benchmark\New-SyntheticAccessDb.ps1` | Deterministic synthetic Access databases (seeded): 80% standard and 20% class modules, cross-module calls, class usage, loops, `Select Case`, `With`, error handlers, and typical inspection triggers. No real project content. |
| `development\benchmark\Invoke-RubberduckBenchmark.ps1` | Opens the database in a new Access instance and shows the VBE. Clicks Rubberduck > Refresh, then runs N edit/refresh cycles: each appends one comment line to 10% of the modules (a different set each cycle) and refreshes. Then closes the database and quits Access. Samples Private Bytes, Working Set, handles, threads and CPU every 250 ms, and **VBE UI-thread latency** (`SendMessageTimeout(WM_NULL)` round trip, 60 s cap). Reads parse, inspection and render durations, managed heap and GC counts from the Rubberduck log (no VBA code is logged). |
| `development\benchmark\HeapSnapshot` (ClrMD 2.4) | Non-invasive process snapshot (`PssCaptureSnapshot`). **Live** managed heap by type, marked from GC roots so uncollected garbage is not counted. `--who <type>` lists referencing fields; `--path <type>` prints GC-root retention paths. |
| `development\benchmark\Compare-Benchmarks.ps1` | Builds the before/after tables below. |

| Project | Modules (std/class) | Procedures/module | Lines |
|---|---|---|---|
| small | 10 (8/2) | 15 | 1,630 |
| medium | 80 (64/16) | 25 | 21,360 |
| large | 250 (200/50) | 40 | 105,550 |
| xlarge (stress; generator and harness only, see Remaining risks) | 500 (400/100) | 40 | 211,100 |

"Before" is `feature/logging-diagnostics` (upstream behaviour) plus log-only instrumentation. "After" is this branch. Same machine, same databases, same script, with nothing else running.

## 2. Findings, ranked by severity

| # | Severity | Finding (verified) | Evidence | Fix |
|---|---|---|---|---|
| **P2** | Critical (UI freeze) | Inspection results were added one by one to an `ObservableCollection` behind a sorted, grouped, filtered `ListCollectionView` **on the UI thread**. Each Add re-processed the view. | large: *"Inspection results rendered on the UI thread in 338,808 ms"* (42,903 results) per parse; VBE UI latency capped at 60 s repeatedly | `BulkObservableCollection.ReplaceAll/RemoveAll`: one `Reset`, so the view sorts and groups once |
| **P4** | Critical (stall) | Code Explorer and Code Metrics re-synchronised their trees on **every** `ResolvedDeclarations` with per-node linear searches over all declarations of a folder (members × all declarations). Code Metrics did this even when its window was never opened. The parser waits for these handlers. | Slow-handler log: `CodeMetricsViewModel.OnStateChanged took 86,978ms`, `CodeExplorerViewModel.HandleStateChanged took 77,631ms` (large, 25 modules edited) | Component nodes synchronise against their own module's declarations only (same matching rules; outer list consumed exactly as before) |
| **P1** | High (CPU, quadratic) | `Declaration.AddReference` scanned all existing references of the declaration (`FirstOrDefault`) for each new one: quadratic for heavily used members. | Unit benchmark: 30,000 references to one declaration **223,484 ms → 299 ms**; large: "Resolved references" 56–74 s | Hash lookup (`TryGetStored`) with identical replacement criteria |
| **P3** | Medium (memory retention) | `ConcurrentBag<T>` (inspection results, unresolved members, undeclared declarations, …) keeps per-thread lists in thread-pool threads' `ThreadLocal` slots until a gen-2 GC plus finalizer pass (only 7–14 gen-2 GCs per run). The results reference declarations and whole parse trees. | GC-root path (before the fix): `ThreadLocal<ConcurrentBag<IInspectionResult>>…LinkedSlot → DeclarationInspectionResult → SubStmtContext → … StartRuleContext` | `ConcurrentQueue<T>` (no thread-local storage; same Add/enumerate semantics; no caller used bag-only APIs). Regression test fails on the old code and passes on the new. |
| **P7** | High (memory leak) | After closing a database its declarations and parse trees stayed alive: Code Metrics listeners kept the last `DeclarationFinder`, and parse-tree inspection listeners kept their collected contexts until the next inspection run, which never came once no project was open. Found with `HeapSnapshot --path` GC-root paths. | Live heap after close (large): **1,182 MB**, 535 MB of it ANTLR trees | Metrics materialized, then listeners reset (finder released). Inspection listeners cleared after every run and when there is nothing to inspect. Two regression tests, both failing on the old code. |
| **P5** | Medium (memory) | Every `Declaration` (including about 70k declarations loaded from type libraries) allocated a `ConcurrentDictionary` for references (31 buckets plus 4 × CPU lock objects), and a constant 18-element `_neverArray`. `References` copied all keys under all locks on every call. | Heap (large): 71k dictionaries, 515k lock objects, 71k `DeclarationType[]` ≈ 45 MB | `LazyReferenceSet` (created on first reference, concurrency 2); `_neverArray` static |
| **P6** | Low (log noise) | Superseded command-bar evaluations logged `TaskCanceledException` as ERROR. | Rubberduck log at every load | Cancellation is rethrown, not logged as an error |

### Investigated, measured, not changed

| Area | Result |
|---|---|
| COM references (RCWs) | 694 RCWs at idle → 712–952 during work → **back to 694 after closing the database**. No RCW leak. |
| Handles / threads | Peak 1.7k–2.5k handles and 43–79 threads (thread pool during parallel parse/inspections), both returning after the work completes. No leak. |
| Parse-tree size | ANTLR trees are about **8.5 KB per line of VBA** (large: 576 MB of 1,352 MB live). They are needed for inspections and refactorings. On **32-bit Office** (2 GB user address space by default) about 150–200k lines already exhaust memory, which is the most plausible historical crash on large projects. Not changed: reducing it means grammar or architecture changes (see Remaining risks). |
| Event subscriptions | The handlers found (parser-state subscribers, selection service) are unsubscribed on dispose. The new components unsubscribe and stop their timers on shutdown. |
| `InspectionResultsViewModel` on `Ready` | Walks all parse trees synchronously on the parser thread before running inspections in parallel (8.4 s, large). It blocks the parser thread, not the UI. Left as is to avoid changing threading semantics; documented. |

## 3. Before / after

### small

| Metric | Before | After |
|---|---:|---:|
| Initial load (open to parsed + inspected), s | 18.3 | 18 |
| Initial parse, ms | 4698 | 3812 |
| Initial inspections, ms | 790 | 685 |
| Inspection results rendered on UI thread, ms | 126 | 45 |
| Inspection results | 703 | 703 |
| Edit/refresh cycle (10% modules), avg s | 2 | 1 |
| Re-parse per cycle, avg ms | 1387 | 812 |
| Peak Private Bytes, MB | 489.1 | 449.6 |
| Peak Working Set, MB | 561.2 | 504.1 |
| Live managed heap after load, MB | 112 | 86 |
| Live managed heap after cycles, MB | 123 | 94 |
| Live managed heap after closing the database, MB | 114 | 41 |
| Private Bytes after closing the database, MB | 483.8 | 416.7 |
| Peak handles | 1734 | 1767 |
| Peak threads | 57 | 64 |
| Avg CPU during cycles, % of machine | 16.3 | 29.3 |
| Max VBE UI-thread latency, ms (probe timeout 60000) | 669.7 | 187 |
| UI stalls > 250 ms (count) | 13 | 0 |
| Access exit after Quit, s | 3.2 | 3.3 |
| Errors in log | 0 | 0 |

### medium

| Metric | Before | After |
|---|---:|---:|
| Initial load (open to parsed + inspected), s | 45.3 | 34.7 |
| Initial parse, ms | 13817 | 14097 |
| Initial inspections, ms | 4693 | 4449 |
| Inspection results rendered on UI thread, ms | 9429 | 473 |
| Inspection results | 8820 | 8820 |
| Edit/refresh cycle (10% modules), avg s | 35 | 10 |
| Re-parse per cycle, avg ms | 17436 | 6057 |
| Peak Private Bytes, MB | 931.7 | 927.5 |
| Peak Working Set, MB | 1006.9 | 985.8 |
| Live managed heap after load, MB | 347 | 318 |
| Live managed heap after cycles, MB | 448 | 409 |
| Live managed heap after closing the database, MB | 315 | 42 |
| Private Bytes after closing the database, MB | 764.2 | 742.9 |
| Peak handles | 1946 | 1901 |
| Peak threads | 57 | 54 |
| Avg CPU during cycles, % of machine | 21.8 | 28.6 |
| Max VBE UI-thread latency, ms (probe timeout 60000) | 14037.7 | 1484 |
| UI stalls > 250 ms (count) | 40 | 22 |
| Access exit after Quit, s | 3.2 | 3.3 |
| Errors in log | 0 | 0 |

### large

| Metric | Before | After |
|---|---:|---:|
| Initial load (open to parsed + inspected), s | 265.6 | 132 |
| Initial parse, ms | 93790 | 85961 |
| Initial inspections, ms | 22886 | 21153 |
| Inspection results rendered on UI thread, ms | n/a | 2471 |
| Inspection results | 42903 | 42903 |
| Edit/refresh cycle (10% modules), avg s | 397 | 75 |
| Re-parse per cycle, avg ms | 262429 | 59382 |
| Peak Private Bytes, MB | 3564.5 | 2634.9 |
| Peak Working Set, MB | 3167.3 | 2643.2 |
| Live managed heap after load, MB | 1352 | 1304 |
| Live managed heap after cycles, MB | 1820 | 1751 |
| Live managed heap after closing the database, MB | 1182 | 109 |
| Private Bytes after closing the database, MB | 2340.9 | 2215.4 |
| Peak handles | 2533 | 2621 |
| Peak threads | 79 | 72 |
| Avg CPU during cycles, % of machine | 27.1 | 36.8 |
| Max VBE UI-thread latency, ms (probe timeout 60000) | 60027.1 | 9871.7 |
| UI stalls > 250 ms (count) | 194 | 275 |
| Access exit after Quit, s | 7.2 | 5.9 |
| Errors in log | 0 | 4 |

Notes:
- The large "before" render time (338,808 ms, then 294,798–318,449 ms per cycle) is taken from the Rubberduck log. The harness's 120 s render wait (now raised) expired first, so it shows n/a in the table.
- "UI latency" is how long the VBE's UI thread took to process a no-op message. 60,000 ms is the probe's cap, meaning the VBE was frozen for at least a minute.

## 4. Regression tests

| Test | Guards |
|---|---|
| `DeclarationReferencesTests` (10) | P1/P5: lazy set semantics, replacement criteria, concurrency, 30k references < 3 s (old code: 223 s) |
| `BulkObservableCollectionTests` (5) | P2: one Reset; 40k items into a sorted, grouped, filtered `ListCollectionView` < 5 s |
| `InspectorRetentionTests` (1) | P3: results collectable after one full GC without a finalizer pass. **Fails on the old code**, passes on the new. |
| Existing suites | All Code Explorer (660), inspection and resolver tests pass unchanged |

## 5. Remaining risks
- **32-bit Office:** large projects are still memory-heavy (parse trees). 64-bit Office is strongly recommended for projects over about 100k lines.
- `InspectionResultsViewModel` parse-tree walk runs on the parser thread (above).
- Initial parse and resolution of very large projects still take minutes (large: 132 s). The xlarge (211k lines) database and harness are included, but its full before/after run (about 2 hours) was not completed in this session.
- Peak Private Bytes while editing large projects is still high (2.6 GB: live parse trees of all modules plus the CLR's reserved heap). The leak is fixed (the live heap returns to about 110 MB after closing the database), but the CLR does not return all reserved memory to the OS immediately.
