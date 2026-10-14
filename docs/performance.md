# Performance status

Consolidated from the 2026-09 deferred-performance log and the 2026-10-07/08
investigation reports. The per-pass reports, raw samples (840-sample matrices),
CPU/GC profiles and evidence JSON were removed from the tree; they remain in git
history (see "History" below). Remeasure before choosing an optimization, and
never relax a budget to obtain a pass.

## Acceptance gates (unchanged)

Gates are enforced by tests/scripts, not by this document; read the numbers there.

- **Bulk edit** — `apps/msheet/tests/webview/bulk-edit-performance.test.ts`
  (`npm run bench:bulk-edit`), VLRP fixture: 9,989 rows × 13 fields, 107,384
  stored cells, 129,857 selected positions. Targets: paste < 1,000 ms; clear,
  undo-clear and redo-clear < 500 ms; paste main-thread gap < 200 ms;
  interaction latency < 200 ms; handler < 16 ms; input-to-observed-frame < 100 ms.
- **Autosave** — `apps/msheet/tests/webview/persistence-performance.test.ts`
  (`npm run bench:persistence`): edit-to-complete-save **< 1,500 ms** and
  main-thread gap **< 75 ms**, plus strict native decoding and IndexedDB restore.
- **Bundle** — `scripts/check-build-budgets.mjs` (`npm run check:bundle-size`).
- Resource limits, atomicity, cancellation, ownership and save integrity are
  correctness requirements, not performance trade-offs.

Use the repo-local `msheet-bun-webview` skill, ephemeral storage, an idle machine,
and never run timing benchmarks alongside builds or test suites.

### Opening and heap diagnostics (M3 instrumentation)

These tools have no budgets and do not run in ordinary tests or `verify:change`:

- `npm --workspace @msheet/app run bench:open` builds a separate compiled app
  under `.tmp/open-bench-dist` and runs Bun.WebView. It writes
  `.tmp/open-performance.json` (override with `MSHEET_OPEN_RESULTS`) and prints
  a table for native file import, XLSX file import and IndexedDB startup reopen,
  each at 100k/1M typical cells and 500k all-formula cells. Fixtures use the
  native-capacity profile and public commands; their construction is untimed.
  File timing starts at the file chooser's change-event handoff through
  `WorkbookOpenButton`; reopen timing includes navigation/module load. Both end
  after the restored grid is published and two animation frames have run.
- `bench:open:build` only builds the instrumented app. Its Vite plugin wraps
  existing preparation/phase boundaries; release and dev modes install no hook.
  M1 counts the shared sync/cooperative document generator separately from XLSX
  import transactions. Native file import and startup reopen each have one document preparation.
  Native import carries the prepared state through canonical serialization into
  the new session; startup adopts without encoding or rewriting stored bytes.
  XLSX retains its adapter import transaction and native persistence path, with
  additional imports possible for hidden-row recovery.
- M2 spans are inclusive wall time, overlap when nested, and include scheduler
  waits for cooperative work. Formula ordering/evaluation and dependency-index
  finalization use existing calculation boundaries. M3 uses Long Tasks when
  available, otherwise rAF gaps (a scheduling-gap proxy, not task CPU duration).
  M4 samples `performance.memory.usedJSHeapSize` at rAF/phase boundaries, names
  that API in results, and reports `null` when WebKit exposes no JS heap API.
  Synchronous peaks between samples and worker heaps are not captured.
- Serve `apps/msheet/tests/perf-pages/worker-heap-cap.html` as a plain static
  page and open it in Chrome, then click Start. M5 retains about 2 GiB of dense
  JS double arrays on the main thread and allocates the same in a worker until
  failure. `?mainMiB=16&chunkMiB=1` provides a smaller smoke setup. The page and
  console report acknowledged payload bytes (object overhead excluded), errors
  and survival evidence. The last report persists in localStorage for reload
  after a crash. Tab death requires external observation; an error or missing
  worker heartbeat does not prove worker death. Run this alone on an idle host.
- `npm --workspace @msheet/workbook-runtime run bench:heap` bundles the Node
  entry and runs Node with `--expose-gc`. M6 builds 100k typical cells, retaining
  the runtime built through five 20k public-command batches. It writes a V8
  snapshot and `summary.json` under `.tmp/heap-breakdown`, then prints the top
  20 constructor/own-property shapes and incremental post-GC bytes per cell.
  Retained sizes use strong-edge dominators, excluding weak edges; conditional
  ephemeron liveness is not reconstructed. Same-shape nested retainers are
  deduplicated; different shape rows can overlap and must not be summed.

### Native opening (2026-10-14)

A compiled Bun.WebView control on the same compact-storage working tree, before
and after carrying one prepared load through native opening. One sequential
sample per path/profile, fixtures constructed outside timing, ephemeral storage,
and no concurrent builds or tests. Both profiles contain 100,000 stored cells;
the all-formula control uses 10,000 rows of the existing ten-column fixture.
Every result verifies calculated middle/tail values and name-box navigation.

| Profile / path | Before | After | Semantic preparations |
| --- | ---: | ---: | --- |
| Typical native file | 18.236 s | 5.876 s | 4 → 1 |
| Typical startup restore | 8.223 s | 4.373 s | 2 → 1 |
| All-formula native file | 34.029 s | 10.656 s | 4 → 1 |
| All-formula startup restore | 15.953 s | 8.374 s | 2 → 1 |

A separate after-change control opens 1,000,000 formulas in 111.598 s from a
native file and 88.015 s from startup storage, with one semantic preparation on
each path and verified calculated middle/tail values and navigation. There is
no paired pre-change browser result for this size. Longest main-thread gaps
are 110.205 s and 87.071 s respectively: the single reconstruction still blocks
interaction for a substantial time.

These controls establish pipeline gains, not a new latency budget or a pass of
the separate strict capacity test retaining full document snapshots. WebKit
exposes no JS heap API here, so sampled heap is unavailable.

### Latest acceptance results (2026-10-07, final production build)

Three sequential samples, not minima selected across attempts; all original
gates passed:

| Measurement | Samples (ms) | Target |
| --- | --- | --- |
| Paste | 943 / 933 / 965 | < 1,000 |
| Clear | 300 / 299 / 305 | < 500 |
| Undo clear | 178 / 197 / 179 | < 500 |
| Redo clear | 42 / 42 / 43 | < 500 |
| Paste main-thread gap | 140 / 141 / 142 | < 200 |
| Interaction latency | 83.8 / 86.8 / 76.8 | < 200 |
| Input-to-observed-frame | 73 / 76 / 65 | < 100 |
| Autosave | 709 / 800 / 738 | < 1,500 |
| Autosave main-thread gap | 68 / 72 / 65 | < 75 |

**Limited headroom caveat:** paste and the autosave main-thread gap pass narrowly.
The samples ran after completed browser suites with no concurrent heavy output and
do not guarantee worst-case behavior under arbitrary desktop load. Earlier
attempts in the same pass missed (paste 1,071 ms; reruns under load: paste
1,359 ms, clear 1,191 ms, autosave 2,193 ms) — expect flakes on a busy host and
rerun on an idle one before concluding a regression. No fixture, assertion or
limit was reduced to obtain the passes. (Older failing numbers from before the
October work, e.g. paste 1,684 ms / clear 1,174 ms / autosave 2,297 ms, are
superseded.)

**Bundle (2026-10-12 production build, bundle gates passing).** Measured with the budget
checker's gzip method (Vite's rounded output differs):

| Measurement | Result | Ceiling |
| --- | ---: | ---: |
| Total JavaScript | 3,650,479 B | 3,700,000 B |
| Total JavaScript gzip | 947,678 B | 960,000 B |
| Largest JavaScript | 1,487,930 B | 1,500,000 B |
| Largest JavaScript gzip | 394,406 B | 400,000 B |
| Largest CSS | 58,267 B | 59,500 B |

The largest chunk is still the ~1.49 MB runtime chunk, and Vite's >500 kB
chunk-size warning remains. (September's over-budget readings, e.g. increment 949
at 1,986 gzip bytes over, predate the October work and are superseded.) Rerun
`npm run check:bundle-size` after production changes; budgets may be tightened by
deliberate code-splitting, never raised to absorb growth.

## Retained optimizations (2026-10-07/08)

- **Clear / merge availability:** clear carries validated rectangles and visits
  stored content only; merge availability inspects geometry without building
  covered-coordinate mutation plans.
- **Calculation:** one private editor for deletions and replacement values,
  finalized after spill stabilization; unchanged results keep persistent roots;
  ASTs of literals/bare refs/unary/binary operators stay inside the evaluator
  (calls, names, ranges, arrays still copy); read collectors promote to dedup
  maps lazily. Fanout −34%, unchanged-result chain −40% (headless Bun controls).
- **Dependency index:** prunes column bounds as well as row bounds (1,024-formula
  horizontal chain: 18,455 node visits instead of 1,049,600); reverse-index
  edits are batched (branch-switch control 623 → 407 ms).
- **Session/renderer:** content reads and canvas content scopes survive
  selection-only changes; foreground cache uses content-aware keys.

## Superseded investigation: tail latency from ownership registration

Commit `4a809eb5` removed the WeakSet ownership registry described below.
These observations are historical; tail latency needs remeasurement against
the current implementation before choosing further optimizations.

Fanout/range edits occasionally stalled for hundreds of ms (e.g. 406 ms call in a
765 ms transaction in Chrome; 973 ms fanout outlier in Vitest). Established:

- Long calls come from the private ownership registry (`WeakSet.add`, backing
  table replacement); they reproduce in Node and Chrome, not in WKWebView samples.
  A fanout edit makes ~77.5k registrations.
- Pauses move between setup, warmup and measured edits depending on preceding
  branch churn, so they look like shifted GC/maintenance, not a steady
  range-execution cost. Major GC contributes in Chrome but does not explain every
  pause.
- **Rejected experiments (production unchanged):**
  - Partitioned private-WeakSet registry — lower per-call maxima, no net benefit.
  - Removing 10,001 temporary presence wrappers per fanout edit (77.5k → 67.5k
    registrations) — better fanout median/p95 but range tail after branch churn
    regressed (worst 30.4 → 133.5 ms). Any future allocation work must measure
    this mixed/churn control, not just fanout.
  - V2 range execution stays experimental.
- Historical next causal experiment proposed: a focused control for allocation by the
  ownership *guards* (they also allocate into the shared heap).

## Unresolved leads (all unmeasured unless stated)

Carried forward from the 2026-09 deferred-performance log. None has a target;
measure first, preserve exact semantics, and do not weaken atomic publication,
cancellation or ownership guards.

**Runtime / UI**
- M3 browser baseline (2026-10-12, bench:open in Bun.WebView/WebKit, compiled app): opening
  100k typical cells from a native file 9.1 s (4 document preparations, longest main-thread
  task 4.6 s), XLSX 12.5 s (3 + 1 import, 8.2 s), startup reopen 4.3 s (2, 4.1 s); 1M typical
  native 150.8 s (4, 81.1 s), reopen 62.1 s (2, 61.2 s); 500k all-formula native 132.7 s
  (4, 84.6 s), reopen 40.9 s. XLSX at 1M/500k fails: the 1,000,000-token XML cap applies on
  export as well as import. Phase timings were not captured yet. Headless Chrome: a dedicated
  worker has its own JS heap (main held 2 GB while the worker reached ~1.97 GB), but the
  worker stalled at ~1.97 GB without error, so a worker would likely give the engine less
  heap than the main thread; bytes per cell is the memory lever.
- Native 1M capacity (Node 24.13.1): dictionary-mode owned records plus the
  WeakSet ephemeron-table limit caused the failure; both are fixed. Default-heap
  committed save/strict reopen passes for 1M typical cells (6 numbers/2 texts/2
  formulas, 20k write batches): gzip/JSON 4.404/21.823 B/cell, build/save/import/load
  16.527/4.216/27.164/23.613 s, sampled peak heap 3.487 GB (3,487 B/cell).
  All-formula 500k also passes: 4.745/27.094 B/cell, 16.186/2.022/23.302/21.104 s,
  sampled peak 3.262 GB (6,525 B/cell). The existing 8 GiB large-test setting also
  passes. All-formula 1M was diagnosed to exhaust memory on reopen; it is M3 work.
- Formula fanout/chain: 10,000-formula fanout was ~533 ms and a chain ~252 ms
  (increment 591) vs. legacy ~22/12 ms observations — environment-specific, not
  targets. Rerun `npm run bench:formula:large -- --run` (Node 24). October
  improved this (see above) but fanout outliers remain.
- Retained memory: distinct-formula churn leaves variable residuals (one sample
  16.47 MiB / 162k objects); heap paths were incomplete, so no leak is
  established. Artifacts: `packages/workbook-runtime/benchmarks/` (`retained-*`).
  A demonstrated live-ownership leak is a correctness bug.
- Canvas paint scheduling: the old repaint queue/coalescing was removed;
  `WorkbookGridCanvas` paints in layout effects. Coalescing under held-arrow
  navigation and rapid pointer movement is unproven — measure paint and
  publication frequency, and redundant row-height text measurement.
- Single-cell read allocation: `getWorkbookCellReadModel` allocates per call
  (batch reads are cached); cross-selection read reuse and paste-history
  allocation are unmeasured.
- Tiled clipboard paste: copy into a larger selection builds one batch with a
  range paste per tile; large repeats may cost batch preparation and history
  allocation. Measure before building a dedicated planner.
- Pivot: atomic-source-write model does not cancel synchronously when a field
  command arrives (preemption benefit unmeasured); slicer busy-metadata
  enumerates objects across worksheets and same-source selections serialize.
- Table conversion: schema retention, formula-owner scans, chart-vector
  resolution and candidate recalculation on large tables with many CF/validation/
  name bindings; source-category reads for explicit chart ranges.
- Startup / bundle: eager capture of formula definitions for file formats, the
  1.49 MB runtime chunk, and startup/memory (browser tests prove behavior, not
  responsiveness).

**XLSX import/export**
- Hidden-row recovery under active filters repeats private imports (bounded by
  hidden-row count + 1); cost on large filtered workbooks with cross-filter
  dependency chains is unmeasured.
- Percent-format classification compiles per cell (no reuse); retained Pivot
  cache records add storage proportional to rows × fields; imported source
  captures are calculated then re-verified (deliberate duplicate work); shared-
  cache/many-report workloads untested.
- Export: empty-runtime creation for settings-loss defaults; qualified-name
  rewriting and auxiliary-name reservation scans over all string values;
  per-worksheet name-binding proofs; relocated/explicit Pivot source schema
  comparisons per exported report.
- Caller-specific conditional-format/validation rule expansion to cell-level
  XLSX rules (bounded at 65,534 cells per rule; excess fails rather than
  silently changing conditions). Grouping equivalent translated expressions is
  allowed only if anchors, order and aggregate semantics stay exact.
- Scatter independent category retention adds a pass over the label map
  (include in large-chart profiling).

**Process notes**
- Default-concurrency workspace runs under load produced spurious failures in 16
  files that all passed with one/two workers; treat runner capacity as a
  separate issue from product regressions.
- The legacy `bench:pivot` command was removed with the old package; if a pivot
  comparison is needed, port its workload to the current
  `benchmarks/table-pivot-chart.ts` in `packages/workbook-runtime`.

## Reproducing

The phase/CPU/GC harness, Node/Chrome controls, native dump switches and the
prototype switch live in `packages/workbook-runtime/benchmarks/profiling/`
(see its README). Run measurements sequentially on an otherwise idle host,
separate from builds and test suites; compare fresh-process medians of at least
three processes per variant, retain outliers, and check values/replay stamps
outside the timers.

## History

The full reports, evidence JSON and raw profile archives were last present at
commit `06018fb6`; restore any file with `git show 06018fb6:<path>`:

- `docs/workbook-deferred-performance.md` (September log with per-increment notes)
- `docs/workbook-performance-2026-10-07.md` (bulk/autosave/bundle acceptance pass)
- `docs/workbook-{formula,dependency,ownership,allocation,range-sequence}-performance-2026-10-08.{md,json}`
- `docs/workbook-{dependency,ownership,allocation,range-sequence}-profiles-2026-10-08.zip`
