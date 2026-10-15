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
  waits for cooperative work. Separate formula ordering and evaluation spans sit
  inside the unchanged combined boundary. Ordering includes argument construction
  and suspended generator work. Dependency-index timing includes metadata capture through
  index finalization, so moving work into capture cannot hide it. M3 uses Long
  Tasks when available, otherwise rAF gaps (a scheduling-gap proxy, not task CPU duration).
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

Native file import and startup restore share one complete semantic preparation.
Canonical native export encodes reusable runtime records directly into v3 columns,
without materializing another full document. Validation, calculation and exact
native round trips remain required.

The latest compiled Bun.WebView comparison uses ordering-local numeric IDs against
the bulk-index build. Three fresh processes per variant run in alternating order
on an idle host, using identical saved native bytes (SHA-256 checked) and ephemeral
storage. Fixture construction is outside timing. All 18 openings verify calculated
middle/tail values, name-box navigation and exactly one preparation. The table
shows medians, with every sample retained.

| Profile / path | Before | After |
| --- | ---: | ---: |
| Typical 100k startup restore | 2.876 s | 2.885 s |
| All-formula 100k startup restore | 4.091 s | 4.052 s |
| All-formula 1M startup restore | 41.874 s | 41.356 s |

For 1M formulas, ordering falls from 6.657 to 6.097 s (8.4%); evaluation is
6.297 versus 6.459 s, and their combined boundary falls from 12.944 to 12.570 s.
The whole-open median improves only 1.2%. Its three samples are
42.732 / 41.874 / 41.691 s before and 41.356 / 41.713 / 41.317 s after.
Typical 100k restore is effectively unchanged. An earlier noisy batch measured
1M medians of 46.283 and 51.452 s; another project's tests were observed consuming
CPU during that batch, so it does not establish idle-host performance. Those
samples are retained separately rather than pooled with this comparison.
Startup restore performs no canonical export. Its median main-thread rAF gap
remains 40.673 s, so responsiveness is still poor. These measurements are not
latency budgets. WebKit exposes no JS heap API here, so sampled browser heap is
unavailable.

The preceding bulk-index pair reduced metadata capture through index finalization
from 14.093 to 8.576 s and 1M-formula startup restore from 47.320 to 42.323 s,
using one fresh sample per variant. Capturing owned observations avoids packed
dependency-effect decoding, and direct balanced-tree construction avoids
incremental AVL edits. That earlier pair is separate from the medians above.

The preceding direct-export pair reduced 1M-formula native file import from
78.417 to 55.412 s and materialization plus serialization/gzip from 24.392 to
5.776 s. Those file-import measurements predate the bulk index change; the latest
pair measures startup restore only. The separate default-heap strict capacity
test also passes; see below.

### Native restoration experiment

Evaluate one T3 prototype of app-local restoration before further local tuning or
a language change. Production opening still recomputes. The experiment does not
approve changing that production policy. Microsoft documents saving Excel's
[last calculation order](https://support.microsoft.com/en-gb/excel/excel-calculation-chain-metadata)
to avoid rebuilding it on every load; that is reuse of metadata, not persistence
of a complete dependency graph.

**Data and ownership.** Keep native v3 as the sole durable source of authored
data, calculated values and semantic replay inputs: clocks/seeds, spill claims
and retained manual Pivot snapshots. An optional app-local sidecar supplements
it with exact actual-read traces and compatibility/integrity metadata. Recompile
programs through the existing compiler; derive indexes through their existing
owners. Do not duplicate native payloads, serialize executable code or add a
second evaluator. Runtime owns semantic decoding; the app owns IndexedDB and I/O.

**Restore policy.** A compatible checkpoint supplies app-saved calculated state;
it has not passed full strict result agreement. Report its provenance explicitly
in the experiment. Compatibility and checksums establish neither mathematical
correctness nor authenticity. Production promotion requires an explicit decision
to accept such state without full recalculation. External native/XLSX imports,
portable saves and strict diagnostic APIs keep their current contracts.

The private constructor follows this sequence:

1. Validate native bytes and authored/replay data normally. Check the whole
   workbook for positive eligibility: the fixed built-in function environment,
   default numeric backend, exact limits and scalar numeric/direct-reference
   arithmetic supported by the existing compiler. Richer content uses the full
   rebuild path for the entire workbook.
2. Verify workbook/repository-version binding, the exact native-byte digest,
   sidecar-body integrity, checkpoint schema/build and calculation-environment
   identity. Do not fingerprint function source or closures; custom or unknown
   environments rebuild. Native plus sidecar must fit the existing compressed
   and decompressed byte ceilings; exceeding a cache allowance is a cache miss.
3. Bound and validate sidecar structure before large allocation. Require exactly
   one trace per authored formula, no duplicate/orphan owners, valid column
   lengths, reference domains and counts. Preserve read kinds and ordering.
   Eligibility checks must not introduce an alternate formula interpreter.
4. Privately construct the complete immutable candidate, then issue and consume
   the existing one-use prepared-load capability. Persisted data cannot supply
   that capability. Publish once, with fresh session history; no replacement API
   or partially editable workbook is introduced.
5. Missing, corrupt, incompatible or unsupported cache data takes one fallback
   to the current native recompute path. Invalid native data keeps existing
   recovery behavior. Constructor/programming failures surface instead of being
   swallowed as cache misses. Release all abandoned staging.

**Capture and storage.** Native bytes and traces must originate from one pinned
committed version. Install a sidecar only with its matching document/version in
one repository transaction; a native-only save atomically removes an obsolete
sidecar. Failed native saving keeps the edit committed and reports save failure
with retry as today. Optional-cache failure may produce a valid native-only save,
but unexpected capture failures remain diagnosable. Opening neither rewrites
native bytes nor marks the workbook modified. Measure capture through durable
write and cache readiness; defer any background attachment design until evidence
justifies its extra lifecycle.

**One bounded proof.** Exercise the real engine/session through native save,
sidecar serialization, fresh-process restore, middle/tail reads, source edit,
dependent recalculation, retained earlier snapshot, undo/redo, native save and
fresh reopen. Differentially compare the complete logical outcome with a full
rebuild. Small cases must cover cross-sheet references, missing/orphan traces,
wrong pairs, body corruption, environment/limit mismatch, cancellation and stale
save captures. Introduce complex formulas and cycles after restoration to prove
the ordinary command path still works. Existing dynamic-branch, volatile, spill,
Pivot and SUM/range cases are whole-workbook fallback controls, not excluded
product behavior. No application path is promoted by this proof alone.

Use the existing 1M row-chain fixture and 100k typical control, with identical
native bytes and at least three alternating fresh processes per variant on an
idle host. Measure full reconstruction and checkpoint restore separately in Node
and compiled Bun.WebView; retain every sample. Include native/sidecar size,
capture/save/cache-readiness time, Node peak RSS, first-edit latency and the cost
of digest verification. Browser JS heap remains unavailable in WebKit.

Predeclare these experiment gates:

- Restore median must be at most **50%** of the same-run full-rebuild median
  (the prior 1M baseline is 41.356 s, not a promised future baseline).
- Median process peak RSS must be at most **110%** of its matched baseline;
  existing default-heap capacity checks remain required.
- First-edit input-to-observed-frame median must be below **100 ms** and no
  slower than baseline plus the greater of **10% or 17 ms**, allowing one frame
  of measurement granularity. Verify the edit's calculated values after timing.
- Existing interaction, autosave, format-size and bundle ceilings stay unchanged;
  checkpoint construction/write costs are included in relevant save gates.
  The inherited total-JavaScript failure is recorded, never converted to a pass.

Staff review precedes code. Correctness tests belong in runtime/session and app
persistence; complete `verify:change`, independent challenge, affected builds and
same-workflow browser checks for the prototype. A failed or inconclusive benefit
gate ends this experiment and informs the physical-model review; it does not
start another tuning loop. Rust/Wasm requires separate matched end-to-end evidence.

**Outcome (2026-10-15): rejected; production still recomputes.** The isolated
prototype is retained on `codex/native-restoration-experiment`. Staff review
confirmed that the failed benefit gate ends the experiment; do not promote this
path or continue tuning it. Reusing saved values avoids recalculation, but the
remaining authored/result decoding, program compilation and index construction
still cost too much. This is evidence for reviewing the physical model, not
evidence of a TypeScript language ceiling.

Node v23.11.0 used the unchanged 4,345,298,944-byte heap limit and identical native
bytes in three alternating fresh processes per variant. All samples are retained
below; no best-run selection:

| 1M formula cells (100k rows × 10 columns) | Full rebuild | Checkpoint restore |
| --- | ---: | ---: |
| Open samples, seconds | 41.220 / 40.207 / 41.696 | 27.256 / 26.934 / 28.202 |
| Open median, seconds | 41.220 | 27.256 |
| Median load peak RSS, decimal GB | 2.905 | 3.116 |
| Median full-workflow peak RSS, decimal GB | 3.565 | 3.706 |
| Median first engine edit, ms (not browser frame latency) | 16.772 | 29.965 |
| Median native serialization + checkpoint capture + write, seconds | 27.630 | 30.881 |

The **1.51×** opening improvement fails the required **2×**. Load peak RSS rises
7.3%, and full-workflow peak RSS rises 4.0%; both satisfy the 10% allowance. Both
variants enable checkpoint capture when saving, so their save rows compare
rebuild-origin and restore-origin state, not checkpoint saving against native-only
saving. Capture alone has a median of 9.787 s after rebuild and 13.161 s after
restore. The initial captured native file is 4,899,945 B; the sidecar adds
6,084,996 B compressed / 31,888,942 B decompressed. Digest work is small by
comparison: 37.3 ms median across restore and subsequent capture combined.

All six edited native outputs are byte-identical; an independent strict reopen
reports zero disagreements. The 100k typical control correctly falls back to
recomputation, with open samples 2.719 / 2.715 / 3.102 s versus
2.712 / 2.728 / 2.689 s and identical edited outputs. An unrelated test job was
observed during the last control pair; those samples remain included.

The compiled Bun.WebView smoke check covers restored middle/tail values, source
edit and dependent values, undo/redo, durable save and fresh checkpoint reopen.
Its single 100k diagnostic run opened in 2.758 s, with a 151 ms first observed
edit frame and 3.152 s autosave including capture (1.236 s maximum sampled main
thread gap). These are not acceptance medians. The full browser timing series
and existing interaction/autosave performance gates were left **incomplete**
after the decisive Node benefit failure; no browser performance pass is claimed.

`verify:change`, repository checks, affected builds and independent reviews pass.
The challenge CLI could not initialize its local server; an independent narrow
review was used, not a claimed CLI pass. The prototype's ordinary release build
still fails the unchanged total-JavaScript ceiling: 3,704,187 B against
3,700,000 B (baseline 3,703,438 B). No ceiling or production load policy changed.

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

**Bundle (2026-10-14 production build, total JavaScript gate failing).** Measured with the budget
checker's gzip method (Vite's rounded output differs):

| Measurement | Result | Ceiling |
| --- | ---: | ---: |
| Total JavaScript | 3,703,438 B | 3,700,000 B |
| Total JavaScript gzip | 964,596 B | 1,050,000 B |
| Before grid usable JavaScript gzip | 791,422 B | 820,000 B |
| Largest JavaScript | 1,469,185 B | 1,500,000 B |
| Largest JavaScript gzip | 389,700 B | 400,000 B |
| Largest CSS | 58,766 B | 59,500 B |

Total JavaScript exceeds the unchanged ceiling by 3,438 B (previously 3,308 B).
Ordering-local numeric IDs add 130 B raw / 39 B gzip against the bulk-index build.
All other bundle gates pass. A ceiling change requires an explicit owner decision.

The largest chunk is still the ~1.47 MB runtime chunk, and Vite's >500 kB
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
  passes. The later all-formula 1M default-heap pass is documented below.
- Formula preparation uses private block drafts for programs and results,
  bounded fallback materialization and private saved-result comparison. Scalar
  layouts compile once and execute directly from packed parameter channels.
  A separate strict-load probe used three fresh Node 24.13.1 processes per
  variant, no heap override, and timed forced GC at index construction. For
  100k formulas, executable templates reduced median time 6.071 → 4.517 s,
  retained heap at the index boundary 133.3 → 129.2 MB, and post-load retained
  heap 103.1 → 99.2 MB. The prior block-draft change reduced that index-boundary
  reading from 181.7 to 133.3 MB. These measure headless retained heap, not
  browser memory or synchronous peaks.
  Bulk initial read-index construction and direct observation capture subsequently
  reduced strict-load median from 4.385 to 3.661 s in three fresh default-heap
  Node 24.13.1 processes per variant with the same 100k-formula document. Index
  update/finalization median falls from 375.9 to 186.1 ms; post-load retained heap
  falls from 99.3 to 97.2 MB. Timing includes identical per-call instrumentation;
  post-load forced GC is outside the elapsed interval.
  Ordering-local numeric IDs subsequently reduce a pure 1M-formula ordering probe
  from 1.236 to 0.694 s and its peak process RSS from 448.3 to 408.0 MB (medians
  of three fresh default-heap Node 24.13.1 processes per variant, alternating on
  an idle host). Wide, tall and deep-chain controls also improve. Whole strict
  loading of the same 100k-formula document remains effectively unchanged at
  3.519 versus 3.542 s; post-load retained heap is 97.1 MB in both variants.
  These staging gains do not reduce the persistent runtime representation.
  Direct native export now encodes canonical record iterables into v3 columns
  without a second complete document. Three fresh Node 24.13.1 processes per
  variant on 100k formulas measured strict-export median 5.319 → 4.558 s and
  prepared-export median 1.270 → 0.407 s. All decompressed file hashes match
  the pre-change fixture. Prepared-export post-GC heap is 85.6 → 68.4 MB;
  whole-process peak RSS did not consistently improve, since preparation still
  dominates. The default-heap Node 24.13.1 capacity
  run passes strict export, import, reload and exact full-document comparison
  for 1M typical cells and 1M formulas. The formula fixture uses 20k write
  batches, a 4,496,293,888-byte heap limit and no heap override: build 33.913 s,
  source snapshot 10.373 s, strict export 69.905 s, strict import 67.030 s,
  reload 55.018 s and reopened-document comparison 21.063 s. Gzip/JSON sizes
  are 4.888/27.548 B/cell; phase/timer-sampled peak heap is 3.748 GB and process
  peak RSS 5.028 GB. These samples are not continuous heap peaks. The same
  suite's typical 1M case peaks at a sampled 3.276 GB. This supersedes the
  previous strict-export exhaustion and earlier isolated reopened-snapshot
  exhaustion; it does not relax native byte caps or the full snapshot assertions.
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
