# Cell storage experiments

Run `npm --workspace @msheet/workbook-runtime run bench:cells`.

The initial comparison evaluates immutable flat-record replacement, two-level
row-record replacement, and an owned persistent radix index. These measurements
are local development timings, not a CI latency guarantee. All alternatives
perform the same 100 edits against a 100-column dense sheet.

Initial run, 2026-09-05, Bun on the development host:

| Operation | 10,000 cells | 100,000 cells |
| --- | ---: | ---: |
| Flat record: 100 single edits | 41.43 ms | 557.67 ms |
| Row records: 100 single edits | 1.02 ms | 5.68 ms |
| Persistent tree: 100 single edits | 2.91 ms | 3.09 ms |
| Persistent tree: 10,000 rectangular writes | 192.05 ms | 311.81 ms |
| Persistent tree: 100,000 reads | 11.32 ms | 21.85 ms |
| Persistent tree: full iteration | 8.34 ms | 77.68 ms |

The persistent representation is promising for ordinary edits. The deterministic
test also verifies that a single edit adds at most two safe-integer radix paths,
sharing all other index nodes. The current implementation uses a row tree whose
values are column trees, so it supports every nonnegative safe-integer row and
column without packing coordinates into an overflowing integer.

Batch preparation now groups changes by radix path and rebuilds each affected
branch once. A follow-up run measured 10,000 rectangular writes at 44.13 ms for
the 10,000-cell sheet and 43.64 ms for the 100,000-cell sheet. The corresponding
100-single-edit timings were 3.83 ms and 8.24 ms. These timings include owned,
frozen effect records; repeated runs and broader shapes are still needed.

The public-runtime workload measurements below now cover sparse/tall/wide
shapes, structural moves, ordered sparse reads, export and retained history.
They supplement these storage experiments; they do not settle the full
performance gate or establish production latency targets.

## Calculation sample

Run `bun packages/workbook-runtime/benchmarks/calculation.ts` from the repository
root. The script now asserts successful setup, the advertised formula population,
successful sample edits, and matching incremental/rebuilt values at the edited
and final rows. Correctness assertions run outside the measured intervals.

The 2026-09-08 local Bun run measured 10,000 formulas over 10 samples after two
warmups: 0.57 ms mean per incremental command and 442.84 ms mean per full
derivation. These compare a command with a derivation, not identical APIs, and
represent this workload only. They do not establish the remaining scale,
structural-operation, export or retained-history memory gates.

## Public-runtime workload sample

Run `npm --workspace @msheet/workbook-runtime run bench:workloads`.
Each shape runs in a fresh Bun process with 10,000 numeric cells. The script
verifies all coordinates and values after an overlapping move and leading row
insertion, retained snapshot stability, row-major sparse reads, exact JSON reload,
100 retained edited versions, and exact document restoration through 100 undo
and redo operations. A rejected operation fails the benchmark. Sparse reads use
`nonBlankCells`; the dense `cells` API intentionally budgets the requested area.

Local macOS arm64, Bun 1.3.12, 2026-09-08; one sample per shape:

| Shape / initial grid | Sparse read | Move | Insert row | JSON export | JSON reload | Mean single edit |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Dense, 102 × 102 | 60.61 ms | 194.03 ms | 321.29 ms | 48.78 ms | 296.19 ms | 0.157 ms |
| Tall, 1,000,002 × 4 | 87.40 ms | 295.76 ms | 575.50 ms | 55.59 ms | 319.98 ms | 0.169 ms |
| Wide, 4 × 1,000,002 | 62.75 ms | 237.67 ms | 486.23 ms | 56.41 ms | 268.92 ms | 0.169 ms |
| Sparse, 1,000,002 × 1,000,002 | 86.42 ms | 332.52 ms | 571.71 ms | 55.73 ms | 326.39 ms | 0.162 ms |

Export sizes were 2.43–2.59 MB. All 100 undo operations took 0.81–1.59 ms
per shape; all 100 redo operations took 0.54–0.71 ms. Undo/redo intervals include
commit-status checks; other correctness assertions are outside timing intervals.

Memory readings include three forced collections separated by event-loop turns.
Releasing the 100 history tokens and snapshots reduced JSC heap size by
1.17–1.36 MB and object count by 16,816–17,284. The runtime's current version,
the baseline, and other benchmark fixtures remain live. RSS stayed approximately
553–737 MB after release because allocator reservations are not live-object
measurements. Earlier/later heap differences also include export/read caches and
must not be presented as bytes per history entry. Raw measurements, including
process heap, JSC heap, extra memory, and RSS, are in
[`workloads-2026-09-08.json`](workloads-2026-09-08.json).

These results establish the exercised sparse literal-cell workload. Repeated
samples, larger occupied populations, formula-heavy structural edits, tables,
Pivot/chart workloads and production-browser responsiveness remain necessary
before closing the overall scale/performance gate.


## Formula-heavy structural workloads

Run `npm --workspace @msheet/workbook-runtime run bench:formula-structure`.
Each population runs three samples in separate Bun processes, with default
calculation limits. Every formula is `=A[row]*2` beside a literal input. The
benchmark verifies every cell value and formula after overlapping range movement,
leading row insertion and an incremental input edit. It also verifies retained
snapshots, exact JSON reload, and exact undo/redo through all three operations.
Assertions run outside the measured intervals. These are local synchronous
runtime measurements, not production-browser responsiveness guarantees.

The initial 10,000-formula move rejected with `maxExpressionSteps`. Move
preparation charged worst-case reference expansion for every character, including
operators and string contents. It now bounds input scans first, then reserves
safe-integer address and quoted-sheet expansion per address token. Default limits
are unchanged. Unit tests retain input/expansion rejection coverage; a public
10,000-formula regression verifies successful movement and every formula result.

Local macOS arm64, Bun 1.3.12, 2026-09-08; ranges across three samples:

| Formulas / occupied cells | Move | Insert row | Incremental edit | JSON export | JSON reload |
| --- | ---: | ---: | ---: | ---: | ---: |
| 1,000 / 2,000 | 120.89–141.68 ms | 122.42–148.80 ms | 0.56–4.71 ms | 9.28–15.26 ms | 142.55–169.00 ms |
| 10,000 / 20,000 | 1443.27–1952.52 ms | 1534.60–2010.90 ms | 0.75–0.91 ms | 112.70–146.14 ms | 1843.83–2390.27 ms |
| 50,000 / 100,000 | 7282.71–7324.53 ms | 8497.51–8719.82 ms | 0.82–0.85 ms | 645.49–905.03 ms | 9463.90–9562.51 ms |

All nine samples completed their correctness assertions. The 50,000-formula
runs exported approximately 23.9 MB. RSS at the end was 5.9–6.6 GB while retaining
multiple snapshots, cached documents, the reloaded runtime and benchmark fixtures;
this is neither peak RSS nor the live memory of a single workbook. The first
smaller samples overlapped local build/test activity, so timing comparisons are
not controlled microbenchmarks. Raw samples and environment are in
[`formula-structure-2026-09-08.json`](formula-structure-2026-09-08.json).

The multi-second synchronous structural operations make browser responsiveness
an unresolved gate. Table/Pivot/chart populations and retained-memory isolation
also remain to be measured; successful operations alone do not close these gates.

## Shared-core performance follow-up

A Bun CPU profile of the complete 10,000-formula workload (including untimed
assertions) identified owned-data copying as its largest cost; native
`Intl.NumberFormat` construction accounted for 9.3% of samples. This profile is
not a breakdown of structural-edit time alone.

`ownData` now avoids allocating traversal maps for scalar/already-owned roots.
Record copies still use a null prototype and descriptor-based source inspection,
but assign captured values before freezing the record once. Arrays retain their
explicit property-definition path. Tests cover aliases, accessors, cycles, sparse
arrays, special keys, frozen descriptors and root scalar rejection. No caller
object is frozen or trusted merely because the caller froze it.

Numeric separator lookup now consults its cache before constructing a formatter
for an explicit locale. The cache retains at most 64 locale keys. Omitted or
untyped locale inputs still pass through native locale resolution, and overrides,
numbering systems and invalid locales retain their behavior.

Three fresh-process samples per configuration, run sequentially without agent
build/test load, produced these medians for 10,000 formulas:

| Operation | Before | Both changes | Reduction |
| --- | ---: | ---: | ---: |
| Initial write | 1444.71 ms | 1047.99 ms | 27.5% |
| Overlapping move | 1412.71 ms | 1338.92 ms | 5.2% |
| Leading row insert | 1517.40 ms | 1390.21 ms | 8.4% |
| JSON reload | 1808.47 ms | 1572.14 ms | 13.1% |

All nine final samples at 1,000/10,000/50,000 formulas pass the existing exact
correctness checks. At 50,000 formulas, moves take 6.71–6.86 seconds, row insertion
7.70–7.86 seconds, and reload 8.39–8.50 seconds. Retained RSS is 6.55–6.65 GB under
the benchmark's multiple-snapshot/document fixture, not isolated workbook memory.
These results do not resolve the browser responsiveness or memory-isolation gate.
Raw before, ownership-only, and combined samples are in
[`core-performance-2026-09-08.json`](core-performance-2026-09-08.json).

## Canonical formula dialect follow-up

A fresh CPU profile still showed repeated host-locale discovery while tokenizing
canonical formulas. Explicit decimal separators now avoid locale discovery when
no locale is supplied. Runtime calculation, defined-name and validation readers
explicitly parse the canonical dot-decimal dialect. A simulated German host-locale
regression checks decimal calculations, function arguments, names, validation and
JSON reconstruction independently of the workbook's English input settings.

Three sequential fresh-process runs per configuration, with no concurrent
build/test load, produced these medians for 10,000 formulas:

| Operation | Before | After |
| --- | ---: | ---: |
| Initial write | 1035.01 ms | 960.58 ms |
| Overlapping move | 1343.44 ms | 998.27 ms |
| Leading row insert | 1403.82 ms | 1330.38 ms |
| JSON reload | 1594.93 ms | 1566.92 ms |

All six samples passed the benchmark's full value, reference, old-snapshot,
reload and exact history assertions. The move median decreased by 25.7%; the
smaller changes should not be interpreted as general performance guarantees.
Structural commands still block synchronously for about a second at this size,
so browser responsiveness remains open. Raw samples and method are in
[`canonical-dialect-2026-09-08.json`](canonical-dialect-2026-09-08.json).

## Combined table, Pivot and chart workload

Run `npm --workspace @msheet/workbook-runtime run bench:table-pivot-chart` for
three fresh-process samples at 1,000, 10,000 and 25,000 records. The source table
has four columns, including a calculated `=[@Amount]*2` column. The report groups
20 categories by four products, and the workbook contains both a full table
chart and a Pivot chart. No calculation limits are raised.

Each sample checks every table formula/value and ordinary chart point, compares
all Pivot-chart aggregates against an independent sum, edits a source value,
verifies manual-refresh staleness, refreshes, sorts, inserts a leading row, reloads
JSON, and restores exact documents through four undo/redo operations. Retained
snapshots are checked again afterward. Assertions are outside command timings;
chart-read timing measures the first complete semantic projection, not rendering.

This workload exposed an omitted-versus-undefined `showTotals` mismatch after
structural edits. Structural table projection now preserves omission, so JSON
reload retains exact exported document shape. Focused regressions cover both row
and column insertion plus unchanged table identity for edits outside its range.

Local macOS arm64 / Bun 1.3.12 medians across three samples (milliseconds):

| Records | Calculated column | Pivot creation | Full table chart read | Pivot chart read | Refresh | Sort | Insert row | Reload |
| ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| 1,000 | 98.38 | 95.33 | 42.97 | 1.23 | 71.71 | 107.38 | 162.78 | 210.51 |
| 10,000 | 1074.34 | 1119.81 | 499.52 | 1.65 | 921.83 | 1319.96 | 2082.29 | 2455.70 |
| 25,000 | 2661.19 | 3444.31 | 1271.29 | 1.79 | 2751.29 | 3557.96 | 5389.98 | 6169.20 |

All nine samples pass. The 25,000-record table has 100,004 occupied source cells,
excluding generated report cells. End-of-sample RSS is 4.99–5.53 GB while retaining
multiple snapshots/documents. Single edits range from 10.24 to 83.42 ms and four
undo operations from 0.56 to 204.25 ms at that size; the slow samples are retained,
and their cause has not been isolated. These are not browser latency guarantees.

An additional single sample, run with
`bun packages/workbook-runtime/benchmarks/table-pivot-chart.ts 10000 1000`, uses
1,000 row groups and four product groups (4,000 result buckets). It passes the
same checks; Pivot creation is 1242.08 ms, refresh 1053.60 ms, and Pivot-chart read
25.19 ms. This additional shape is one observation, not a repeated comparison.
Raw data are in [`table-pivot-chart-2026-09-08.json`](table-pivot-chart-2026-09-08.json).

Full chart projection, synchronous structural operations, retained-memory
isolation, and worker-backed production responsiveness remain open performance
work. This benchmark establishes correctness and measured scale for these shapes.

## Chart-reference planning and unchanged visibility

`bench:chart-read` repeatedly projects a fixed 10,000-row table chart with two
numeric series. Profiling showed substantial reference-validation and ownership
cost. Dense chart matrices previously represented each selected cell as its own
one-cell reference. They now group adjacent ascending axes into rectangles: a
contiguous 10,000-by-3 source uses one reference instead of 30,000. Gaps, repeated
axes and reordered columns remain separate spans; sparse explicit areas keep
their original path. Coordinate/total-area preflight and bounded reads remain.

When no visibility exclusion is requested, matrix/vector projection validates
alignment and coordinates, then shares already-owned data. It still owns raw
caller data and applies the caller's resource budget. Filtering paths remain
unchanged and retain their source-position alignment.

Three fresh-process samples per variant, ten reads per process, produced these
medians in milliseconds:

| Variant | First read per process | All 30 reads |
| --- | ---: | ---: |
| Before | 507.13 | 491.90 |
| Grouped reference areas | 353.48 | 348.99 |
| Grouped areas and unchanged-visibility sharing | 311.59 | 307.44 |

The overall read median is 37.5% lower in this fixture. Timings exclude lightweight
checks; the full 25,000-record integrated benchmark separately passed every
source cell, chart point, Pivot aggregate, reload and history check after these
changes. That single integrated run read the table chart in 829.50 ms. This
remains a main-thread latency concern; the fixture does not establish a browser
responsiveness guarantee. Raw comparisons and the integrated sample are in
[`chart-read-2026-09-08.json`](chart-read-2026-09-08.json).

## Ownership traversal tracking

The 2026-09-10 copy profile identified descriptor capture, freezing and temporary
ownership-traversal collections among the costs of preparing 50,000 cells.
`ownData` now uses one WeakMap: a null value marks an active ancestor, while a
completed copy preserves aliases. The global owned-value WeakSet, source capture,
prototype/accessor checks and deep freezing are unchanged. Nested-cycle,
failed-capture/retry and seeded alias-topology tests cover the distinction.

Three fresh processes per variant measured a copy-cell phase median of 589.75 ms
before and 561.79 ms after (about 4.7% lower), with every copied record checked
outside the timings. Bulk descriptor capture did not consistently improve this
phase. Lazy tracker allocation added no material gain over the simpler one-map
change; both experiments were reverted.

The existing 50,000-formula browser workload passed all seven operations and
exact undo/redo before and after. The complete test took 57.44 seconds before
and 57.37 seconds after, so no end-to-end speedup is claimed. Observed task gaps
remain 293–679 ms after the change. This is a small reduction in preparation
cost, not closure of the responsiveness gate. Raw samples, source fingerprints,
commands and limitations are in [ownership-2026-09-10.json](ownership-2026-09-10.json).

## Formula preparation cleanup scheduling — 2026-09-12

Full formula selection, changed-cell invalidation and projection cleanup now
share the calculation generator's 128-item checkpoints. Cleanup also uses the
existing resumable cell-editor finalization. The input snapshot remains retained
and no intermediate projection is published.

One isolated 50,000-formula browser sample per version passed all seven command
results and exact undo/redo checks. Worst task gaps for move/write/copy/sort fell
from 902/691/782/749 ms to 318/309/340/297 ms. The complete browser test took
69.12 seconds before and 68.11 seconds after. These are local observations, not
statistical latency or throughput guarantees. Insert and fill still reached
about 720 ms, and recalculate's worst gap increased from 330 to 378 ms in this
sample, so the responsiveness gate remains open. Inputs, fingerprints and raw
measurements are in [cleanup-scheduling-2026-09-12.json](cleanup-scheduling-2026-09-12.json).

### Fill preparation without local tables (2026-09-12)

Fill avoids collecting and sorting sparse target coordinates for table inference
when its worksheet has no tables. A temporary checkpoint probe located a 429 ms
segment between fill cell finalization and calculation preparation; the trace
cannot isolate the individual costs in that segment. All instrumentation was
removed. The uninstrumented 50,000-formula run passed seven operations and exact
history checks. Fill's worst observed task gap was 463 ms versus 723 ms in the
preceding cleanup sample. Other timings vary; these observations do not establish
statistical latency guarantees. Raw samples and diagnostic limitations are in
[fill-preparation-2026-09-12.json](fill-preparation-2026-09-12.json).

Recursive numeric-tree scheduling remains rejected as documented in
[numeric-scheduling-experiments-2026-09-10.json](numeric-scheduling-experiments-2026-09-10.json).
Do not repeat that design as an assumed fix without new evidence.

### Isolated retained memory (2026-09-12)

Run `npm --workspace @msheet/workbook-runtime run bench:memory`. Each population
uses a fresh Bun process, with one literal and one dependent formula per row.
The benchmark retains three full-sheet value-edit history handles, verifies
undo/redo at first/middle/last formula, releases the handles, disposes and releases
the runtime, requests additional collection, then creates and releases a second
workbook. It never exports documents or retains strong snapshots. Each sample
requests four full collections separated by task boundaries; extended collection
adds twenty more requests. WeakRef results are observations, not leak assertions.

Observed JSC process heap size, MiB (one run per population):

| Formulas | Live workbook | Three history handles | History released | Second runtime released |
| --- | ---: | ---: | ---: | ---: |
| 1,000 | 18.2 | 28.2 | 17.7 | 9.0 |
| 10,000 | 97.6 | 205.6 | 114.0 | 34.0 |
| 50,000 | 469.5 | 1,007.6 | 469.2 | 6.1 |

All public runtime WeakRefs cleared after release, and old snapshot WeakRefs
cleared while history handles remained alive. That does not prove every internal
object was released. The 10,000-formula residual remains 32–34 MiB after extra
collections and needs attribution. RSS stays high because allocators may retain
reservations; it is not interchangeable with live heap. These results concern the
headless formula runtime, not the full session/browser or table/Pivot/chart
populations. Memory acceptance remains open. Raw values and scope limits are in
[retained-memory-2026-09-12.json](retained-memory-2026-09-12.json).

## Suspended row-measurement cancellation

`bun packages/workbook-runtime/benchmarks/row-height-cancellation.ts` retains an
unresolved host result and its cancellation probe after canceling the command
and disposing the runtime implementation. The 2026-09-12 artifact observes that
the implementation WeakRef is gone after 20 full Bun GC requests separated by
task boundaries. This validates that cancellation path only; it does not resolve
the separate whole-application memory-attribution gate.

The probe also accepts `restore` to suspend a measured history restoration:
`bun packages/workbook-runtime/benchmarks/row-height-cancellation.ts restore`.
The default `edit` mode remains available. Both modes pass in separate processes
on 2026-09-19, retaining the unresolved host result and cancellation probe while
the canceled/disposed implementation becomes unreachable after 20 full GC
requests. Raw observations and source hashes are in
[row-height-cancellation-2026-09-19.json](row-height-cancellation-2026-09-19.json).
This is a scoped reachability check, not a bound on application memory use.

## Small formula recalculation benchmark

For a quick, paired compilation diagnostic, run
`bun packages/workbook-runtime/benchmarks/if-closure-probe.mjs` from the root.
`IF_PROBE_COUNT`, `IF_PROBE_WARMUPS`, `IF_PROBE_ITERATIONS` and
`IF_PROBE_ROUNDS` control its scale (defaults: 1,000, 2, 5 and 2). It builds
baseline and diagnostic bundles under `.tmp/if-closure-probe`, then alternates
fresh Bun processes for `=IF(A1,Bn,Cn)` with a stable or switching condition.
The diagnostic bundle injects one shared closure at the calculation call site;
production source is not edited. Full values, every dependency channel and evaluation
stamps are asserted outside the edit timer. This fixed scalar shape estimates
the opportunity from avoiding fallback materialization and AST dispatch. It is
not a general IF compiler, a retained-heap measurement or a browser latency gate.

Run `npm run bench:formula -- --run` from the repository root, or
`npm --workspace @msheet/workbook-runtime run bench:formula -- --run`.
The app workspace command remains an alias to this headless benchmark.

The two original workloads are a source edit across a 512-formula fanout and an
alternating parenthesized mid-chain edit in a 512-formula dependency chain.
Setup starts with the original 20-by-10 grid and uses ordinary commands to grow
it to fit all formulas. Each measured iteration awaits runtime transaction
completion and reads the last result, with correctness checks. Setup and teardown
also check all formula values. The first chain iteration is the original no-op;
subsequent iterations must commit and preserve their requested formula text.

These asynchronous transaction measurements replace the legacy synchronous
engine benchmark; they are not a before/after comparison or a latency gate.


## Large formula recalculation benchmark

Run `npm run bench:formula:large -- --run` from the repository root.
The app workspace command remains an alias to the runtime package command.
This preserves the original 10,000-formula fanout and chain, 10,010-by-10 grid,
source-value cycle from 2 through 997, midpoint row 5,000 and alternating formula
parentheses. Setup and teardown verify every result; measured commands check
successful completion and the final value, plus exact midpoint formula text.

The migration sample is recorded in `formula-recalc-large-2026-09-22.json`.
Legacy synchronous means were 22.24 / 11.93 ms for fanout / midpoint edits;
replacement asynchronous transaction means were 564.92 / 261.62 ms. Different
transaction APIs limit direct attribution, but the large observed slowdown is
unresolved performance evidence. This benchmark has no timing threshold and its
successful completion must not be presented as meeting a responsiveness gate.

## Formula hotspot benchmarks

Run `npm run bench:formula:hotspots -- --run`; the app alias targets the same
runtime benchmark. The original ETS, MAP, SCAN, SORTBY, UNIQUE, MMULT, MINVERSE,
IRR, XIRR and RANDARRAY dimensions, formulas and alternating edits are retained.
The full function packs are explicitly installed. The former benchmark omitted
them: every formula returned `#NAME?`, and its numeric coercion concealed errors
or missing spill outputs. Those timings are not valid baselines.

The original IRR 240-period case with guess 0.1 fails convergence and is labeled
and checked as an error-path workload. An additional case uses the same cashflows
with guess 0.01 and checks a numeric root; the original is not silently replaced.
Both IRR and XIRR numeric results must have normalized residual below 1e-7.

Setup, both alternating source states before timing, and teardown validate every
spill result. Matrix multiplication uses independent dot products, inversion
checks the identity product, and sorting/uniqueness use host-side expected data.
ETS checks finite values, repeated formulas and valid statistic ranges, rather
than claiming an independent forecast oracle. RANDARRAY checks all six spill
footprints. Each measured edit awaits a committed transaction, checks the edited
numeric value and consumes a checked result. Measured errors are retained and
rethrown at teardown because Vitest benchmark exceptions alone can still exit
successfully. All runtimes are disposed, including partial setup failures.

These are diagnostic timings, with no latency threshold. Source hashes, the
invalid legacy baseline and final observations are recorded in
`function-hotspots-2026-09-22.json`.

## Formula hotspot scale sweeps

Run `npm run bench:formula:sweeps -- --run`; the app command is an alias.
The original MAP/SCAN sizes (100×10, 200×20, 400×40), SORTBY/UNIQUE row counts
(1,000, 5,000, 10,000), UNIQUE duplicate factor 20, formulas, source values and
alternating edits are retained. The full function packs are installed explicitly;
all twelve legacy formula anchors returned `#NAME?` without them, so their old
timings are invalid baselines.

Setup and teardown verify every output. Both alternating source states are also
checked before timing, using independent arithmetic, ordering and uniqueness
expectations. Each measured command awaits settlement and checks the committed
edit and a numeric result. The teardown guard makes measured exceptions fail the
command even when Vitest's benchmark runner swallows the original exception.
All runtimes are disposed. These are diagnostic growth measurements without a
latency threshold; see `function-hotspots-sweep-2026-09-22.json` for evidence.

The sweep prints the actual worker's Node version and executable. An initial
`npx` invocation selected Node 23.11.0 despite the shell's Node 24.13.1 and was
stopped after sustained V8 WeakSet rehashing (live stack sample, roughly 1.8 GB
resident memory). The explicit Node 24.13.1 run completed. Preserve that failed
run as environment/performance evidence; this does not prove memory acceptance
or identify a confirmed V8 defect.


### Repeated retained-memory probe (2026-09-22)

The probe now accepts an explicit cycle count (2–20) and formula mode:
`bun packages/workbook-runtime/benchmarks/retained-memory.ts 10000 10 distinct`.
The default `original` mode keeps `=Arow*2`; `fixed-offset` repeats `=Arow*2+1`;
`distinct` changes the offset with each lifecycle. The latter two control formula
shape while changing input identity. Object-type and protected-object counts are
recorded beside heap totals. History is exercised on the first lifecycle only.

The original two-cycle 10,000-formula probe now ends around 11.1 MiB (previously
32–34 MiB). An initial extended harness ends around 9.6 / 39.6 / 42.7 MiB for
1,000 / 10,000 / 50,000 distinct-formula populations, respectively; these use ten,
ten and three cycles. Runtime WeakRefs clear, but the 10,000-formula case retains
large Object/Array/SparseArrayValueMap populations. This is not ownership proof.

After adding a fixed-offset control to the same harness, the 10,000-formula
fixed-offset run ends at 10.5 MiB, while two distinct-input runs end at 17.6 and
18.9 MiB. Neither ten-cycle run grows steadily. The final distinct runs retain
roughly 132,000 and 162,000 more objects than their module-only baselines, versus
roughly 33,000 for fixed-offset. The earlier 39–44 MiB distinct result changes
with the harness refactor, so attributing the residual to one cache, workbook
state, or the VM would be premature. Inspect retaining paths next.

All measured command/history assertions pass. These runs narrow the investigation;
they do **not** close retained-memory or full-application acceptance. The artifact
[retained-memory-2026-09-22.json](retained-memory-2026-09-22.json) includes raw samples,
object counts, exact harness versions/hashes and methodological limits.


### Retaining-path diagnostics (2026-09-22)

Use Bun's exit-time profiler without modifying the memory probe:

```sh
bun --heap-prof --heap-prof-dir=.tmp --heap-prof-name=memory-exit.heapsnapshot packages/workbook-runtime/benchmarks/retained-memory.ts 10000 10 distinct
node packages/workbook-runtime/benchmarks/inspect-retained-heap.mjs .tmp/memory-exit.heapsnapshot
```

The analyzer reads snapshot metadata, groups shallow sizes and finds shortest
reported non-weak root paths to objects with compiled-program or formula-AST
properties. It does not compute dominators or exact retained ownership. Converted
JSC edges may abstract engine internals; matching properties are diagnostic
markers, not object brands. [Bun documents the V8-format export](https://bun.sh/reference/bun/generateHeapSnapshot)
and [exit-time profiling](https://bun.sh/docs/project/benchmarking).

The controls are independently reproducible:

```sh
bun packages/workbook-runtime/benchmarks/retained-heap-control.ts live .tmp/live.heapsnapshot
bun packages/workbook-runtime/benchmarks/retained-heap-control.ts released .tmp/released.heapsnapshot
node packages/workbook-runtime/benchmarks/inspect-retained-heap.mjs .tmp/live.heapsnapshot
node packages/workbook-runtime/benchmarks/inspect-retained-heap.mjs .tmp/released.heapsnapshot
```

The live control checks all 1,000 calculated results, deliberately roots the
workbook, and produces 1,000 compiled programs, 1,000 cellRef and 2,000 binaryOp
markers, all with reported non-weak root paths. The released control produces
zero of each. A synthetic graph verifies that a weak-only marker is counted as
present but excluded from non-weak reachability. The exit-time 10,000-formula
probe also has zero markers and reports a module path through FunctionCodeBlock
and JSModuleEnvironment. That run ends around 8.6 MiB **before** snapshot creation
and does not reproduce the earlier 18–44 MiB residual; an initial in-body snapshot
attempt also failed to reproduce it and was removed. These captures cannot
attribute a population absent from the captured run. Memory acceptance remains
open; capture the high-residual state before claiming a cause or fix.

[retained-heap-paths-2026-09-22.json](retained-heap-paths-2026-09-22.json) preserves
analysis, observations, control fixture and source/snapshot hashes. Large raw
snapshots remain local under `.tmp`; commands above recreate them.


### Elevated residual captured, graph attribution still incomplete (2026-09-22)

A repeated exit-profile run of the unchanged 10,000-formula/ten-cycle/distinct
probe ends at 16.5 MiB / 162,196 objects before snapshot. Its snapshot has 119,366
nodes, no compiled/cellRef/binaryOp markers, and 97,311 nodes without a reported
root path. The largest plain-object shapes are `kind,value` (20,002), `kind`
(10,002) and `value` (10,000). None has a reported path even when weak edges are
allowed; the snapshot itself reports **zero weak edges**. Missing paths therefore
cannot establish unreachability or prove that a specific weak collection retains
these objects. Shallow groups include Object, WeakSet and compiled/module code.

The analyzer now reports property-shape groups, edge-type counts, all-edge versus
non-weak reachability and example paths that explicitly include weak edges. The
synthetic weak control checks both classifications. Existing live/released controls
still yield exactly 1,000/0 reachable compiled markers. A separate ownData-only
probe allocates ten batches of 10,000 records, releases all ten array WeakRefs and
ends at 0.34 MiB versus a 0.26 MiB baseline; it does not reproduce the residual,
but excludes no interaction unique to the full runtime.

An ordinary unchanged-probe run ends at 8.6 MiB / 42,398 objects. Earlier profiler
runs were also low; these observations do not establish that profiling increases
or decreases retention. Root reporting/collection behavior needs further evidence.
[retained-heap-islands-2026-09-22.json](retained-heap-islands-2026-09-22.json) preserves
observations, analysis, source/snapshot hashes and the isolation/control evidence.
No memory gate is closed.
