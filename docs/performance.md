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
  interaction latency < 200 ms; handler < 16 ms;
  `selectionObservedOnFrameMs` < 100 ms (exact target observed in an animation-frame callback).
- **Autosave** — `apps/msheet/tests/webview/persistence-performance.test.ts`
  (`npm run bench:persistence`): edit-to-complete-save **< 1,500 ms** and
  main-thread gap **< 75 ms**, plus native input validation and IndexedDB restore.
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

The following historical comparison used native v3. Native file import and startup
restore shared one complete semantic preparation. Canonical export encoded reusable
runtime records without materializing another full document. The recalculation
policy and shared-page prototype measurements are described below.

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

### Native recalculation on opening (2026-10-15)

Native v4 saves authored inputs plus semantic replay state; opening recalculates
and builds runtime metadata once. Calculated cell values, duplicate literal results,
spill children and derived Pivot reports are absent from native files. The strict
full-document oracle remains available separately. Compare measurements before
choosing further optimizations; no app-local checkpoint is implemented or approved
by this native replay change.

One bounded fresh-process pair compares `24fc995d` with native v4, using Node
24.13.1 with the default heap and `--expose-gc`. Both use the same logical fixtures;
an untimed baseline decoder and strict v4 export convert the old fixture bytes
outside the production reader. Preparation/adoption is timed in isolation from
tests and builds. Values below are single samples, not medians or a confirmed
repeatable speedup. MB/GB use decimal units.
File sizes use canonical re-export under the same Node compressor; baseline
opening reads the original v3 inputs (446,698 B and 4,899,945 B), whose JSON
matches those canonical exports, while v4 reads the converted files.

| Profile / measure | Before | Native v4 |
| --- | ---: | ---: |
| Typical 100k cells: opening | 1.986 s | 1.642 s |
| Typical 100k cells: opening peak RSS | 455.8 MB | 377.9 MB |
| Typical 100k cells: compressed file | 444,907 B | 360,755 B |
| Typical 100k cells: decompressed JSON | 1,997,319 B | 1,325,784 B |
| All-formula 1M cells: opening | 25.870 s | 22.013 s |
| All-formula 1M cells: opening peak RSS | 3.043 GB | 2.970 GB |
| All-formula 1M cells: post-GC heap + external | 543.6 MB | 541.3 MB |
| All-formula 1M cells: compressed file | 4,888,149 B | 2,200,778 B |
| All-formula 1M cells: decompressed JSON | 27,548,118 B | 18,569,999 B |

The million-formula pair opens 14.9% faster and saves 55.0% of compressed bytes,
but peak RSS improves only 2.4%; removing redundant results does not solve the
large opening spike. Post-GC process measurements include the retained input
buffer and host/module data, not just runtime stores. Complete untimed logical
document comparisons visit 1,960,045 fields for 100k and 20,000,045 for 1M with
no differences, ignoring object-key order and absent undefined properties. Native
reports explicitly say `resultsCompared:false`; these comparisons are external
verification, not work performed by production opening. Raw JSON digests differ
because v4 canonicalizes metadata key order.

Committed-document adapter export falls from 2.277 to 0.274 s for 100k and
33.438 to 4.570 s for 1M: the adapter now recognizes the existing committed
snapshot proof instead of recalculating before encoding. This is an adapter API
measurement, not a browser autosave speedup; the app's export worker already used
its trusted encoding path. Full-document materialization still costs 1M-cell
work, and its public contract remains unchanged. A separate compiled Bun.WebView
VLRP-scale autosave run measures 804 ms with a 44 ms maximum main-thread gap,
within the existing 1,500/75 ms budgets; this is one process, without a paired
browser baseline. The release bundle is 3,726,204 B raw JavaScript and 972,277 B
gzip. No timing, memory or bundle ceiling was raised for v4. Raw samples and
temporary bundles are under `.tmp/recalc-native/` and are not committed.

### Shared authored pages (native v5)

Native v5 uses runtime's authored page structure: 64-row column blocks, two
occupancy masks, a sheet-wide graph-template table and numeric/text channels.
JSON remains the transport. Import validates structure and cell meaning, copies
channels into owned storage and constructs the ordinary private runtime blocks.
Common formulas and literals, including source metadata and exact input spelling,
avoid expanded authored graphs, per-cell capture and repacking. Rich pages retain
complete decoding in groups of at most 64 cells. Sparse pages below eight cells
retain reference-backed runtime storage; their wire representation uses records
when JSON is lossless, or graph tags to preserve admitted own-undefined comment
fields. Programs, dependency indexes and calculated values are
still rebuilt on opening; saved formula-evaluation replay metadata still expands
into per-formula records.

Three fresh processes per variant compare native v4 at `29b7c8f1` against the
shared-page implementation, alternating pair order. Node 24.13.1 uses the default
heap with `NODE_OPTIONS` unset; repository tests/builds are paused during the
series. Timing includes
native preparation and prepared-runtime adoption, excludes file reads/module
initialization, and measures neither browser navigation nor time to paint.
Forced GC occurs before timing and twice after opening for retained measurements,
never inside the timed boundary. Peak RSS is the process high-water mark sampled
immediately after adoption. MB/GB below are decimal.

| Profile / measure | Native v4 | Shared pages |
| --- | ---: | ---: |
| Typical 100k: opening median | 1.642 s | 1.154 s |
| Typical 100k: opening peak RSS median | 383.0 MB | 340.5 MB |
| Typical 100k: compressed file | 360,755 B | 412,340 B |
| Typical 100k: decompressed JSON | 1,325,784 B | 1,879,144 B |
| All-formula 1M: opening median | 21.938 s | 18.704 s |
| All-formula 1M: opening peak RSS median | 2.959 GB | 2.194 GB |
| All-formula 1M: post-GC heap + external median | 540.8 MB | 544.0 MB |
| All-formula 1M: compressed file | 2,200,778 B | 2,535,819 B |
| All-formula 1M: decompressed JSON | 18,569,999 B | 16,110,840 B |

Opening improves 29.7% for the mix and 14.7% for formulas; peak RSS falls 11.1%
and 25.8%. Retained process memory (including input buffers and host/module data)
is effectively flat: the saving is temporary loading work, not a smaller
steady-state runtime. Both profiles' complete reopened logical
documents have equal canonical SHA-256 digests, ignoring object-key order and
undefined object properties. Probes and a subsequent source edit also pass.
Native reports retain `resultsCompared:false`; these comparisons are diagnostic
verification, not a restored production result check.

Compressed files grow 14.3% and 15.2%. JSON grows 41.7% for the mix but shrinks
13.2% for formulas; common literal source fields now occupy generic channels
rather than the previous residual dictionary. Existing native byte ceilings
remain unchanged.

Prepared export projects packed authored pages directly. A separate single
fresh-process pair measures 403 to 91 ms for the mix and 2.835 to 1.486 s for
formulas; canonical re-exports equal the input JSON. These are individual samples,
not medians. Formula-coordinate sorting and replay-record encoding remain work
in this path. Ordinary full-document materialization and worker transfer retain
their existing contracts: materialization medians remain about 1.0/10.0 s for
100k/1M. Committed-document adapter export then measures 269 to 284 ms for the
mix (5.6% slower) and 4.273 to 3.348 s for formulas (21.6% faster). This route
groups already-materialized authored records and captures at most 64 cells at a
time, without constructing a temporary runtime store. Prepared-export gains must
not be claimed as browser autosave gains.

The production build is 3,735,614 B raw JavaScript and 975,807 B gzip, with
798,512 B gzip before the grid is usable. The measured raw increase from native
v4 is 9,410 B. The owner approved promotion on 2026-10-15 and raised only the
total raw JavaScript ceiling from 3,730,000 B to 3,740,000 B. The build passes
this ceiling and all other unchanged bundle ceilings.

Compiled Bun.WebView checks cover 150 serialized edits/reload and dense mixed
page download/edit/reopen, including rejected-open preservation. The separate
VLRP-scale autosave budget check measures 910 ms with a 46 ms maximum main-thread
gap, within the unchanged 1,500/75 ms limits. This is one browser process without
a paired baseline; it establishes budget compliance, not an autosave speedup.

Raw samples and temporary bundles are under `.tmp/packed-native-pages/` and
are not committed. The table uses the final implementation after sparse-property
validation and direct export grouping; the initial prototype batch is retained
separately under `initial-measurements/` and is not pooled with it.

#### Full recalculation and opening breakdown

A diagnostic pass at `335ad2db` separates native opening from the public
`workbook.recalculate` / `mode: "all"` command on the same 100k-row by 10-column,
1M-formula fixture. Its native v5 SHA-256 is
`037c352e1f6e3c7dbea825ddc0d9420a2394940fcab1e4e902cf72cd70e62e71`.
Three fresh plain Node 24.13.1 processes use the default 4,496,293,888 B heap and
unset `NODE_OPTIONS`. Opening has the preceding prepare/adopt boundary; after
opening, two GCs run outside timing, then the complete recalculate-all command
is timed through publication. The already compiled programs and published
results/dependencies remain present. There is no preparation scheduler, browser
or file I/O in either timed boundary.

Plain opening samples are **19.405 / 19.804 / 19.854 s**, median **19.804 s**;
recalculate-all samples are **29.095 / 29.516 / 29.075 s**, median **29.095 s**.
The opening median is 5.9% above the earlier 18.704 s; desktop background work
was observed, so this batch is not an idle-host regression comparison. All
completed samples are retained and kept separate from the preceding batch.

Three separate instrumented fresh processes alternate with the plain runs.
Their opening/recalculation medians are 19.841/29.330 s. The table gives
exclusive component medians, including natural GC time within each scope;
component medians and rounding need not sum to the median total. The initial
load's calculation pipeline alone, including compilation, ordering, evaluation
and metadata construction, has a 15.530 s inclusive median. This is distinct
from both formula evaluation alone and the public recalculate-all command.

| Work, seconds | Opening | Recalculate all |
| --- | ---: | ---: |
| Decompress, parse/decode native records, validate/adopt authored pages | 1.37 | — |
| Validate and build retained formula clock/seed inputs | 2.59 | — |
| Classify formula cells, compile and pack programs | 2.72 | — |
| Prepare locations and order formula dependencies | 1.92 | 7.35 |
| Evaluate formulas, observe reads and write results | 3.43 | 6.12 |
| Prepare formula/dependency metadata | 6.28 | 7.75 |
| Seal dependency traces and reverse index | 0.66 | <0.01 |
| Other selection, projection cleanup and finalization | 0.79 | 7.93 |

One additional narrow instrumented process isolates full dirty selection inside
the last row: **0.321 s during opening / 6.712 s during recalculate-all**. This
is one diagnostic sample, not a median. The full command marks every program
dirty using selection that follows the existing reverse index and reads prior
calculated cells. On opening, compilation already selected the formulas against
empty prior indexes/results. Ordering also differs: loading's document feed can
read direct-reference channels; the live command uses the ordinary stored-program
reference path. Evaluation and metadata reconciliation consult existing results
and traces. Reusing programs therefore does not make the live full-command path
cheaper than constructing these simple formula chains from scratch.

Each instrumented opening and full command counts exactly 1,000,000 formula
evaluations. After every completed run, all 1,000,000 calculated numeric values
match the literal row/column oracle; retained snapshots and opening resource-error
guards pass. The physical-probe integrity suite passes all 11 tests. Probes and
raw samples are ignored under `.tmp/recalc-breakdown/`; no production runtime
source, limits or calculation policy changed.

The subsequent bulk-selection experiment changes only the existing full-program
scan: add every current formula key directly to the existing dirty set, retaining
earlier removed-owner cleanup keys and checkpoints. Incremental propagation,
volatile initialization and later invalidation remain unchanged. A separate
1M diagnostic measures the scan at 0.455 s with zero old-cell reads or reverse-
index queries, versus the preceding 6.712 s sample. It still evaluates all 1M
formulas. Cleanup/evaluation then cost more: the old scan had materialized prior
calculated cells into weak caches that later stages also consult. Changed dirty-
set insertion order can also affect locality/GC; exact attribution is unresolved.

Three alternating fresh plain processes per variant establish **no end-to-end
gain**: 1M recalculate-all medians are 29.837 s before / 30.006 s after, with
all samples retained (29.837/30.423/29.306 versus 29.954/30.006/33.621 s).
Opening medians are 21.184/20.790 s; workflow peak RSS medians are 3.396/3.343 GB.
The typical 100k control measures 0.967/0.991 s for recalculate-all and
1.227/1.657 s for opening. Host samples show another project's Node build and
Chrome activity, including large opening outliers, so these observations support
neither a firm control regression nor a speedup claim. No retries or exclusions
were used. All six calculated-value/input digests match per profile; every 1M
numeric result passes its oracle. Raw evidence remains ignored under
`.tmp/full-recalc-paths/slice-1-series/` and `slice-1/` in the primary checkout.
The isolated slice passes 8,744 affected tests, seven typechecks, independent
staff/challenge reviews, runtime/parity and app builds, repository checks and
unchanged bundle ceilings (3,735,620 B raw JS, +6 B). It is not promoted to `rust`.

The following packed-reference slice enables the existing program-owner cursor
for `input.full` as well as document loading. Names, structured references and
unsupported storage retain complete fallback expansion; scalar evaluation,
incremental ordering, alias handling, edge charges and persisted data are
unchanged. The diagnostic 1M run replaces 1,000,000 generic ordering-reference
expansions with 1,000,000 direct cursor attempts and zero generic expansions.
Ordering falls from 7.723 to 1.358 s (7.994 to 1.633 s including location setup).
The command still evaluates all 1M formulas; its full selection scan retains zero
old-cell/index queries. These are operation counts and individual instrumented
samples, not whole-command allocation totals or plain timing medians.

Fresh plain processes compare this second slice against committed bulk selection
at `b3ddb581`, using the same Node/default-heap/GC boundaries, unchanged v5 files
and three alternating pairs per profile. This batch is separate from the first
slice's contended comparison; do not attribute its gain to bulk selection alone.

| Measure | Bulk selection | Bulk + packed references |
| --- | ---: | ---: |
| 1M full-recalc samples, seconds | 27.343 / 26.802 / 27.382 | 21.371 / 21.641 / 22.873 |
| 1M full-recalc median | 27.343 s | **21.641 s** |
| 1M opening median | 19.484 s | 19.475 s |
| 1M opening peak RSS median | 2.196 GB | 2.203 GB |
| 1M opening + recalc workflow peak RSS median | 3.384 GB | 3.421 GB |
| Typical 100k full-recalc samples, seconds | 1.077 / 0.897 / 1.216 | 0.781 / 0.781 / 0.860 |
| Typical 100k full-recalc median | 1.077 s | **0.781 s** |
| Typical 100k opening median | 1.167 s | 1.205 s |

The observed full-recalc median improves 20.9% for 1M and 27.5% for the control.
Opening and workflow peak memory do not improve. Desktop background activity
remains present, including a 2.618 s control opening outlier; all samples and
host observations are retained, without timing retries or exclusions. All six
calculated-value/input digests match within each profile, and every 1M numeric
value passes its oracle. Evidence is ignored under
`.tmp/full-recalc-paths/slice-2-series/` and `slice-2/` in the primary checkout.

Final validation passes 8,747 affected tests, seven typechecks, independent
staff/challenge reviews, runtime/parity and app builds, and repository checks.
The first gate had one 5,000 ms Pivot DOM test timeout (5,038 ms); the same test
passed in isolation (1.61 s), its whole 32-test file passed, and a full gate retry
passed unchanged. No source repair, new skip or timeout increase was used. Raw JS is
3,735,628 B (+8 B for packed reads; +14 B for both slices); all existing bundle
ceilings pass. Both changes remain isolated on `codex/full-recalc-paths` pending
explicit promotion.

#### Does formula bookkeeping pay for itself?

A bounded comparison uses the optimized, unpromoted source at `8b0c2840` on
`codex/full-recalc-paths`. Production source is unchanged by this diagnostic.
The three scratch bundles share the same source and default limits:

- **Current:** incremental selection and static dependency ordering.
- **Forced full:** sets `full: true` for every calculation. This retains earlier
  edit invalidation, result publication, trace reconciliation and reverse-index
  maintenance. It also enables the packed-reference ordering cursor, whereas
  ordinary incremental ordering still expands stored references. This compares
  the existing incremental and full paths; it does not isolate selection alone
  or represent an engine without dependency tracking.
- **Restricted ordering elision:** returns the existing sorted formula locations
  from the ordering generator. Call-site location preparation and sorting remain.
  The tested fixtures are shallow and already in dependency order, including
  setup/load. This omits static edge-limit checks and ordering checkpoints, so it
  is a restricted counterfactual, not a generally equivalent runtime change.

Three fresh plain Node 24.13.1 processes per strategy/workload rotate
current/full/elision, full/elision/current, elision/current/full. `NODE_OPTIONS`
is unset, the heap limit remains 4,496,293,888 B, and two forced GCs precede each
timed command. The native fixture and SHA-256 are the same as above. A full
recalculation precedes the local edit: replace the middle row's first formula
with `=900000`, preserving one million formulas and changing ten results.
The 10k fanout has one literal source and 10k direct dependents. The 10k branch
fixture flips `IF(A1,Brow,Crow)` between equal-valued branches, then edits an
inactive branch cell and an active branch cell. Timers cover complete public
commands through publication; validation, setup and forced GC are outside edit
timers. These are cold-after-GC commands in fresh workflows, not typing latency
or a steady-state browser benchmark. The preceding complete-state guards and
captured clock/seed inputs differ from earlier batches, so the absolute full-
recalc median is not a direct regression comparison with those measurements.

| Command, plain median | Current | Forced full | Restricted ordering elision |
| --- | ---: | ---: | ---: |
| 1M formulas, recalculate all | 22.700 s | 22.618 s | 20.831 s |
| 1M formulas, edit one ten-formula row | 48.25 ms | 22.525 s | 49.67 ms |
| 10k fanout, all formulas affected | 278.94 ms | 242.07 ms | 223.28 ms |
| 10k branches, switch every dependency | 942.03 ms | 890.44 ms | 854.31 ms |
| 10k branches, edit inactive branch | 1.84 ms | 469.71 ms | 1.92 ms |
| 10k branches, edit one active branch | 2.60 ms | 472.22 ms | 2.54 ms |

Current/full/elision full-recalc samples are respectively
21.501/22.890/22.700, 22.798/22.618/22.607 and 21.248/20.831/20.437 s.
Local-edit samples are 48.253/48.827/48.188 ms,
22.531/21.985/22.525 s and 51.239/47.896/49.672 ms. All samples are retained;
there are no timing retries or exclusions. Host CPU snapshots are retained,
but this is not a controlled idle-host or browser comparison. Process-lifetime
memory peaks include preceding guards and are not used to claim memory gains.

The current selective path delivers large savings relative to the current
forced-full path on these edits: the local 1M edit is about **467 times faster**,
and the inactive/active branch edits about **255/181 times faster**. These are
observed path ratios, not total bookkeeping ROI against an optimized engine
without an index. Exact stamp coverage
checks confirm ten, zero and one refreshed formulas respectively, versus every
formula under forced full. A branch switch refreshes all 10k formulas and
retargets their actual read records even though displayed results do not change.
Matching results alone would not establish that the index was updated correctly.

When every formula is affected, selection cannot avoid evaluation. Forced full
is 13.2% faster on fanout and 5.5% faster on branch switching, despite retaining
dependency maintenance and earlier invalidation. The packed-reference versus
expanded-reference difference prevents attributing these gains to selection or
index cost alone. Restricted ordering elision improves full-recalc median 8.2%,
fanout 20.0% and branch switching 9.3% on these layouts; removing that stage is
not a path to a twofold full-recalc gain here. Existing reversed-chain and
resource-limit behavior still requires ordering semantics outside this study.

Every completed command checks all values, formula inputs, actual dependency
traces and per-formula replay stamps outside timing; normalized value/input/trace
digests agree across all strategies and repetitions. Retained snapshots are
also checked. Eighteen small smoke processes cover all strategies, plain and
instrumented, including exact undo/redo document equality. Scratch tooling,
source/bundle hashes, raw samples and host observations are ignored under
`.tmp/bookkeeping-comparison/` in the primary checkout. Instrumented phase runs
are separate from the plain samples; setup/opening scopes include per-formula
dirty-wrapper timing overhead and are not used for opening performance claims.
`plain-series/summary.json` retains every sample and the minimum/maximum range
for every table entry, including fanout and all branch controls.

One separate current-path diagnostic measures the complete 1M full command at
22.394 s, with exactly 1,000,000 evaluations and packed-reference cursor reads.
Its exclusive scopes are:

| Full-recalc work | Diagnostic time |
| --- | ---: |
| Select every formula | 0.465 s |
| Clear prior result projection | 4.217 s |
| Prepare locations and order dependencies | 1.771 s |
| Evaluate, observe reads and write results | 8.243 s |
| Reconcile formula/dependency metadata | 7.570 s |
| Seal evaluation stamps | 0.113 s |
| Seal traces and reverse index, combined | <0.001 s |

These are individual instrumented scopes, including natural GC, not medians or
additive promises of removable work. Evaluation includes observation and writes;
it is not arithmetic-only. The final index seal being cheap does not make
tracking free: metadata still reads and compares every prior trace, even when
the reverse index itself is unchanged. Full selection performs no prior-cell
reads or reverse-index queries. By contrast, the local diagnostic evaluates ten
formulas, expands ten ordering-reference lists and performs eleven selection
queries. Its dirty include/invalidation scopes total 0.452 ms and ordering with
setup 0.412 ms within the 48.079 ms public command.

The separate 10k fanout diagnostics evaluate 10k formulas and make 10,001
selection queries plus 10k prior-cell reads in **all three strategies**. Current
ordering expands 10k reference lists and costs 66.44 ms; forced full makes 10k
packed-cursor reads and costs 15.12 ms. Ordering elision makes neither kind of
reference read. These exclude the retained 2.93/3.26/3.45 ms location setup;
dirty propagation still costs 59.02/57.49/55.32 ms and forced full adds a 4.82 ms
bulk scan. Other scopes also move, so the 51.32 ms ordering difference is not
an additive whole-command promise or proof of a selection-policy win.

On the current branch-switch diagnostic, metadata preparation costs 136.86 ms
and finishing changed traces costs 326.65 ms. The latter scope **includes applying
reverse-index updates** in `planFinishedDependencies`, not just packing traces;
the subsequent final index seal is another 2.25 ms. Evaluation/observation/writes
cost 338.06 ms, despite unchanged displayed results. After retargeting, inactive
and active edits evaluate zero/one formulas and make one/two selection queries.
This is why the index must follow actual reads rather than only result changes.
All nine diagnostic processes pass the same complete guards, with evaluation
counts matching stamp coverage. Their latencies remain separate from plain
performance claims; no production limits, budgets or code were changed.

The next bounded experiments should isolate packed cursors in incremental
ordering for all-affected edits, then attribute unchanged-trace reconciliation
more finely before trying packed comparison of prior records. The entire
7.570 s metadata scope is not proven removable. Preserve ordered reads, every
dependency channel and exact fallback when anything changes; unchanged values
do not prove unchanged dependencies. Local ordering is already too small to
offer a material local-edit gain in this probe. Retain the index and optimize
its consumption, with the equal-valued branch switch as a required control.

#### Accepted range execution and direct ordering (2026-10-18)

`ca93a70b` is the accepted code baseline. The direct contiguous-range and
incremental direct-reference experiments are closed. The original direct-cursor
fanout result was 55.5 → 48 ms (**13.5%**), below its predeclared 15% target;
the owner accepted that miss as a one-off exception. It remains recorded in the
experiment and integration commits. The single combined Bun.WebView comparison
measured fanout 56 → 49 ms, active `IF`/`LEN` range edits 70 → 35 ms, inactive
range edits 52 → 17 ms, active full recalculation 117 → 55 ms and inactive full
recalculation 43 → 14 ms. State fingerprints matched; the scalar full control
was 14 → 14 ms. These are separate paired observations, not additive gains.
The fixed production bundle check passed at 3,741,900 / 3,742,000 raw JavaScript
bytes. The individual range rows remain in `.tmp/range-compile/results-final.jsonl`;
the combined browser rows remain in `.tmp/combined-pair/results.jsonl`.

The existing seven-shape stage harness was refreshed on `ca93a70b` at both
1,000 and 3,000 formulas. The fixture, edit/full timing boundaries, three timed
samples per phase, two alternating plain/instrumented rounds and forced GC before
each command stayed unchanged. The current harness also runs an unrelated edit
after those phases; the earlier result files contain only edit/full samples.
Only the obsolete experimental cursor bundle was omitted from the build
wrapper. The table compares 3,000-formula edit medians from the pre-combination
profile and the accepted revision. Stage values come from the instrumented runs and nest
within command time; do not sum them.

| Workload | Plain edit, before → accepted | Ordering stage, before → accepted | Dominant accepted work |
| --- | ---: | ---: | ---: |
| Fanout | 73.47 → 60.07 ms | 20.83 → 5.82 ms | Calculation loop 25.88 ms |
| Chain | 78.00 → 63.61 ms | 22.14 → 6.59 ms | Calculation loop 26.22 ms |
| Diamond | 81.48 → 68.19 ms | 23.89 → 7.11 ms | Calculation loop 28.68 ms |
| Unchanged result | 58.34 → 43.86 ms | 22.20 → 6.87 ms | Calculation loop 20.24 ms |
| Dynamic branch switch | 190.04 → 171.34 ms | 26.96 → 7.96 ms | Metadata 104.31 ms (index update 90.27 ms) |
| SUM ranges | 232.68 → 213.83 ms | 27.26 → 9.79 ms | Calculation loop 174.12 ms (run 159.40 ms) |
| Mixed scalar/SUM | 165.83 → 149.12 ms | 25.47 → 8.24 ms | Calculation loop 110.99 ms (run 96.05 ms) |

On dynamic branch switches, all 3,000 actual-read traces change, and
`ReadIndexEditor.updateTrace` accounts for 90.27 ms of the 104.31 ms metadata
stage; full recalculation changes no traces and records zero index-update time.
The accepted range compiler helps the active `IF`/`LEN` case above, but the
seven-shape range fixture uses formulas shaped like `=SUM(B2:B101)+A1`, which
still take the interpreter fallback. Its evaluation/run stage remains 159.40 ms for edits and
211.35 ms for full recalculation. The earlier SUM compiler prototype was flat
or slower at 3,000 formulas and exceeded the fixed bundle ceiling, so this large
stage is not evidence that the same compiler approach will help.

The stage profile identified `updateTrace`, but did not distinguish entry
diffing from persistent page edits. The bounded follow-up below resolved the
draft-maintenance cost without changing compiler or scheduler behavior. Raw
pre-combination and refreshed 1,000/3,000 rows remain separately under
`.tmp/scheduler-review/results-{1000,3000}.jsonl`
and `.tmp/scheduler-review/results-ca93a70b-{1000,3000}.jsonl`. All 28 rows per
size matched their prior final value and formula count; each accepted shape had
the same state digest in both plain and instrumented rounds.

#### Reverse-index draft bounds (2026-10-18, promoted)

The bounded candidate `5d12010b`, based on accepted code `ca93a70b`, is promoted
to `rust` as `24879585` after its existing documentation commit. Private index
drafts now maintain only their first locator during editing. The existing
`sealLeaf` and `sealBranch` paths compute spatial bounds and leaf prefix maxima
from the final contents. Comparator routing, edit order, split/merge thresholds,
obsolete-locator replacement and the published index representation are
unchanged. Owning-layer tests cover expanded/shrunken bounds, first-locator
replacement across trace segments, split/merge, exact ordered intersections and
retained snapshots; existing tests cover branch underflow, limits, cancellation,
undo/redo and history.

A separate temporary diagnostic split `updateTrace` entry-map construction,
diffing and tree edits. Across three 3,000-formula branch-switch samples, each
version made 3,000 index updates and 18,077 first-locator refreshes per command.
The baseline refreshes rescanned **1,900,439–1,911,226** draft entries or children
for spatial bounds; the candidate rescanned **zero**. Baseline instrumented
map/diff/tree times were 7.1–8.5 / 2.7–3.3 / 141.9–177.1 ms; candidate tree-edit
time was 7.2–8.3 ms. These probes include timing and counting overhead and are
not the browser latency samples or additive savings claims.

One completed paired Bun.WebView comparison ran two alternating A/B, B/A rounds
against pinned `ca93a70b`. Each scenario used two warmups and six timed complete
commands per variant and round. Values and dependencies of every formula were
checked outside the timers, along with formula-evaluation presence and a final
cells/dependencies/reverse-index fingerprint. Fresh evaluation timestamps and
random seeds were excluded from cross-process fingerprints; the first pair
stopped when the harness included those nondeterministic fields, then the
corrected comparison completed without changing runtime source or timing
boundaries.

| Browser command, pooled median | Baseline | Candidate |
| --- | ---: | ---: |
| 3,000-formula branch switch | 111 ms | **67 ms** |
| 3,000-formula unchanged trace | 38 ms | 38 ms |
| 3,000-formula sparse edit | 1 ms | 1 ms |
| 1,000-formula, 100-cell range edit | 63 ms | 63 ms |
| 3,000-formula full recalculation | 30 ms | 29 ms |

Branch-switch round medians were 113/111 ms baseline and 67/67 ms candidate.
The other controls show no material regression at this resolution. Browser
JavaScript heap readings were unavailable (`performance.memory` returned null).
A separate fresh Bun process per variant and scenario sampled heap/RSS outside
the browser commands and forced GC before setup and after the final command.
For branch switching, post-GC retained heap was 56.8/47.3 MiB baseline and
52.5/61.6 MiB candidate across the two rounds: no consistent retained-heap
direction. Sampled peak process RSS was 351.5/370.4 MiB baseline and
345.3/340.1 MiB candidate. These are two process samples, not continuous
browser peaks or evidence of a general memory reduction.

Staff diff review, `npm run verify:change`, `npm run check`, the production app
build and every unchanged bundle check passed. Total raw JavaScript is
**3,741,733 / 3,742,000 B**, leaving 267 B of headroom. The raw separate
diagnostics remain in `.tmp/reverse-index/diagnostic-3000.json` and
`diagnostic-candidate-3000.json`; all completed browser and Bun memory rows,
including both rounds and controls, remain in `.tmp/reverse-index/results.jsonl`
with the harness and pinned bundles. **This experiment is closed.** No further
index optimization is part of this slice.

#### Packed coordinate identities (2026-10-16, isolated branch)

The runtime now computes cell identities from bounded coordinates instead of
constructing/parsing JSON identities or registering temporary per-cell IDs. The
shared `core/cell-address` helpers encode a worksheet position as
`row * 16384 + col` (34 bits), and a catalog-scoped workbook position as
`sheetOrdinal * 2**34 + cellKey` (53 bits, at most `9007199254740991`). These are
exact JavaScript numbers, using arithmetic rather than 32-bit bitwise operators.
`LocationCodec` retains only a copied sheet catalog and its ordinal map; there
is no per-cell registry, reverse coordinate array or interning cache. The same
catalog gives the same keys across calculations. Workbook keys do not cross calculation
or snapshot scopes, so later sheet additions/deletions may safely change
ordinals. Native data and published history keep their existing representation.

This requires Excel-sized worksheets: at most 1,048,576 rows and 16,384 columns,
with at most `2**19` active sheets addressable by the codec. Existing smaller
resource limits remain. Runtime creation, native loading, commands and growth
validate through their existing owners before publication. Evaluated invalid
references return `#REF!`; lazy branches remain lazy; arrays crossing the global
maximum return `#SPILL!`. Fixed-size structural clipping/obstruction policies
remain unchanged. The helper also replaces the five reviewed runtime point-map
keys and the session Pivot-style, clipboard-format, text-to-columns and renderer
point-cache keys. Rectangle/variant cache keys, saved string maps and dependency
trace/index payloads were not repacked. The runtime README owns the full contract.

The frozen candidate is source `86eb22b6` (runtime slice `8a484cab`), compared
with the frozen JSON runtime at `8b0c2840`, which already includes bulk full-dirty
selection and packed ordering-reference reads. Node 24.13.1 uses the default
4,496,293,888-byte heap limit, no heap override and no production instrumentation.
Three fresh processes per version/workload run sequentially in A/B, B/A, A/B
order, separate from tests/builds. All 18 processes pass complete value, formula
input, actual dependency-trace and replay-stamp checks outside the timers, plus
retained-snapshot checks. The native fixture remains SHA-256
`037c352e1f6e3c7dbea825ddc0d9420a2394940fcab1e4e902cf72cd70e62e71`.

| Public operation, median | JSON identities | Packed coordinates |
| --- | ---: | ---: |
| 1M formulas: native opening | 19.526 s | 18.851 s |
| 1M formulas: recalculate all | 23.018 s | **20.297 s** |
| 1M formulas: edit one ten-formula row | 53.702 ms | 49.932 ms |
| 10k formulas: fanout edit | 289.692 ms | 285.524 ms |
| 10k formulas: equal-valued branch switch | 977.501 ms | 965.101 ms |
| Inactive branch edit (zero formulas) | 1.926 ms | 1.907 ms |
| Active branch edit (one formula) | 2.662 ms | 2.696 ms |

Full recalculation improves **11.8%** in this study: baseline samples are
23.018 / 23.206 / 22.604 s, candidate samples 20.297 / 20.362 / 20.095 s.
CPU median also falls, 28.874 to 24.088 CPU-seconds. All 1M formulas still
evaluate; the local edit evaluates ten, fanout and branch switch 10k each, and
the inactive/active controls zero/one. Other latency differences are modest or
noisy: opening and local-edit ranges overlap, and fanout/branch controls show
little change. Fixture-setup medians are 303.754 to 294.575 ms for fanout and
887.008 to 894.191 ms for branches, also without a large gain. No 2x gain is
required or claimed. Host snapshots record desktop
CPU activity, including VS Code and WindowServer; these are observed desktop
medians, not an idle-host guarantee. Every sample is retained without exclusions.

| Native workflow memory, median | JSON identities | Packed coordinates |
| --- | ---: | ---: |
| Opening peak process RSS, before validation | 2.200 GB | 2.143 GB |
| Recalculate-all endpoint heap, before validation | 2.055 GB | **2.699 GB** |
| Recalculate-all endpoint process RSS | 3.171 GB | **3.296 GB** |
| Before local edit, after validation and forced GC: heap | 717.3 MB | 669.5 MB |
| End of workflow, after forced GC: heap | 659.7 MB | 659.7 MB |
| End of workflow, after forced GC: process RSS | 3.582 GB | 3.172 GB |
| Whole-workflow peak RSS, including validation | 3.972 GB | 3.692 GB |

The opening peak falls 57.8 MB (2.6%); its sample ranges are 2.177–2.222 GB
versus 2.136–2.144 GB. **Memory is not uniformly better:** recalculate-all ends
with 644.5 MB more heap and 125.0 MB more RSS at the median. Heap endpoints
include uncollected allocation; changed GC scheduling is a possible explanation,
not an established attribution. The later post-GC heap does not show increased
retention in this workflow, which does not universally rule out leaks. The
before-local-edit candidate heap samples are 669.5 / 669.3 / 717.3 MB. Later
process peaks include the complete validation traversals and cannot establish a
pure recalculate-all peak reduction. All command memory endpoints and samples
remain in the raw evidence. Owner acceptance of the endpoint tradeoff is needed
before promoting this isolated branch.

Separate allocation controls hold 1M identity keys plus a dirty `Set`, then
measure after GC, with three fresh alternating processes per representation.
The first-sheet native coordinates use **60.979 MB JSON versus 21.020 MB packed**.
A second-sheet namespace, whose keys exceed `2**34`, uses **60.979 versus
37.004 MB**. Thus numeric-key storage cost depends on the values/namespace; this
does not establish a universal 21 MB cost or a whole-runtime memory reduction.
Clearing the keys and dictionary leaves less than 0.058 MB over the initial
heap reading in these controls. Source inspection confirms dictionary storage
scales with sheets rather than cells. Additional plain controls pass sparse
`SUM(B1:B100000)`, cyclic-spill retries, breaking the cycle and another
independent edit, preserving a retained snapshot. Six small smoke processes also
check exact undo/redo documents.

Both slices passed staff design/diff review, independent challenge and their
`verify:change` gates, owning high-key/boundary tests, repository checks and
affected builds, including runtime parity. Bundle ceilings remain unchanged:
candidate total JavaScript is 3,738,903 B against 3,740,000 B. The final plain
bundle SHA-256 is
`1f191c102773757869eff5f1e57c215114b0c7bcfd58fe9203fec0f973237d02`.
In the primary checkout, `.tmp/bookkeeping-comparison/packed-bundles/manifest.json`
pins source/bundle hashes; `packed-plain-series/{summary.json,packed-summary.json}`
keeps timings, CPU and all command memory samples with per-process host logs;
`packed-memory-series/summary.json` and `packed-key-controls/controls.json` keep
the allocation and sparse/spill controls. For a new comparison, copy the harness
and frozen baseline into a fresh sibling scratch directory to preserve this
evidence. Run `build-packed.mjs`, `packed-series.mjs` (a fresh output directory),
`summarize-packed.mjs`, then
`build-key-controls.mjs`, `packed-memory-series.mjs` and `packed-key-controls.mjs`
in that same scratch directory. No further graph rewrite or promotion follows
from this bounded comparison.

### Direct numeric dependency construction (2026-10-16)

This bounded follow-up to `4f54059c` collects values, inputs and occupancy reads
as numeric fields, compares them with retained trace tokens, and seals changed
observations directly into the existing shared numeric channels. Ordinary
calculation no longer expands previous dependency graphs or constructs fresh
range objects before packing them. Untouched neighboring slots travel through
the existing cell-page publication path as tokens. Metadata-only changes share
their range spans; unchanged traces, dependency roots and reverse-index roots
retain identity. Frozen-cycle merging and exceptional spill restarts retain
their logical compatibility paths.

This changes temporary construction, not the retained representation: the
55-byte read payload and per-formula token/span descriptors remain. Rectangles
remain rectangles, retained pages remain immutable and shared with history, and
sheet dictionaries carry stable sheet names. Paged calculation flags, smaller
point payloads and fewer retained per-formula descriptors are later work.

The comparison freezes the baseline and candidate production sources, uses
Node 24.19.0 on Linux x64 with its default 4,496,293,888-byte heap limit, and
runs three fresh processes per source in alternating AB/BA/AB order. No tests,
builds or other benchmark processes run alongside timed operations. Both
sources open identical native-v5 bytes: the 100,000-row by ten-column,
all-formula row-chain fixture is 2,535,815 B, SHA-256
`4bd4d3198afc820cbfde717df484a6cabad6e5627983e13d289c6fc4c2499dd2`.
The candidate source manifest SHA-256 is
`b93455fd97c1fb4b6fb2a10175023a5cfb9a16d06cf74964e1bfe7a38ac1275a`.
The tracked `numeric-dependency-workflow.mjs` harness times public native
prepare/adopt, full recalculation and a ten-formula row edit. Forced GC and
complete validation remain outside timers. Every value, authored formula, all
seven dependency channels, exact evaluation-stamp coverage, retained state and
undo/redo roots pass. All samples are retained, without retries or exclusions.

| 1M-formula workflow, median of three processes | Baseline | Numeric construction |
| --- | ---: | ---: |
| Native opening | 32.581 s | **25.975 s** (-20.3%) |
| Full recalculation | 36.233 s | **25.588 s** (-29.4%) |
| Ten-formula row edit, after forced GC | 53.59 ms | **37.51 ms** (-30.0%) |
| Recalculation endpoint heap, before validation | 2,292.54 MB | **1,597.27 MB** |
| Recalculation endpoint RSS | 2,922.94 MB | 2,816.45 MB |
| Opening lifetime peak RSS, before validation | 2,002.53 MB | **2,073.03 MB** (+3.5%) |
| Final post-GC heap | 671.15 MB | 671.74 MB |

Memory is not uniformly better: opening peak RSS rises, and final retained heap
is effectively unchanged. Recalculation endpoint heap falls 695.27 MB, but
includes pending garbage and targets kept alive by WeakRef operations during
the current JavaScript job. It is neither retained-size nor peak-heap evidence.
Final external and array-buffer bytes are identical. Whole-workflow peak RSS,
including validation, is 3,447.75 versus 3,422.54 MB. The 100k-formula control
shows opening 3.235 to 2.663 s, full recalculation 3.138 to 2.227 s and row edit
23.89 to 22.45 ms. These cold-after-GC Node edits do not establish browser
typing latency or reproduce the earlier local-machine absolute timings.

The unchanged seven-shape matrix also passes all guards: three fresh processes
per source, five warmups and twenty measured edits per shape, 840 measured
edits total. Medians of process medians improve about 6.0% for fanout, 3.5% for
equivalent-chain edits, 5.8% for source-chain edits, 4.9% for changing-chain
edits, 2.1% for same-branch edits and 10.0% for branch switches. Disjoint-range
edits are neutral/noisy (89.13 versus 88.82 ms). These are three independent
process comparisons per source, not 840 independent source comparisons.

Separate diagnostic processes sample JavaScript allocation at 64 KiB, including
objects collected during the full-recalculation interval. Estimated allocations
under dependency-metadata preparation fall from 8.72 to 1.59 GB; total sampled
JavaScript allocation falls from 27.95 to 20.73 GB. Sampling perturbs execution
and excludes external buffers; these estimates support the construction-path
explanation and are not production timing or retained-memory measurements.

Non-sampling, phase-only controls use the same fixture and harness. On the
production baseline, synchronous GC in the completing job leaves 1,685.43 MB
JavaScript heap used; crossing jobs and collecting before validation leaves
728.58 MB. Disabling
only dependency logical-read WeakRef memoization leaves 1,003.06 and 663.02 MB,
respectively. This intervention changes private read identity, reconstruction
and GC behavior; it is not a shipping variant or a timing comparison. It shows
that dependency-cache kept targets materially contribute to temporary heap,
without attributing the entire candidate reduction to that cache. A single
phase-only pre-key JSON-identity control (`8b0c2840`) leaves 2,219.53 MB at the
recalculation endpoint versus 2,285.14 MB for the packed baseline, with nearly
identical same-job and next-job post-GC heaps. That single-run Linux control
does not reproduce or fully explain the earlier local 644.5 MB endpoint gap.

The affected `verify:change` gate passes 8,792 tests, seven typechecks, corpus and
changed-test checks. Runtime build/parity, app production build, repository checks,
staff review and an independent inherited-model source challenge pass. These
reviews do not substitute for the workflow's specified Claude reviewer. The
repository CLI challenge is blocked by proxy HTTP 403 responses and produced no
review report; it is not a passed gate. macOS Bun.WebView/browser performance
gates remain unrun on this Linux host. The release build adds 2,154 B raw
JavaScript (3,738,903 to 3,741,057 B), exceeding the previous 3,740,000 B ceiling
by 1,057 B. After reviewing these results and limitations, the owner approved
merging into `rust` and raising only the raw-JavaScript ceiling to 3,742,000 B.
The release bundle passes the approved ceiling and all other unchanged bundle
ceilings.

Reproduction and diagnostic switches are documented in
`packages/workbook-runtime/benchmarks/profiling/README.md`. Raw fixture bytes,
per-process results, phase samples, allocation profiles and the aggregate are
ignored under `.tmp/numeric-dependencies/series/`. Preserve those files when
running another comparison; use fresh output paths.

### Rejected retained dependency descriptor pages

The follow-up to numeric dependency construction grouped retained descriptors
into bounded numeric pages, with inline singleton descriptors for sparse owners.
Three fresh alternating Node 24.19/default-heap processes per source showed
1M-workflow post-GC heap plus external falling from 845.34 to 729.97 MB, but cold
ten-formula edits rose from 37.08 to 45.24 ms (+22%). Opening and full-recalc
timings were broadly neutral. Sparse descriptor construction regressed 16.4%,
opening median peak RSS rose 3.8%, and raw JavaScript added 2,356 B, exceeding the
unchanged ceiling by 1,413 B. The higher recalc endpoint heap was collectible in
a separate phase-only control; that did not cancel the latency/RSS regressions.
The owner rejected promotion. `rust` keeps the numeric-construction baseline
`2dba52a7`; no ceiling changed. Complete candidate sources, all 30 plain processes
and two separate GC diagnostics remain ignored under
`.tmp/dependency-descriptor-pages/`. This result favors removing measured
construction/consumption work before compressing another retained wrapper layer.

### Scalar calculated-result consumption (2026-10-16)

This experiment starts from accepted numeric construction at `2dba52a7`, without
the rejected descriptor pages. It removes repeated expansion of packed
calculated records during ordinary recalculation: cleanup reads spill fields,
scalar evaluation reads detached values through field views, and an exact
complete scalar match against the immutable base discards only that coordinate's
unpublished result edit. Changed results still use the normal captured editor
write. Spills, extra fields and explicit undefined fields require the complete
logical handling. Published storage, dependency descriptors, resource accounting,
cycle/spill policy and history remain unchanged. Native loading already uses a
scalar projection, so this primarily targets recalculation rather than opening.

The new owning-layer regression reproduces **1,152 old-result packed reads**
for 256 packed scalar slots before the change and zero after, while checking
exact calculated/dependency/index roots. Additional tests cover pending field
views, restoration/deletion/closure, explicit undefined/error shapes, detached
numbers, sparse cross-sheet boundaries, scalar-to-spill-to-scalar transitions
across 31/32 and 63/64, retained snapshots and exact undo/redo. A separate CPU
capture supports prioritizing result cleanup/writes over SCC bookkeeping; its
capture includes harness GC before the operation timer and inspector shutdown,
so it is not a pure operation timing or a savings forecast.

The frozen candidate source fingerprint is
`df0d4384f8c56d02f9257e536fa9b1cddc4c8cf2f4254d16f58597569572f04d`,
SHA-256 of Python default `json.dumps` of the parsed package manifest. The
manifest file SHA-256 is
`3d892d267293e555cf575ab8ed0eca82ddb766553a367ee3244bda37d13b9cc5`.
Node 24.19.0/Linux x64 uses its default 4,496,293,888-byte heap, production weak
caches and empty `NODE_OPTIONS`. Three fresh processes per source/size run in
AB/BA/AB order, sequentially after all verification and builds, using identical
native-v5 fixtures and the unchanged `numeric-dependency-workflow.mjs` harness.
GC and complete guards stay outside operation timers. All twelve workflows
pass every value, authored formula, all seven dependency channels, exact stamps,
retained state and undo/redo-root checks. Four earlier 100k pilot workflows and
one matrix per source remain separate from these confirmatory samples.

| Public operation, median of three processes | Baseline | Scalar consumption |
| --- | ---: | ---: |
| 1M native opening | 26.500 s | 26.678 s |
| 1M full recalculation | 26.541 s | **16.966 s** (-36.1%) |
| 1M ten-formula edit after forced GC | 38.94 ms | 38.26 ms |
| 100k native opening | 2.664 s | 2.641 s |
| 100k full recalculation | 2.277 s | **1.591 s** (-30.1%) |
| 100k ten-formula edit after forced GC | 21.63 ms | **22.98 ms** (+1.35 ms) |

The 1M full-recalc samples are 26.541 / 26.620 / 26.351 s versus
16.493 / 17.312 / 16.966 s, with nonoverlapping observed ranges. Opening shows
no consistent improvement. Cold-edit samples remain variable: 37.14 / 38.94 /
61.15 ms versus 37.12 / 46.22 / 38.26 ms at 1M, and 22.71 / 21.63 / 21.31 ms
versus 22.98 / 20.73 / 27.19 ms at 100k. All samples are retained, including the
slower ones. The 100k cold-edit median increases 6.2%, with overlapping ranges;
this work does not establish a general local-edit or browser typing-latency win.

| 1M-workflow memory, median of three processes | Baseline | Scalar consumption |
| --- | ---: | ---: |
| Recalc endpoint heap, before validation | 1,685.53 MB | **2,036.54 MB** |
| Recalc endpoint external | 173.57 MB | 174.57 MB |
| Recalc endpoint RSS | 2,853.22 MB | 2,860.57 MB |
| Opening lifetime peak RSS, before validation | 1,914.98 MB | 1,790.66 MB |
| Whole-workflow peak RSS, including validation | 3,428.34 MB | 2,970.67 MB |
| Final post-GC heap | 671.72 MB | 671.73 MB |
| Final post-GC external | 173.57 MB | 173.57 MB |
| Final post-GC heap plus external | 845.29 MB | 845.30 MB |
| Final post-GC RSS | 3,010.51 MB | 2,448.54 MB |

Retained memory is unchanged, while transient memory is mixed. Recalc endpoint
heap rises **351.01 MB** (+20.8%); endpoint RSS is close at the median, and
whole-workflow peak RSS is lower. Endpoint heap includes pending garbage, and
RSS includes allocator behavior. Process peaks include earlier phases: opening
peaks are 1,997.73 / 1,914.98 / 1,743.31 MB versus 1,790.66 / 2,229.19 /
1,754.79 MB, so lower medians do not mean every sample improves. Array buffers
are included in external and must not be added again. At 100k, final post-GC
heap plus external remains 118.24 MB in both sources.

The higher endpoint median triggers exactly one separate phase-only GC pair,
after the plain series and CPU capture. Both fresh sequential processes use
the same frozen sources, fixture, default heap and production weak-cache setting,
without allocation sampling, and pass every guard. These are single diagnostic
readings, excluded from the primary timings:

| Full-recalc diagnostic heap | Baseline | Scalar consumption |
| --- | ---: | ---: |
| Endpoint, before collection | 1,675.46 MB | 2,027.48 MB |
| After synchronous GC in the completing job | 1,069.20 MB | 796.83 MB |
| After crossing jobs and collecting, before guards | 729.15 MB | 671.62 MB |

External memory is 173.57 MB throughout the baseline; the candidate goes from
174.57 MB at endpoint/same-job GC to 173.57 MB after cross-job GC. Cross-job RSS
is 2,621.33 versus 2,262.84 MB. The candidate's extra endpoint heap is collectible
under this schedule, with lower live heap before guards and no new retained
problem observed in this workflow. This neither establishes a general leak
proof nor identifies the allocation/GC-scheduling cause. It does not erase the
plain endpoint increase, explain the earlier local 644.5 MB packed-key gap, or
turn the unchanged final post-guard memory into a retained-representation gain.

The unchanged 10k-formula mixed matrix runs three fresh processes per source in
AB/BA/AB order, five warmups and twenty measured edits per shape/process. All
840 measured edits pass value, selected-read, stamp and root-identity guards.
The table gives medians of the three process medians:

| Warm edit matrix | Baseline | Scalar consumption |
| --- | ---: | ---: |
| Fanout | 305.97 ms | 289.89 ms |
| Chain equivalent | 135.00 ms | 129.99 ms |
| Chain source | 321.03 ms | 301.97 ms |
| Chain changing | 159.20 ms | 149.66 ms |
| Branch same | 716.20 ms | 689.95 ms |
| Branch switch | 1,113.14 ms | 1,058.90 ms |
| Range disjoint | 91.08 ms | 85.71 ms |

These 3.7–6.0% median improvements do not establish a uniform tail gain. Using
the nineteenth ordered observation from each twenty-edit process as its p95,
median process p95 rises from 167.55 to 175.04 ms for changing-chain edits and
752.43 to 773.99 ms for same-branch edits; those observed process ranges overlap.
Every shape's maximum is lower in the candidate, including disjoint range
275.93 to 121.96 ms, but maxima are descriptive samples, not tail guarantees.
All 18 plain processes complete successfully and sequentially, with no retries
or exclusions. Pilot and diagnostic samples are excluded from primary medians
by their declared measurement modes, rather than by their timing results.

One separate CPU workflow per source uses the same scratch harness and passes
all ordinary guards. Inclusive sampled stack weights for cleanup fall from
6.12 to 1.02 seconds and for result projection from 5.07 to 1.47 seconds, while
`currentValue` rises from 1.25 to 1.98 seconds. These observations support
removing the larger record round trip rather than claiming every field access
is faster. The scopes overlap and must not be added; captures include untimed
pre-operation GC and inspector shutdown, and their times are excluded from the
plain comparison. Sampling is not an allocation-byte or retained-size measure.

The affected gate passes **8,798 tests**, seven typechecks, corpus validation,
changed-test lint and source-coverage checks. Runtime/parity and app production
builds and repository checks pass. Independent inherited-model design/diff and
challenge reviews find no blockers. These are not the specified Claude or CLI
roles: CLI model access remains blocked by the session proxy's HTTP 403 policy,
and macOS Bun.WebView/browser acceptance remains unrun on Linux. Raw JavaScript
is **3,741,663 B**, adding **606 B**, within the unchanged 3,742,000 B ceiling;
all other bundle ceilings also pass. No ceiling has changed.

Frozen sources, manifests, fixture bytes, the separate pilot, per-process plain
results and diagnostics remain ignored under `.tmp/scalar-calculation/`.
The unchanged harness and reproduction switches are documented in
`packages/workbook-runtime/benchmarks/profiling/README.md`. Preserve these
artifacts for any later comparison. After reviewing the measured gains,
tradeoffs and validation limits, the owner approved merging this slice into
`rust` on 2026-10-16. All bundle ceilings remain unchanged.

### Deferred native restoration experiment

The following app-local restoration design is a deferred experiment, before further
local tuning or a language change. It does not approve changing production's
recalculation policy. Microsoft documents saving Excel's
[last calculation order](https://support.microsoft.com/en-gb/excel/excel-calculation-chain-metadata)
to avoid rebuilding it on every load; that is reuse of metadata, not persistence
of a complete dependency graph.

**Data and ownership.** The native file is the sole durable source of authored data
and semantic replay inputs: clocks/seeds, spill claims, filter seeds, automatic
row heights and every retained Pivot capture/revision. Calculated values belong
to a recomputed runtime or a separately evaluated experimental checkpoint. An optional app-local sidecar supplements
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

### Physical representation study (2026-10-15, diagnostic; no runtime change)

The bounded first study profiles shipping source at `7b575c971f5c`, using the
handoff's existing native fixtures. Instrumentation exists only in diagnostic
bundles built by
[`build-physical.mjs`](../packages/workbook-runtime/benchmarks/profiling/build-physical.mjs);
[reproduction and measurement definitions](../packages/workbook-runtime/benchmarks/profiling/README.md#native-construction-and-physical-representation-study)
are maintained beside the probes. Raw inputs remain in the handoff checkout;
raw samples, CPU profiles and heap samples are in `.tmp/physical-profile` in the
main checkout. They are temporary artifacts, not new committed reports.

The fixed run list is three alternating fresh processes per plain/phase variant
for each fixture, then one CPU, one retained-heap and one cumulative-allocation
sample per fixture: **18 processes**, plus an initial 100k probe smoke. Node
v23.11.0 retains the same **4,345,298,944 B** heap limit. Opening includes file
read, recomputation, agreement and adoption. All eighteen processes pass
middle/tail value and zero-result-disagreement guards outside timing. This
shipping-path probe stops at runtime adoption; the prior experiment's session
creation and checkpoint-sidecar reads are omitted. It complements the existing
workflow harness and does not replace edit/save/browser gates.
The million-formula native input is the same 4,899,945 B file used above. The
100k control has 20k formulas, 80k literals and 30k reverse reads.

**Timing precision is limited by host contention.** No study build or test suite
ran concurrently with these samples. Chrome was busy at intake, and another
Node workload appeared during the retained-memory diagnostic; its purpose could
not be established before it exited. Retain all samples. The unexpectedly faster
instrumented series is not an optimization or an estimate of negative overhead.
These are construction diagnostics, not replacement acceptance medians or an
idle-host speedup claim. An idle-host series remains necessary before selecting
a prototype on a narrow time margin.

| Opening, seconds | Plain samples | Phase-instrumented samples |
| --- | --- | --- |
| 1M all-formula | 42.431 / 63.382 / 57.832 | 42.295 / 46.170 / 45.993 |
| Median | 57.832 | 45.993 |
| 100k typical | 2.691 / 2.683 / 2.695 | 2.774 / 2.777 / 2.701 |
| Median | 2.691 | 2.774 |

Plain median peak opening RSS is **2.901 GB** for 1M and **0.373 GB** for the
control. Memory diagnostics use forced collection and allocation sampling, so
their peaks and elapsed times are not timing baselines.

The phase scopes below are **exclusive within each process**. Rows show each
phase's median; those medians need not sum to the median opening. Native record
expansion still combines authored/result/replay wire expansion; the subsequent
semantic decoding stages are separated. Evaluation includes calculation
orchestration, not just arithmetic. Metadata includes trace finalization, stamp
insertion, reverse-entry capture and spill bookkeeping; it is not index time
alone.

| Construction step | 1M, seconds | 100k typical, seconds |
| --- | ---: | ---: |
| Envelope decompression / UTF-8 / JSON, excluding record expansion | 0.255 | 0.025 |
| Native record expansion and wire checks | 3.312 | 0.204 |
| Authored semantic decoding / ownership / packing | 3.413 | 0.605 |
| Saved result decoding / packing | 3.183 | 0.293 |
| Saved evaluation stamps and ownership checks | 2.720 | 0.076 |
| Formula/literal coordinate scan and spill-claim preparation | 1.464 | 0.284 |
| Program compilation / binding / packing and dirty selection | 3.571 | 0.195 |
| Formula ordering, including exact reference materialization | 6.446 | 0.132 |
| Evaluation and remaining calculation orchestration | 8.703 | 0.465 |
| Result-store finalization | 0.201 | 0.006 |
| Trace / stamp / reverse-entry metadata construction | 6.679 | 0.161 |
| Forward-trace store finalization | 0.201 | 0.005 |
| Reverse-index sorting / deduplication / tree sealing | 1.417 | 0.034 |
| Evaluation-stamp store finalization | 0.106 | 0.004 |
| Remaining reconstruction / result agreement | 2.491 | 0.217 |
| Candidate settlement | <0.001 | <0.001 |

Sealing also occurs inside decoding and metadata construction. A separate 1 ms
CPU sample attributes **10.989 s** of self weights to `core/owned-data.ts`,
**6.333 s** to `packed-graph.ts`, and **4.726 s** to GC. These sampled weights
overlap the phase table and must not be added to it. They establish significant
copying/graph/collection costs, not permission to remove ownership or validation.

**Retained memory and allocation churn.** In the separate 1M retained diagnostic,
post-GC `heapUsed` is 512.886 MB (499.186 MB above setup), `external` is
131.902 MB and `arrayBuffers` is 129.719 MB. Array buffers are already included
in external memory. The exact surviving packed numeric buffers total
**124.800 MB**; the retained native byte buffer adds 4.900 MB. JS heap sampling
attributes approximately **504.208 MB** to surviving allocations made during
opening. Probe WeakRefs and inspector effects are included; this is not an exact
retained-size/dominator analysis.

A separate run requesting samples of objects collected by both minor and major
GC estimates **86.114 GB of cumulative JS allocation**, excluding external
backing stores. This is a stochastic allocation estimate, not simultaneous live
memory or an exact count of temporary bytes. The control estimates 6.220 GB of
cumulative allocation and 23.932 MB of surviving sampled allocation. Independent
runs must not be subtracted to claim an exact temporary-allocation total.

| Allocation origin | 1M cumulative sampled JS GB | 1M surviving sampled JS MB |
| --- | ---: | ---: |
| Envelope / native records | 2.339 | 30.468 |
| Authored decoding | 7.834 | 21.690 |
| Saved result / stamp decoding | 12.244 | 1.180 |
| Programs | 7.431 | 25.291 |
| Ordering | 13.958 | 0.173 |
| Evaluation orchestration | 16.791 | 28.971 |
| Metadata excluding reverse-index construction | 8.074 | 0.790 |
| Reverse entries, owners, sorting and tree construction | 4.286 | 359.113 |
| Other scans / finalization / agreement / probe | 13.159 | 36.533 |

The exact census finds **900,000 reverse nodes**, and 15,630 blocks in each of
five stores: authored cells, results, programs, dependencies and stamps. There
are one million entries in each store, not five million independent expanded
cell objects. Program blocks retain eleven Float64 parameters per formula
(**88 B/formula**); trace blocks retain four Float64 coordinates per actual
point read (**28.8 B/formula**, 32 B/read). Results already use **8 B/formula**
for numeric payloads. The control's surviving packed buffers total **4.960 MB**.

The following is a physical-design screening table, **not an approved layout or
measured savings forecast**. Current JS bytes are sampled allocation-origin
attribution; typed payload bytes and logical counts are exact. Proposed payload
budgets exclude unspecified headers, shared dictionaries and irregular-case
storage. Savings are therefore conditional and must not be summed as a promise.

| Component | Current bytes per formula, 1M fixture | Candidate representation / construction path | Plausible savings to test |
| --- | --- | --- | --- |
| Reverse index | ~359.1 JS; ~399 B per read | Immutable interval pages constructed directly from trace channels. An illustrative 96 B/read budget includes six Float64 owner/bounds coordinates, three Float64 augmentations, page-local links and tags. | ~273 MB before page overhead at 900k reads; sorting/construction time still needs measurement. |
| Programs | ~25.3 JS + 88 typed | Relative formula-region descriptors with exact lexical templates and 16–32 B/formula parameter targets; compile directly into final page channels. | ~56–72 MB of parameter storage if eligible; also target repeated reference expansion in ordering. |
| Forward traces | ~16.3 JS + 28.8 typed | Specialized point records use 16–24 B/read for coordinates/tags; region descriptors can amortize repeated regular edges. Keep exact general range/function/name/visibility traces. | 7.2–14.4 MB of point payload before header changes; region savings unquantified. |
| Numeric results | ~18.9 JS + 8 typed | Specialized numeric pages, filled during evaluation without logical-result-to-generic-graph staging. | Numeric payload is already at the 8 B floor; at most the ~18.9 MB JS overhead is exposed, not a forecast. |
| Authored data / native decode | ~21.7 authored JS + ~30.5 envelope-origin JS; one text slot per cell | Validate wire records while constructing final authored channels; preserve exact formula spelling and required boundary checks. | Retained savings unquantified; target the measured expansion/capture churn instead of promising string compression. |
| Replay stamps | 1M logical entries / 15,630 uniform blocks; separate retained byte attribution unresolved | Stream validated stamp pairs into shared epoch/region records with explicit per-cell overrides. | Construction target is the 2.720 s decoding phase and metadata insertion; do not assume one stamp object per formula or discard replay inputs. |

**Feasibility and next decision.** The reverse sort/seal phase alone has a
1.417 s median. Within the three actual phase samples, eliminating all metadata
plus reverse sort/seal exposes only 7.420 / 8.278 / 8.406 s of
42.295 / 46.170 / 45.993 s opening. Native/semantic decoding alone also falls
short of halving those openings. Combining decoding, programs, ordering and
metadata/index work covers 29.445 / 31.159 / 32.057 s: halving opening solely
through that group requires removing **72% / 74% / 72%** of its measured time.
A credible 2× proposal therefore needs direct validated construction together
with much less program/reference materialization and ordering work, or additional
reductions in evaluation staging. The cumulative allocation sample points to
ordering and evaluation staging as well as retained bytes. This is a feasibility
requirement, not evidence that those reductions are attainable. No
single-component prototype is justified yet by a claimed 2× ceiling.

**Narrow copy-path follow-up.** Source-mapped analysis of the existing CPU and
cumulative-allocation samples now separates semantic consumers from generic
`ownData` and packed-graph helpers. It maps only frames from the actual probe
bundle; Node/inspector coordinates are not workbook source positions. A separate
diagnostic-only counter bundle confirms actual operation counts on the same 1M
native input, with Node v23.11.0 and the unchanged 4,345,298,944 B heap. The first
counter smoke used the shell's Node 24; the million-formula counts matched the
explicit Node 23 confirmation exactly. Neither counter run is a timing baseline.

| Copy/construction path | Exact count on the 1M fixture | Existing sampled allocation / CPU attribution | Replacement to assess |
| --- | --- | --- | --- |
| Ordering reads packed program references through `readStoredProgramReferences` / `selectFields` / `#read` | 1M selected-reference reads decode 4.9M graph nodes; ordering also creates 1M temporary program tokens. | Packed-read stacks: 9.710 GB of cumulative JS allocation and 3.822 s CPU weight. | A private indexable reference cursor reads direct-reference channels without expanded arrays/records or temporary tokens. Keep ordinary name/structured-reference materialization and resolution where required. |
| Authored formula cells are expanded for initial classification, compilation replay and cleanup replay | Each of the three passes reads 1M authored graphs / decodes 2M graph nodes. | Compilation replay consumer: 3.750 GB / 1.199 s; cleanup replay consumer: 3.746 GB / 1.094 s. The initial scan is separate. | Read kind/source fields directly. Compilation needs formula text; the cleanup pass only needs formula classification on this load path. Preserve the general command-change path and all loading charges. |
| Evaluation reads private calculated drafts via `readCaptured`, then restores domain values | 1M draft-graph reads decode 2M nodes; projection reads total 1.9M, including bounded-cache hits. | Draft-read consumer: 3.650 GB / 0.894 s. | Read scalar fields directly from private draft channels, producing the required detached domain value without a generic stored-cell graph in between. |
| Evaluation builds stored scalar/result wrappers before generic capture | Numeric value and result records are separately owned and then captured into channels. No new write-call counter was added. | Result-write consumer: 2.152 GB / 0.739 s; value-store consumer: 0.342 GB / 0.327 s. | A private validated scalar writer can fill final channels directly. Retain finite-number checks, `-0` normalization, errors and numeric-backend behavior. |
| Read collectors finish owned arrays/records, then forward storage captures channels and the reverse index captures owner/range entries | Metadata makes 5.7M `ownData` calls; 2M are already-owned reuse, not copies. | Trace-finish consumer: 3.508 GB / 1.925 s. Reverse-index allocations remain a separate dimension. | Transfer final actual-read channels once into trace storage and let reverse indexes refer to those records. Keep ordering, kinds, deduplication and unchanged-trace reuse. |
| Saved/recomputed result agreement expands records for comparison | 2M result-graph reads decode 4M nodes in reconstruction. | Agreement consumer: 7.802 GB / 2.246 s, including comparison and traversal, not copying alone. | Compare packed fields directly while preserving complete logical agreement, absence/presence, spill/error metadata, samples and charges. Do not replace semantic comparison with checksums. |

Counts and sampled weights are different measurements. Each consumer's weights
count allocations/samples once, but ownership and packed-read dimensions
overlap. The values above are not additive forecasts: comparison, charging,
traversal and final storage are still necessary, and a replacement also costs
time. Inlining can leave allocation paths under `other`. GC is not assigned to
an arbitrary consumer. This does not establish a 2× construction budget.

The clearest removable detour is **packed channels → expanded private graph →
owned copy → field inspection or recapture**. In `PackedGraphCodec.#read`, a
private decoded draft is passed to `ownData` before use; the counters distinguish
those new owned records/arrays from already-owned reuse. Reading channels can
avoid both the draft and its copy for consumers that need only fields. It does
not make the generic ownership boundary redundant. Keep ordinary observed
identity behavior, detached evaluator/extension values and all publication
guarantees; do not make `ownData` trust arbitrary frozen objects or expose mutable
buffers. Initial calculated/dependency builders already exist, so extending
their direct paths is the subject of a design, not a claim that bulk builders
are missing.

The bounded timing confirmation did not obtain an idle-host series. Its first
plain opening took 44.804 s; two-second process monitoring found active Chrome
renderers and external Node workloads in 11 during-run observations. The sample
is retained; the remaining five large and two small openings were cancelled.
No confirmation median or
new speedup is claimed. Counter/value/agreement guards passed independently of
timing precision. Raw attribution, counts and host observations are retained in
`.tmp/physical-copy-study`; reproduction and probe tests live beside the tools.

Independent staff source review accepts these as candidate eliminations, not
implementation approval. It specifically requires exact reference expansion and
per-formula budgets; detached numeric values and validation; actual trace kind,
owner, insertion/dedup rules and function metadata; unchanged-trace/root reuse;
and full agreement semantics, including property presence and array holes.

All candidates must keep existing persistent directories where useful. An edit
copies affected pages and paths into a private candidate; region edits split
only affected spans and may use ordinary irregular records. Retained versions
and undo pin old page roots and descriptors; published buffers cannot be reused
or mutated. Irregular formulas, dynamic actual reads, cycles, spills and Pivots
keep a complete fallback representation and ordinary recalculation semantics.
Use Float64/safe-integer coordinates or an equally lossless encoding; Uint32 is
acceptable only for bounded page-local offsets/links, never global coordinates.
Native clocks/seeds, spill claims and retained manual Pivot snapshots remain
semantic inputs. Cancellation discards the private candidate, one publisher
adopts it, and save failure leaves committed edits intact.

### Combined construction design

**Scope and decision.** This is a T3 proposal for internal storage and loading
construction in `workbook-runtime`, with four bounded implementation slices.
The design document itself is T0. Independent in-session staff review returned
**GO** after resolving capability equality/detachment, short-trace allocation,
page lifetime and index intersection/owner-removal requirements below. The owner
approved this reviewer in place of the workflow's Claude Opus route. The owner
approved implementation of slice 1 on 2026-10-15 and relaxed the hard 2×
requirement: accept a demonstrated useful gain, rather than an arbitrary minimum
speedup. On 2026-10-15 the owner also approved slice 2 and a raw-JavaScript
bundle increase while finishing slice 2. The resulting raw-JavaScript ceiling
was 3,720,000 B, originally covering the combined slices 1–2 build of 3,716,208 B; the owner
specified no numeric ceiling. The owner approved slice 3 on 2026-10-15 and then
directed its merge after reviewing the higher observed load RSS and incomplete
timing confirmation. That acceptance applies to this merge; general memory and
browser thresholds remain unchanged. The owner approved slice 4 on 2026-10-15;
in-session staff review returned GO-with-changes before implementation, requiring
a dedicated dependency codec, shared exact-length trace segments and persistent
live page edits. After reviewing slice 4's retained-memory gain, higher load peak,
bundle/frame failures, unresolved branch-switch cost and incomplete timings,
the owner directed its merge. The raw-JavaScript ceiling is now 3,730,000 B to
cover the measured 3,725,290 B build. General memory and browser thresholds are
unchanged; the acceptance is specific to this merge. Design sign-off
does not establish a performance gain. The owner subsequently approved promotion
and merge of combined slices 1–2, accepting the measured gain and treating
browser timing failures also observed on baseline as non-blocking for this merge.
The incomplete timing coverage and failed browser measurements remain recorded
below; existing test thresholds are unchanged. Production still recomputes.
The implementation keeps that policy,
the current evaluator/compiler, public facade, native bytes, format-adapter
boundary and single prepare/publish transaction. Spreadsheet
behavior remains the existing Excel-compatible behavior covered by runtime
tests; no new formula or file-format behavior is proposed.

The construction rule is **validate fields → write private final channels → seal
pages → publish once**. A reader that only needs fields does not expand a whole
stored graph. Ordinary observed reads still materialize immutable logical
records with the existing identity contract. Private cursors cannot escape to
evaluators, extensions, snapshots or public APIs. No caller supplies an
incremental hint or an alternative state for adoption.

#### Storage and construction

| Owner / stage | Proposed representation and construction | Necessary work retained |
| --- | --- | --- |
| Runtime document decoders | Add private field writers to the existing 64-row cell-block builders for common formula-only authored cells and scalar calculated records. Validate unknown input completely before writing each slot; copy scalar fields into channels instead of constructing owned wrappers and recapturing them. Records with formatting, annotations, spills or other fields use the complete existing codec initially. | Native decompression/JSON/envelope decoding stays in its current package. Runtime accepts the same format-neutral unknown document. Coordinate uniqueness, descriptors, accepted fields, scalar normalization, all cross-owner checks and budget charges remain. No raw input object or buffer is retained as trusted storage. |
| Initial formula feed and programs | One private load-only coordinate/kind/source view over sealed authored blocks supplies classification and compilation. The initial cleanup uses its classification mask, not full authored replay. Program blocks keep existing shared structures and parameter channels. Add an indexable cursor over their reference fields for ordering, and a block/slot execution capability for private initial evaluation. | Preserve compilation, source spelling, anchor flags, exact reference order/deduplication, sheet/name/structured-reference resolution, errors and per-formula limits. Complex reference expansion can materialize through the existing resolver. General command replay is unchanged: an empty previous program store is **not** sufficient evidence of a load. Observed program tokens retain their identity semantics. |
| Calculated projection | A tagged scalar channel in each 64-row block holds number/string/boolean/empty/error values, presence and optional-field flags. The initial evaluator reads a private draft through a scalar accessor and writes validated scalar fields directly. Unsupported record shapes use the generic codec in the same block abstraction. | Evaluator inputs remain detached domain values, including boxed numeric `CellValue`s. Preserve numeric backends, finite checks, `-0` normalization, error conversion, spill placement and budget scopes. No second evaluator or batched formula semantics. Live edits use the same logical read/write contract. |
| Actual-read traces | Per-owner descriptors retain ordered values/inputs/occupancy sequences and name/function/volatile metadata. Range records use private segmented channels, with Float64 coordinates and kind/sheet selectors. Collectors append to their private drafts and seal final records once; forward dependencies and reverse entries reference those sealed records. Metadata outside the specialized shape remains fully represented. | These are actual reads, not compiled reference guesses. Keep range normalization, per-kind insertion/dedup rules, owner identity, unresolved sheet names, function last-write behavior, unchanged-trace reuse and all tracing charges. If evaluation revisits an owner during settling, superseded private records must be released rather than accumulated. |
| Reverse read index | Replace per-entry owned AVL nodes with a persistent interval B+ tree, independently rooted by target sheet. Leaves hold sorted/deduplicated locators into exact sealed trace pages; branch/leaf bounds retain top-order and bottom/left/right pruning. Initial construction sorts locators with the current comparator, then bulk-seals leaves and branches. | Same read kinds, owner tie-breaks, duplicate behavior and intersecting owner results. Query consumers that require a particular traversal order must retain it explicitly; no semantic dependence on a new tree walk is permitted. General rectangle reads and high fanout remain supported. |
| Result agreement | Compare the two logical stores through private scalar/field cursors; use existing complete comparison for irregular records. Decode only disagreement samples or observed records. | Compare complete values and metadata, property presence, array holes and alias-value semantics, spill geometry, errors and absence. Preserve row-major samples, resource-error precedence and the existing charging sequence. Both strict and recompute modes retain their current report/rejection behavior. Checksums cannot stand in for agreement. |

Trace/index roots and segment capabilities use already-owned opaque tokens with
private weak-key payload registries, following `internal/cell-store-root.ts`;
typed arrays never enter the owned logical record graph. Register a sealed
payload once, never rebind a published token. Extend `equal-data.ts` and
`detach-data.ts` recognition: identical tokens compare equal; distinct opaque
roots must never compare equal merely because their visible marker fields
match, and detachment preserves the capability. Explicit logical readers serve
every dependency/index consumer; a token must never be mistaken for an expanded
dependency record. Compare changed logical traces completely before sealing
and retain the old descriptor/index root for a no-op. Adapt all direct consumers,
including dirty selection, calculation editors and sheet removal, in slice 4.
Tests must hold old capabilities across edits, distinguish equal-shaped opaque
tokens with different contents and prove no-op root/trace reuse.

The first layout does **not** introduce relative R1C1 regions. Shared program
structures remain shared, while coordinates and anchor flags stay in their
current lossless parameter encoding. Relative regions would add split/merge,
structural-edit and source-preservation decisions without being necessary to
remove the measured expansion detours. Their possible 56–72 MB parameter saving
in the earlier screening table is therefore excluded from this proposal's
memory case. Uniform evaluation stamps also stay as they are; the measured
15,630 blocks are not one million retained stamp objects.

#### Page size, edits and history

Keep existing persistent column directories and 64-row cell blocks. A scalar
numeric channel costs 512 B for a full block before tags, masks and directory
overhead; its 8 B/value is necessary payload, not removable allocation. A changed
cell copies its affected block payload and directory paths, never every formula
or every sheet. Generic and specialized blocks coexist and serialize through
the same logical reader. Copy/paste, fill, insert/delete, moves and sorts keep
their existing semantic plans and recompile/invalidate affected coordinates;
there is no region descriptor to repair separately.

Use 128–256 range locators per index leaf and 32–64 children per branch,
except the root; bulk sealing redistributes a short final page. Split/merge
maintenance preserves those occupancy bounds and logarithmic height. Trace
segments contain at most 256 range records. Capacities are physical bounds, not
new spreadsheet limits. Four Float64 range coordinates cost 32 B/read; owner and
sheet/kind metadata add to that. A locator uses a bounded page-table selector
and slot, targeting 8 B/entry, with object references shared in each leaf's
local page table. The page table can contain at most 256 references. Page-local
selectors/slots may be Uint32; workbook coordinates and any arithmetic remain
safe-integer/Float64. Bounds also use lossless coordinates. Account separately
for masks, owner descriptors, strings, page tables, slack and JS wrappers;
the payload arithmetic is not a retained-memory prediction.

Capacity is not allocation length: a sealed trace segment allocates channels
for its actual used slots, so a one-read owner never allocates 256 reads. Initial
construction may fill shared private segments up to the bound across owners,
then compact the final partial segment. A changed owner gets exact-length new
segments (full 256-slot segments plus an exact tail for long traces); it does
not copy every other owner sharing an old segment. Descriptors contain only
their own ordered page/slot spans. Compact superseded private slots before
sealing; retain no append-only draft arena. Tests and census cover one-read
owners, empty traces, long traces and repeated branch changes, counting both
payload slack and segment-wrapper overhead.

The ownership graph is a DAG: owner descriptors reference their segments;
segments reference only sealed payloads and bounded local scalar dictionaries.
Owner coordinates needed by a reverse query are stored as scalar segment fields,
not back-pointers. No segment references an owner descriptor, another segment,
the candidate, builder, runtime, workbook root or version/page registry. Index
leaves reference exact segments, never mutable global IDs or an append-only
version arena. A live locator can therefore pin only that segment and its
bounded local payload, not the rest of a long trace. Long traces span multiple
segments without truncation. Unchanged trace descriptors and roots are reused,
while modified owners build fresh segments. No published typed-array buffer or
writable view escapes or is ever reused for a later version.

For one inserted/deleted reverse entry, copy at most one bounded leaf and the
branch path, plus bounded siblings for split/merge/rebalancing. An update of
`k` actual-read entries costs at most `O(k log E)` paths and bounded-page copies,
where `E` is the number of indexed reads; batch shared paths inside the private
editor. There is no workbook-wide CSR rebuild on a one-cell edit. A changed
trace costs its actual length plus affected index paths; a high-fanout edit
still legitimately recalculates all dependent formulas. Intersection queries
can still visit many leaves for overlapping rectangles. Measure this against
the existing mixed/range-tail/churn controls, rather than claiming all queries
are logarithmic.

Index invariants retain the current comparator and normalized target sheet
names, including uppercase unresolved names. Intersections are inclusive:
`entry.top <= query.bottom && entry.bottom >= query.top && entry.left <=
query.right && entry.right >= query.left`. Bounds must include all descendants;
pruning can never exclude an intersecting entry. Owner identity includes sheet
ID, row and column, and read kind participates in duplicate identity. Removing
a sheet removes its **owners'** entries across target roots; it must not simply
drop the root keyed by that sheet's name. Surviving formulas' dynamic references
to a deleted/unresolved sheet stay indexed for later creation/rename, as required
by `remove-calculation-sheet.ts`. Test boundary-touching rectangles, disjoint
columns, each read kind, owner/target-sheet differences and delete/recreate.

Undo/redo retain exact old roots and pages; they do not replay calculation.
Measure a deterministic sequence of 100 localized edit versions retained at
once, undo/redo, then release/GC, as well as the first edit. Report the affected
formulas, traces and pages; run high-fanout behavior separately under its existing
controls, rather than expecting constant space for semantically changed values.
Track heap, external
and array-buffer bytes without double counting, and detect retained builders,
source records and old-root back-links. Cancellation at every construction and
sealing stage discards all private state, including unstarted generators.
Publication remains one atomic adoption. Async version checks, saved clocks/
seeds, spill claims and manual Pivot snapshots stay intact; save failure leaves
the committed version intact.

#### Combined time and memory budget

The owner removed the hard 2× promotion requirement on 2026-10-15. Keep the
accounting below as the original stretch scenario, not per-slice acceptance
ceilings. Assess slice 1 by matched end-to-end and decode-phase measurements,
allocation evidence and implementation cost. A smaller repeatable gain is
acceptable. An effect hidden by host noise is inconclusive, not a pass or a
reason to keep tuning indefinitely. Correctness, memory, existing workflow
budgets are unchanged. The only bundle exception is the owner-approved raw-JS
ceiling, now 3,730,000 B after the owner-directed slice-4 merge; other ceilings
remain unchanged.

Use one existing process for additive arithmetic, not the independent phase
medians: `all-formula-1m-phases-timing-3.json` took 45.993 s. It was not an
idle-host confirmation. The table gives the **original stretch ceilings** for
that accounting example, not forecasts inferred from allocation or CPU weights
and not the current acceptance threshold. A fresh matched baseline remains
necessary before judging a candidate.

| Exclusive work group | Existing process, s | Original stretch ceiling, s | Construction lever |
| --- | ---: | ---: | --- |
| Envelope/native records, saved stamps, stamp sealing, settlement and unaccounted work | 6.844 | 6.844 | No assumed improvement. |
| Runtime authored and saved-result decoding | 6.785 | 2.500 | Validated scalar fields directly into final pages. |
| Formula scan, compilation and ordering | 11.592 | 4.000 | Field feed, direct reference cursor, no private transient tokens. Compilation/resolution remain. |
| Evaluation excluding the other named phases | 9.450 | 5.000 | Direct draft/result channels and removal of cleanup replay. Arithmetic, contexts and limits remain. |
| Metadata, trace sealing and reverse-index construction | 8.607 | 2.500 | One trace construction and paged locator index. Sorting remains. |
| Result sealing | 0.225 | 0.250 | No assumed improvement. |
| Remaining reconstruction/agreement | 2.491 | 1.250 | Complete field comparison without double expansion. |
| **Total** | **45.993** | **22.344** | **Below 22.996 s needed for 2× in this example.** |

The adjustable 39.148 s must fit within 16.152 s even if the fixed group does
not grow: about 59% must disappear. That is aggressive and **not established**
by the samples. This design covers that combined work; it does not claim the
ceilings are achievable. Missing this superseded stretch scenario does not
reject a useful gain or authorize excluding workflows or an open-ended tuning
loop. Instrumented phase times explain
a result; only plain matched runs establish the speedup.

The memory case is narrower: remove expanded graphs and the sampled ~359 MB
reverse-index object origin, while adding bounded trace/index pages. Do not
count that full sampled amount as reclaimable, or subtract allocation samples
from live heap. The prototype must report measured retained bytes per formula
and per actual read, page/dictionary/slack overhead, load/workflow peak RSS,
and retained-history cost. The earlier 96 B/read index illustration is not an
approved ceiling or a promise. Promotion requires load and workflow peak RSS
at most 10% over the matched baseline, with no unexplained retained growth after
history release; an index win alone cannot establish the time target.

#### Bounded slices and exit criteria

Each slice is a complete runtime vertical using the current load, command,
export and history paths, with an ordinary generic representation for all
other shapes. Slices 1–4 have staff source review and owner approval and are
promoted under the respective acceptance decisions recorded below.
No production switch or alternate app load API is added.

1. **Validated construction.** Add common authored/scalar-result page writers
   behind runtime document decoding. Round-trip native bytes, rejection cases,
   retained snapshots and commands must agree with the current representation.
   Measure the authored/saved-result phase group and end-to-end benefit; saved
   stamps and native decoding are controls. No 2× or per-group floor applies.
2. **Program consumption.** Add the explicit private initial-load field feed,
   ordering cursor and initial block/slot execution path. Remove full-record
   scan/compilation/cleanup replay on the measured simple-formula path. Keep
   generic live-command replay and ordinary program identity. Test names,
   structured/cross-sheet refs, cycles, errors and low per-formula limits.
3. **Calculated channels and agreement.** Use scalar projection drafts/writers
   and complete field comparison. Test custom numeric backends, errors,
   normalization, absence/presence, spills, disagreement samples, strict and
   recompute, filters/Pivot settling, clocks/seeds and resource-error precedence.
4. **Actual traces and reverse index.** Transfer actual-read channels once,
   bulk-build the paged index, then use persistent page edits for live commands.
   Differentially compare index queries and recalculated results across dynamic
   branch changes, read kinds, unresolved/resolved sheets, names/functions,
   range tails, churn and page split/merge boundaries. Validate retained
   versions, release, cancellation and undo/redo; do not ship an initial-only
   index that falls back to rebuilding everything on the first edit.

The new index uses deterministic comparator-order traversal, but does not
silently canonicalize dirty selection as a separate semantic change. Its query
consumer currently builds insertion-ordered dirty/pending work; metadata and
restart-copy loops can consume that order even though formula ordering sorts
locations later. Before accepting slice 4, differential tests must show exact
results, evaluation stamps, limit outcomes and first-rejection behavior against
the current path for the same commands. Wherever order is observable, preserve
the existing semantic processing order explicitly. If that cannot be separated
from AVL topology without changing behavior, stop and revise the index design.

For each slice, add headless behavior tests at the owning runtime layer,
run `verify:change`, affected builds, challenge and staff diff review before
acceptance. Low limits and canceled preparations must leave the prior version
unchanged. At the integrated gate, strict fresh reopen and seeded command/rebuild
checks must agree after edits, fill/paste, structure, undo/redo and save; native
output must remain equivalent, with exact bytes for the fixed deterministic
fixture. XLSX adapter tests must preserve its documented diagnostics/losses.

Use isolated counters to verify that the measured simple-formula path no longer
decodes generic graphs for ordering, the three authored passes, private result
draft reads or agreement; do not use call counts as spreadsheet behavior tests.
Run three alternating fresh **plain** processes per variant for the 1M fixture
and the typical 100k control, on the same explicit Node version/default heap,
with all samples and host contention retained. At most one bounded confirmation
series: if the host is busy, retain the evidence and defer the conclusion.
Require a demonstrated useful opening/construction gain and the unchanged memory
gates plus no regression in existing
mixed/churn, first-edit, browser interaction/frame and autosave gates; complete
browser acceptance for a candidate proposed for retention. Bundle ceilings apply
with the owner's explicit raw-JavaScript exception recorded above.

After each slice, present the measured gain and cost for staff/owner reassessment;
slices 2–4 now have owner approval for implementation. Stop if there is no demonstrated useful
gain, the host prevents a bounded conclusion, or correctness, edit/history,
memory or bundle gates fail. No fifth implementation slice,
relative-region extension, checkpoint revival, native-format rewrite or further budget
increase is authorized by this plan. Idle-host timing confirmation and the
candidate's actual page/history costs remain experimental questions.

#### Program-consumption implementation contract

Slice 2 is T3 and owner-approved. In-session staff review returned
go-with-changes; the following constraints resolve that review before coding.
Existing Excel-compatible calculation results and command semantics remain the
reference behavior; this slice changes private consumption, not formula rules.

Create a private document feed only in `planDocumentFormulaCalculation`, bound
to the exact sealed authored stores and literal seeds. It supplies repeatable
coordinate/kind/formula-source access in the existing traversal order, feeding
classification, compilation and formula-coordinate cleanup. Root orchestration
passes this capability internally; neither a boolean nor empty previous program
stores prove document loading. Ordinary commands, including the first formula
entered into an empty workbook, retain their current change-replay path.

The stored-program owner derives direct-reference access plans from exact
template paths. Plans use weak template keys and retain no per-slot buffers.
Use the cursor only when names and structured references are empty; otherwise
keep complete eager expansion inside the formula-budget runner, before any
direct-edge iteration. Preserve dependency order/deduplication, aliases,
reference anchors and spelling, charges and checkpoint boundaries. Complex
expansion failures must still precede earlier direct-edge charges.

The same owner synchronously accesses sealed program block/slots for initial
scalar execution, without temporary owned tokens or handle WeakRefs. Reuse
existing scalar instructions and their `undefined` unsupported sentinel.
Unsupported syntax keeps the existing materializer/evaluator, invalid messages,
detached extension ASTs and 128-program cache bound. Deferred cycle reevaluation
retains locations/access mechanics, not expanded ASTs. Observed program tokens
and published payloads retain their existing contracts.

All new capabilities remain preparation-local and release on completion,
rejection, return or throw. Literal seeding, spill claims, replay stamps, strict
agreement and actual reads remain intact. Result drafts/agreement, traces/index,
relative R1C1 regions and native formats are outside this slice.

Required headless exits cover direct/range/duplicate/anchored and qualified
references; unresolved/cross-sheet names and structured references; exact ordering
callback/charge sequences; invalid formulas, scalar errors, custom numeric
backends and extension mutation; cycles and blocked-spill restarts; load then
edit/undo/redo/strict reopen; ordinary first-formula commands; and cancellation
and bounded AST lifetimes. Compare loaded results, stamps, reports and limit
outcomes. Separate diagnostics must confirm the targeted authored expansions
and scalar-program tokens disappear. Run `verify:change`, independent challenge,
staff diff review, affected release builds and the approved bundle ceiling.
One fresh bounded matched opening/workflow series plus existing mixed/churn,
browser interaction/frame and autosave gates evaluates the combined candidate.
Preserve all samples and stop performance conclusions on host contention;
no further budget increase or later slice is implied.

#### Validated-construction assessment (2026-10-15)

Slice 1 was initially preserved as commit `15653488` on local branch
`codex/construction-slice-one` and is now included in the combined promotion.
The measurements in this subsection cover that first slice alone.
Common formula-only authored cells and scalar saved results now pass validated
fields into private captures through the existing builder and packed codec.
This avoids temporary logical wrappers and ownership/capture traversals while
retaining the final layout. Formatting, annotations, literals and spills keep
complete generic decoding. All error types and optional messages have explicit
coverage: an early capture-template mistake was reproduced and fixed before
the final gate.

Three alternating fresh plain processes per variant measured runtime record
construction on Node 23.11.0 with its default 4,345,298,944 B heap limit.
Each process decoded one million authored records **and** one million saved
results, with generated source arrays retained through the memory measurement.
The mixed control made every eleventh record formatted or a spill anchor,
mixing generic and direct captures within the same 64-row blocks. No host
contention was detected in these runs. Timers exclude native decoding,
calculation, adoption and browser work; these are construction results only.

| Shape | Baseline duration samples, ms | Candidate duration samples, ms | Median reduction | Median peak RSS, baseline → candidate |
| --- | --- | --- | ---: | --- |
| Common | 5395 / 5387 / 5349 | 3690 / 3693 / 3694 | 31.4% | 844.7 → 764.5 MB |
| Mixed | 5773 / 5808 / 5851 | 4208 / 4315 / 4244 | 26.9% | 918.3 → 838.3 MB |

Retained heap deltas stayed essentially unchanged: 37.39 → 37.34 MB common,
61.246 → 61.245 MB mixed. Separate allocation profiles showed 41.1% and 35.2%
less sampled cumulative JS allocation respectively. Those samples include
collected objects, exclude typed-array backing bytes and are neither live-heap
sizes nor exact copied-byte counts; their timings are not speedup evidence.

On the existing million-formula native fixture, counter runs confirmed
authored owned shallow records fell from 2,031,284 to 31,284 and saved-result
records from 2,031,271 to 31,271: **four million temporary owned records avoided**.
About five million fewer `ownData` calls also include one million already-owned
reuses, so that call reduction must not be called five million copies removed.
Other formula/evaluation/metadata passes remain unchanged.

The bounded full native workflow series stopped after its first baseline run
because a Chrome renderer reached 122% CPU during save. That single run opened
in 42.200 s, edited in 16.3 ms and serialized/wrote in 17.760 s; it is retained
as evidence, not a matched performance conclusion. No candidate full-workflow
sample or 100k control series followed. A small deterministic baseline/candidate
open/edit/undo/redo/save smoke produced identical native bytes. Faster whole-book
opening, full-workflow peak memory, retained-history cost and browser/frame/
autosave acceptance remain unestablished. No automatic timing rerun is planned.

The final `verify:change` passed seven affected workspace typechecks and 8,606
tests, including large native round-trip/capacity coverage, with zero uncovered
changed sources. Focused construction tests, diagnostic probe tests,
`npm run check`, and both ordinary release builds passed. An existing
incremental-import work-limit probe was retargeted to the shared field decoder;
its limits and observable assertions remain. Independent in-session challenge
and staff diff review found no remaining correctness blocker; staff confirmed
that the focused measurements show a useful construction gain under the revised
criterion. The implement/challenge CLI could not initialize in this sandbox,
so those roles ran in-session; CLI success is not claimed.

**The original raw-JavaScript bundle blocker is resolved by owner approval.** The
baseline already measured 3,703,438 B against 3,700,000 B; the candidate measured
3,714,048 B, adding 10,610 B and exceeding the ceiling by 14,048 B. Both bundle
checks failed only that ceiling; all gzip, individual chunk and CSS ceilings
passed. The owner subsequently accepted the bundle increase and approved the
next slice; the final ceiling is 3,720,000 B for the combined implementation
through slice 2. The subsequent combined promotion decision is recorded below.
The budget decision itself does not establish whole-workflow performance or
authorize slices 3–4.

Reproduction tools and measurement boundaries are documented in
`packages/workbook-runtime/benchmarks/profiling/README.md`. Raw samples, host
observations and summaries from this bounded run remain locally under
`.tmp/construction-slice-one/`; verification logs are in the isolated checkout's
`.tmp/`. Durable conclusions and sample durations are recorded here because
those scratch artifacts are not versioned.

#### Program-consumption assessment (2026-10-15)

Slice 2 source is preserved at `a0b509c8` on local branch
`codex/construction-slice-two`, following slice 1. Both slices are now promoted
to the primary checkout by owner decision. A private document capability binds
exact authored and literal owners, feeds the existing compiler, and lets cleanup use formula masks. Initial
ordering consumes direct reference channels; names and structured references
retain eager complete expansion and its error/charge order. Scalar evaluation
borrows a sealed program slot, keeping the existing instructions and generic
fallback. Ordinary command replay and observed program identities are retained.
The same reconstruction owner also serves trusted formula-environment updates.

Independent in-session staff and challenge reviews found no remaining source
blocker. Focused validation passed 109 tests; a deliberately incorrect slot-zero
access failed the varying-reference/literal test, then the restored source
passed. The final `verify:change` passed on its first attempt: seven affected
workspace typechecks, 8,620 tests including all native capacity cases, and zero
changed sources without related tests. Runtime/parity builds and the ordinary
release build passed. The implement/challenge CLI again could not initialize
inside the sandbox; the corresponding roles ran in-session. No Stryker was run.

The final combined release contains 3,716,208 B raw JavaScript, versus
3,703,438 B baseline and 3,714,048 B after slice 1. One bounded factoring pass
reduced slice 2's added cost to 2,160 B. The owner requested a ceiling increase
and completion of this slice; the final raw ceiling is 3,720,000 B. All bundle
checks pass under that limit, with other ceilings unchanged. Total gzip is
967,357 B and before-grid-usable gzip is 791,507 B.

**Opening observations are promising, but the planned acceptance series is
incomplete.** Fresh plain Node 23.11.0 processes used the same native fixture,
default 4,345,298,944 B heap and first-edit/save/100-history workflow. The two
completed pairs had no detected host contention:

| Pair | Baseline open, s | Candidate open, s | Duration reduction | Load peak RSS, baseline → candidate GB | Workflow peak RSS, baseline → candidate GB |
| --- | ---: | ---: | ---: | --- | --- |
| 1 | 41.537 | 32.066 | 22.8% | 2.487 → 2.266 | 3.349 → 3.384 |
| 2 | 40.819 | 31.795 | 22.1% | 3.074 → 2.904 | 3.316 → 3.338 |

First edits were 15.43/15.17 ms baseline and 15.98/15.04 ms candidate; native
serialize/write took 18.157/17.666 s and 16.846/16.986 s respectively. These
are paired observations, not completed three-process medians or a browser-open
speedup. The third baseline opened in 40.984 s, but a Chrome renderer reached
83–86% CPU at 40.8/42.9 s. The driver retained that sample as contended and
canceled the third candidate and the 100k timing control. No automatic rerun or
selection of replacement samples followed.

All five saved outputs had identical SHA-256
`fde6838d604f60f5a4a14aa4e9403b8eeef34c5c410532cba2ac523bf4f9b68a`.
The two complete pairs passed retained snapshots and every undo/redo check for
100 localized edits. Held-history heap deltas were 8.05/8.08 MB baseline and
8.11/8.12 MB candidate, plus 0.691 MB array buffers in both. After release and
GC, residual heap deltas were 1.69/1.73 MB and 1.756/1.756 MB respectively;
these residual deltas are consistent with the common warm-read/cache pattern
and show no distinct retained-version growth in these measurements.
Array-buffer residue was at most 0.049 MB; array buffers are included in external
bytes and must not be added twice. Observed workflow peaks were within the
unchanged +10% memory margin; the missing control remains an evidence limitation
accepted in the promotion decision below.

Independent fresh strict reopening passed for the edited million-formula save
and the existing typical 100k native fixture: zero changed cells, filter rows,
Pivots, dropped claims or resource errors. The typical reopen is correctness
evidence, not completion of its canceled timing/history comparison.

Separate counters used the same original native fixture/hash, Node and default
heap as the baseline diagnostic at `7b575c971f5c`. Combined slices 1–2 reduced
packed-graph materializations from 7,000,000 to 3,000,000: the three authored
expansion passes and ordering's reference expansion disappeared. Temporary
program roots fell from 2,000,000 to zero, as did 1,000,000 complete reference
reads and 2,000,000 authored replay reads. Classification instead scanned
1,000,000 field views. Newly owned shallow record constructions fell from
26,850,194 to 12,950,194 (13.9 million fewer). These are exact diagnostic
construction counts, not copied bytes, unique live objects or all JS allocations;
new unowned wrappers/cursors are not counted by that ownership metric. Result
draft, sealing and agreement materializations remain for later design work.

One compiled WKWebView formula control run passed all value, stamp and trace/
identity guards for chain-equivalent, branch-switch and the post-churn disjoint
range. Autosave/reopen passed at 1,217 ms against 1,500 ms, with a 62 ms main-thread
gap against 75 ms. The compiled bulk-edit gate **failed**: candidate frame time
was 100 ms against strict `<100 ms`, although paste was 917 ms and all semantic
checks completed. One unchanged-baseline comparison also failed (paste 1,204 ms,
recorded frame 105 ms). This establishes neither a new candidate regression nor
a passed frame gate; the ceiling was not relaxed and neither test was retried.

**Disposition: promoted and merged by owner approval (2026-10-15).** The owner
accepted the observed 22–23% opening gain and explicitly directed promotion of
combined slices 1–2; browser timing failures also occurring on baseline do not
block this merge. This accepts the bounded evidence with its remaining limits:
the three-pair/100k timing series is incomplete and the browser frame gate did
not pass. It does not recast those checks as successful or change their future
thresholds. Source review, functional tests, strict reopen, history checks,
observed memory results and the approved bundle limit support the merge.
Merged runtime source matches the verified candidate's 596-file SHA-256
`25957c4a61e22ecb769cba4007d3db4a23168557ea33e34d8dd69c23cd408894`.
Repository checks and the ordinary release build pass in the primary checkout.
Slice 3's subsequent promotion is assessed below. Slice 4 was approved later,
as recorded in the combined design above.
Raw evidence is local under `.tmp/construction-slice-two/`
and the isolated checkout's `.tmp/`; the source commit and these conclusions
are durable, while scratch measurements are not versioned.

#### Calculated-channels assessment (2026-10-15, promoted by owner approval)

Slice 3 was implemented as `dcd11571` on `codex/construction-slice-three`, against
the merged slices 1–2 at `f94f28b6`, and is now included in production. It shares
scalar validation with ordinary domain writes,
including boxed numeric backends, finite checks, negative-zero normalization and
formula `TypeError` conversion. Private initial projections capture validated
scalar fields and return detached evaluator values without expanding calculated
records. Exact scalar shape proofs let result agreement compare fields directly;
spills, arrays, explicit undefined fields and other graphs keep complete
`equalData` comparison. Generic projection equality, seed-root reuse, ordinary
editors, saved clocks/seeds, budget charges and single publication remain intact.
The final persisted layout and native format are unchanged.

Pre-code in-session staff review returned GO-with-changes; final source review
returned GO and independent challenge found no verified issue. The required
implement/challenge CLI attempts could not initialize their local app server
(`Operation not permitted`); the approved in-session roles supplied the reviews
and implementation instead. `verify:change` passed on its first attempt:
**8,628 tests in 1,682 files**, seven affected workspace typechecks, corpus,
test lint and zero changed source files without related tests. Focused coverage
passed 102 tests; a manual mutant allowing packed arrays to qualify as scalar
records failed the new agreement test and was restored. Repository checks,
runtime/parity builds, the ordinary app release build and nine physical-probe
tests pass. No mutation-testing framework or changed test threshold was used.

The candidate's 597 non-test runtime TypeScript files have SHA-256
`5d763715b752a22e6c152c7fa41cdb9803655c6263c60ff9e9463ff674447827`
(sorted relative paths and contents, separated by NUL). Plain probes use explicit
Node **23.11.0**, its unchanged **4,345,298,944 B** heap, and unset `NODE_OPTIONS`.
The 1M native fixture remains SHA-256
`7edf50884c669316d5bbb44b66da927d2f962f94a6b5350f34735b05019bc561`.
Builds/tests finished before measurements; the sequence was fixed at
B1/C1/C2/B2/B3/C3 for 1M, then the same sequence for the typical 100k control.
Each fresh process also edited, saved and retained/released 100 localized
history versions, checking snapshots and every undo/redo value.

| Run | Open s | First edit ms | Save s | Load peak RSS GB | Workflow peak RSS GB |
| --- | ---: | ---: | ---: | ---: | ---: |
| B1, uncontended | 32.183 | 16.342 | 18.688 | 2.582 | 3.120 |
| C1, uncontended | 27.984 | 16.224 | 18.761 | 3.061 | 3.145 |
| C2, uncontended | 27.815 | 15.236 | 16.582 | 2.915 | 3.425 |
| B2, contended | 32.344 | 17.679 | 17.435 | 2.733 | 3.160 |

The clean B1/C1 pair opened **13.05% faster**, but load peak RSS increased
**18.53%**, above the existing 10% promotion allowance. Workflow peak RSS rose
0.80% in that pair. B2 encountered other local tool-host Node processes at
20–23% CPU, 10.218 seconds into the process, during opening. The driver retained
the run and stopped: B3/C3 and all 100k timing samples were canceled. There are
**no completed three-run medians or control timing conclusion**, and no retry
series was run. Do not average the contended baseline into an acceptance claim.
The two candidate observations are promising timing evidence, not a memory pass.

The clean pair's retained-history heap increase was 8.221 MB baseline / 8.262 MB
candidate; after releasing history the residual increases were 1.860 / 1.901 MB.
Retained array-buffer increases were both 690,896 B; released residuals were
41,440 / 27,616 B. These observations show no distinct candidate-specific version
growth, but do not explain the higher transient load RSS. Array buffers are
included in external memory and must not be added to it.

Separate instrumented construction counters, using the same fixture/Node/heap,
confirm **3,000,000 → 0 packed-graph materializations**: 1,000,000 private result
draft reads and 2,000,000 agreement reads disappear. Owned shallow-record
constructions fall **12,950,194 → 4,950,194**, eight million fewer. These are
operation counts, not copied bytes, live objects or all allocations; new unowned
scalar tuples, field readers and domain values are not included in that metric.
Counter-run timing/RSS is diagnostic only. Result sealing still writes the
ordinary final packed payload, and trace/index construction is unchanged.

All four edited 1M outputs are byte-identical, SHA-256
`fde6838d604f60f5a4a14aa4e9403b8eeef34c5c410532cba2ac523bf4f9b68a`
(4,899,978 B). Independent fresh candidate processes strictly reopen an edited
1M output and the original typical 100k control, with every report count zero,
no semantics change and expected numeric values. The small 70-cell workflow
smokes also pass both variants, including 100 retained versions, and produce
identical saves. These functional control checks do not replace canceled timings.

The compiled Bun.WebView autosave/reopen check passes at **783 ms** against
1,500 ms, with a **42 ms** maximum sampled main-thread gap against 75 ms.
The bulk-edit check **fails** its strict `<100 ms` frame gate: candidate **108 ms**,
one unchanged-baseline comparison **104 ms**. Neither was retried. All semantic
checks completed (107,384 stored cells, clear, undo/redo and native persistence).
Candidate paste/clear/undo/redo measured 927/246/158/56 ms; maximum paste gap was
123 ms, interaction latency 108.0 ms and handler time 2 ms. The baseline also
failed the frame gate; this establishes neither a new candidate regression nor a
passed frame gate. One unprofiled WKWebView chain/branch-switch/post-churn-range
control run passes all value, stamp, trace and root-identity guards. Its medians
were 66.5/596/53 ms; without matched control timing, no throughput gain is claimed.

The ordinary release bundle passes all unchanged ceilings. Raw JavaScript is
**3,718,902 B**, **2,694 B** above slices 1–2 and below **3,720,000 B**. On the
candidate's Node 23.11.0 / zlib 1.2.12 build, total gzipped JavaScript is 968,169 B,
before-grid gzip is 792,194 B, largest JavaScript is 1,473,809 B / 390,720 B gzip,
and CSS is 58,766 B. Gzip differences from the primary checkout's Node 24 build
must not be interpreted as a source-only size comparison.

**Disposition: promoted and merged by owner approval (2026-10-15).** Source and
functional exits pass, and the targeted materializations disappear. Staff
recommended retaining the candidate in isolation because the clean pair exceeds
the load-memory allowance and contention prevents the complete acceptance
series. After receiving those findings, the owner explicitly directed the merge,
accepting the observed **18.53%** load-RSS increase, incomplete timing confirmation
and the browser frame failure also observed on baseline. This is an acceptance
exception for this merge, not a passed memory/frame gate or a change to general
thresholds. The bundle ceiling is unchanged. No further tuning or timing retry
was performed. Slice 4 was approved later, as recorded above. Merged runtime source matches the
reviewed and verified 597-file fingerprint above. Repository checks, the ordinary
release build and bundle checks also pass in the primary checkout. Raw data is under
`.tmp/construction-slice-three/` in the primary checkout and `.tmp/` in
`/private/tmp/msheet-construction-slice-three`; decisions are durable here and
source is preserved in git.

#### Actual-traces and reverse-index assessment (2026-10-15, promoted by owner approval)

Slice 4 is committed as `410a2ee6` on `codex/construction-slice-four` against
baseline `fb2cac4b` and is now included in production. The owner approved implementation,
and in-session staff approved the design and final source. Independent challenge
also approved the final source. Runtime source comprises 599 non-test `.ts` files,
SHA-256 `18752fa94af002bbf30aa7215fabde6366078e7f97835517ee92900894ab736b`
(sorted paths relative to `src`, path/NUL/content/NUL). No native format, public
API, evaluator or loading policy changed. The promotion budget decision is below.

Dependency blocks now use a dedicated capability-preserving codec. Complete
logical observations remain available, while forward traces and the persistent
interval B+ index share sealed range segments. Initial construction and live
metadata passes seal bounded fresh batches; changed owners do not copy old
owners' records. Equal traces reuse tokens, metadata-only changes reuse spans,
and index locator replacement refreshes ancestor fences as well as leaves.
Queries, split/merge/root collapse, cancellation and retained versions use this
same representation. Private registries expose no writable production views.

The initial live path allocated a tiny segment per changed owner and exhausted
the default heap during the all-formula capacity test. The corrected batching
path reduced a two-command, 20k-cell diagnostic from **9,040 segments / 54,240
typed-array wrappers to 80 / 480**, holding the same 18,000 reads and 990,000 B
of trace channels. The final gate passes all three native-capacity cases under
the unchanged 4,345,298,944 B heap. Its all-formula case records 3.767 GB sampled
peak heap and 4.954 GB process peak RSS; the separate baseline capacity suite
also passes (3.695 GB sampled heap / 5.016 GB peak RSS). These full build,
export/import and document-comparison workflows are not the opening probe.

Final `verify:change -- --base fb2cac4b` passes: **8,669 tests / 1,684 files**,
seven affected workspace typechecks, large persistence/capacity coverage and no
untested changed source. Repository checks, runtime builds, the release build
and 13 physical/browser-assertion integrity tests pass. A queued rename/paste regression caught
unconditional page yields; bounded work checkpoints fix it without changing the
coordinator. Initial cleanup tests now track segment identities, not owner
objects which scalar channels intentionally stop retaining. Manual pruning,
capability-equality and cleanup mutants fail their targeted tests and were
restored. The retarget regression fails before the fix and proves superseded
segments release while the new index remains live.

A true baseline/candidate comparison matches all 30 commands in five scenarios:
dynamic references and fanout, contested spills, blocked cycles, sheet lifecycle,
and first resource-limit rejection. It compares full documents including clocks
and evaluation stamps, logical traces, volatile dependencies, strict reports,
retained snapshots and exact undo/redo. Fresh processes strictly reopen the edited
1M save and original typical 100k control with zero report counts and expected
values. Both 70-cell smokes retain/release 100 versions and produce identical
saves. The edited 1M bytes also match baseline exactly, SHA-256
`fde6838d604f60f5a4a14aa4e9403b8eeef34c5c410532cba2ac523bf4f9b68a`
(4,899,978 B).

**Retained storage improves; process peak does not pass.** Fresh diagnostic
censuses use Node 23.11.0/default heap, the same pinned 1M fixture, forced GC
after crossing jobs, and no concurrent repository jobs:

| Retained endpoint | Baseline | Candidate |
| --- | ---: | ---: |
| JS heap | 514.776 MB | 382.274 MB |
| External, including array buffers | 131.906 MB | 167.002 MB |
| Heap + external | **646.682 MB** | **549.276 MB** |
| Process RSS | 2.415 GB | 2.562 GB |
| Reverse index | 900,000 AVL nodes | 3,572 pages |

Heap plus external falls **97.406 MB (15.06%)**, approximately 646.7 to 549.3 B
per formula for the complete measured workbook, not just dependency storage.
Lower live storage does not imply lower RSS: V8 reservation, native allocations,
fragmentation and transient work are outside that sum. Census instrumentation
and WeakRefs add diagnostic overhead; its times and peaks are not acceptance
baselines. Array buffers are already included in external.

The exact census finds 1,000,000 trace descriptors, 900,000 spans/actual reads,
3,517 segments, 21,102 trace-channel wrappers, 7,034 dictionary entries and one
shared empty metadata record. There are no unused segment records or segments
referenced only by the forward or reverse side. Trace channels occupy **49.5 MB
(55 B/read)**; index channels add **14.4 MB (16 B/read, including prefix maxima)**.
The 3,516 leaves have 255–256 entries; 56 branches have 55–64 children, maximum
depth two. Leaf segment tables contain 44,082 references in total. Object headers,
JS arrays, strings, descriptors and registry overhead are excluded from channel
bytes and included in the measured heap. Program/result channels remain 88/8 MB.
An isolated counter run confirms 1,000,000 trace tokens, 3,517 segment seals and
zero logical trace reads during opening. Owned shallow constructions fall
4,950,194 to 4,257,283 against the source-matched slice-3 counter capture; these
are operations, not copied bytes or live-object counts.

The single bounded alternating plain series stopped after B1/C1. Chrome renderers
and another Node process became busy 36.79 s into the candidate process, after
opening, with seven contended observations during the workflow. Remaining 1M
repeats and all 100k timing samples were canceled; nothing was retried.

| Single observed pair | Baseline | Candidate |
| --- | ---: | ---: |
| Opening | 28.087 s | 27.497 s |
| Load peak RSS | 2.439 GB | **2.893 GB** |
| First edit | 15.840 ms | 16.816 ms |
| Save/write | 17.503 s | 18.983 s, contended |
| Whole-workflow peak RSS | 3.341 GB | 3.060 GB, contended |

Opening is about 2.1% faster in this one pair, **not a confirmed speedup or
median**. Load peak RSS rises **18.58%**, failing the 10% allowance. The lower
observed workflow peak is not complete timing/memory confirmation. All 100
retained edit versions, undo/redo values and release guards pass. Heap growth
after history release is about 1.8 MB in both variants, giving no new growth
signal in this sample rather than proving universal leak freedom.

The compiled WKWebView bulk check fails the strict `<100 ms` frame gate:
candidate **111 ms**, baseline comparison **99 ms (passes)**. Neither was retried.
Candidate paste/clear/undo/redo are 944/234/158/96 ms, paste gap 142 ms, maximum
interaction latency 111.5 ms and handler time 2 ms. All semantic checks complete,
including 107,384 persisted cells and clearing them. Compiled autosave/reopen
passes at **922 ms** against 1,500 ms and a **48 ms** gap against 75 ms.
The first formula-control attempt exposed an order-sensitive JSON comparison in
the browser assertion shim: equal range fields arrived in a different object-key
order. A tiny reproduction confirms the same values; the corrected structural
comparison has regression tests for key order, wrong bounds, field presence and
array/read order. Runtime source and timing boundaries are unchanged. Two older
ownership-instrumented sequence-boundary tests fail on unchanged baseline source
with a missing ownership-registry anchor; those diagnostics were not repaired or
counted as passing in this slice.
The completed unprofiled WKWebView controls pass all values, evaluation stamps,
trace and root-identity guards. One process per source measures equivalent-chain,
branch-switch and post-churn range medians of **79.5/603.5/58 ms baseline** and
**78/800/63 ms candidate**. Branch switching is about 32.6% slower in these
observations; this remains an unresolved cost, not a repeated throughput result.
No control or timing threshold was weakened and no latency retry was performed.

The isolated release has **3,725,290 B raw JavaScript**, 6,388 B above slice 3 and
**5,290 B over the fixed 3,720,000 B ceiling**. One staff-approved factoring
recovered 294 B; no further size tuning or ceiling increase was performed.
Other ceilings pass: largest JS 1,468,584 B / 389,617 B gzip, total gzip 971,057 B,
before-grid gzip 794,979 B and CSS 58,766 B (Node 23.11.0 build).

**Disposition: promoted and merged by owner approval (2026-10-15).** Staff
approved source correctness and recommended retaining the candidate in isolation.
After receiving the findings, the owner explicitly directed its merge into
`rust`, accepting the observed 18.58% higher load peak RSS, failed browser frame
gate, unresolved single-run branch-switch cost and incomplete timing confirmation.
The raw-JavaScript ceiling alone rises from 3,720,000 to 3,730,000 B to cover the
3,725,290 B build. This does not recast the failed memory/frame gates as passing
or change their future thresholds. No additional optimization or timing retry was
performed; no fifth slice or further optimization loop is implied. The merged
runtime exactly matches the reviewed fingerprint above. Repository checks, the
release build and all bundle checks pass in the primary checkout with the new
raw ceiling. Raw evidence is under
`.tmp/construction-slice-four/` in the primary checkout; the final gate log is in
the isolated checkout's `.tmp/verify-slice-four-final.log`.

### Historical production acceptance results (2026-10-07)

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

### Current production bundle (2026-10-15)

All bundle gates pass on the merged release build. Sizes use the budget
checker's gzip method (Vite's rounded output differs):

| Measurement | Result | Ceiling |
| --- | ---: | ---: |
| Total JavaScript | 3,725,290 B | 3,730,000 B |
| Total JavaScript gzip | 971,885 B | 1,050,000 B |
| Before grid usable JavaScript gzip | 795,511 B | 820,000 B |
| Largest JavaScript | 1,468,584 B | 1,500,000 B |
| Largest JavaScript gzip | 389,528 B | 400,000 B |
| Largest CSS | 58,766 B | 59,500 B |

The owner-directed slice-4 merge raises only the raw-JavaScript ceiling from
3,720,000 to 3,730,000 B. Slice 4 adds 6,388 B over slice 3; construction now adds
21,852 B over the 3,703,438 B baseline. Other ceilings remain unchanged.
This primary check uses Node 24.13.1 / zlib 1.3.1-e00f703; the reviewed candidate
used Node 23.11.0 / zlib 1.2.12. Raw sizes match, while gzip readings differ
slightly with the compressor version.

The largest chunk is still the ~1.47 MB runtime chunk, and Vite's >500 kB
chunk-size warning remains. (September's over-budget readings, e.g. increment 949
at 1,986 gzip bytes over, predate the October work and are superseded.) Rerun
`npm run check:bundle-size` after production changes; further ceiling changes
require an explicit owner decision with measured before/after sizes.

## Archived aggregate range cache (2026-10-18)

`bef25469` adds a pass-local `stableRangeValues` cache to repeated static scalar
range reads. It remains on the experiment branch, unmerged. The accepted
duplicate-argument evaluation fix is separate. The control for the final browser
pair starts with the cache candidate's calculation source, removes only that
cache's declaration, reads, writes and invalidation calls, and asserts that the
result is byte-for-byte the fix-only `2b8177c9` calculation source, also used
at accepted `rust` baseline `8a584d52`. Both variants retain the existing
`prepareFieldSelector` scalar-field cache. Each pair uses fresh
ephemeral Bun.WebView sessions in ABBA order and times full edit commands;
values, dependency traces, spill state and undo/redo outputs agree.

Median edit times in milliseconds are shown without pooling the three pairs:

| Workload | First fix-only → cache | Second fix-only → cache | Isolated control → cache |
| --- | ---: | ---: | ---: |
| Direct ranges | 24.5 → 22 | 25 → 23.5 | 23.5 → 22.5 |
| Nested expressions | 43.5 → 38.5 | 44.5 → 40.5 | 42.5 → 37.5 |
| Shifted overlapping ranges | 25.5 → 22.5 | 25.5 → 21.5 | 26 → 21 |
| Nonreused ranges | 52.5 → 52.5 | 53 → 56.5 | 53 → 55 |

The overlap gain is repeatable, about 3–5 ms per command here. Direct gains are
smaller, and nonreused ranges are flat or slower, including the 3.5 ms slower
second pair. The cache adds another invalidation path through formula, spill and
resource-limit changes while leaving only 43 B of raw JavaScript bundle margin.
This benefit does not justify shipping another calculation cache now; keep the
candidate archived rather than layering another optimization on it.

## Archived packed-scalar reader experiment (2026-10-18)

`b40e2b68` on `codex/packed-scalar-reader` starts from accepted engine
`8a584d52` and remains unmerged. It prepares exact scalar/error shape and
channel indexes in a `WeakMap` keyed by immutable packed template. A private
optional selector reads packed base slots on an editor cache miss; pending edits,
deletions, reference-backed blocks and unsupported values retain the ordinary
field-reader path. The accepted 4,096-coordinate cache and storage format are
unchanged. Owning-layer tests cover mixed template starts, extras, invalid
numbers/errors, explicit undefined messages, detached tuples, `-0`, pending
edits and reads beyond cache capacity. `verify:change` passed on retry; the
first run's spill-order test timed out under the full suite and passed alone.

Fresh ephemeral Bun.WebView processes compared complete browser commands in
alternating baseline/candidate order. The primary case has 5,120 distinct
nonreused scalar reads across 20 formulas, exceeding cache capacity. Three
processes per variant gave first-formula times of **38/28/34 ms baseline**
versus **35/40/37 ms candidate**: no repeatable first-use gain. The first
subsequent edit improved from 43/48/38 to 31/30/34 ms. Repeated-range,
overlapping-range and 200-formula scalar-recalc controls matched formula
values, dependencies, undo/redo and reload; overlap first-formula commands
were 25/23 versus 30/31 ms. Process RSS after the first formula command was
roughly 34.5-34.6 MB in both variants. These RSS endpoints are not a browser
JavaScript-heap measurement.

The production bundle is **3,741,810 B baseline versus 3,743,579 B candidate**
(+1,769 B raw JavaScript). The candidate exceeds the unchanged 3,742,000 B
ceiling by 1,579 B. Staff review found no concrete correctness defect but
recommended rejection: the ceiling fails and first-use commands do not
improve repeatably. No additional cache or ceiling change was made.

## Archived calculated-cell payload comparison (2026-10-18)

The rejected benchmark-only candidate remains at `98891c23` on
`codex/calculated-cell-representation`, branched from accepted `85c0fabd` and
unmerged here. It selects packed calculated payloads or owned immutable
references inside the same 64-cell blocks for both initial construction and
incremental updates. Block organization, copy-on-write, compiler, scheduler, dependencies
and the 4,096-coordinate scalar-field cache are the same. Other workbook data
retain their existing storage. Reference construction is inside the measured
commands. The candidate harness in
`packages/workbook-runtime/benchmarks/profiling/calculated-representation/`
reproduces the comparison with `bun compare.mjs`; raw samples and temporary
bundles stay under `.tmp/calculated-representation/`.

Three fresh Bun.WebView processes per variant and scenario, in alternating
order, measured complete commands. The distinct case has 20 SUM formulas over
separate 256-cell ranges (5,120 nonreused reads, beyond cache capacity); the
controls use shifted overlapping and shared repeated ranges. Five additional
formulas cover boolean, text, error and numeric results. Browser medians below
are milliseconds, with about 1 ms timer resolution.

| Browser command | Packed | References |
| --- | ---: | ---: |
| Distinct: source literals including projection | 65 | 91 |
| Distinct: first formula calculation | 20 | 19 |
| Distinct: single / clustered / dispersed edit | 3 / 2 / 26 | 2 / 2 / 19 |
| Distinct: full recalculation | 10 | 8 |
| Overlap: first calculation / dispersed edit | 20 / 8 | 19 / 7 |
| Repeated: first calculation / dispersed edit | 41 / 22 | 38 / 17 |

Node 24.13.1 builds 100k literal cells and 100k mixed calculated cells in five
20k-command batches, including construction and conversion. Three fresh
processes per variant use ordinary GC for timing, with 20 seconds idle between
processes; separate memory runs force GC only at retention checkpoints. Two
attempted series immediately after the long repository gate slowed broadly
across both variants and are not pooled. These are complete-command medians
in ms:

| 100k-row command | Packed | References |
| --- | ---: | ---: |
| Five literal batches, including initial projection | 347 | 396 |
| First 20k-formula batch | 417 | 429 |
| All five formula batches | 1,828 | 1,748 |
| Single / clustered / dispersed edit | 2.13 / 1.66 / 23.55 | 1.56 / 1.50 / 19.65 |
| Full recalculation | 859 | 829 |
| Document materialization / reload | 1,339 / 3,393 | 1,034 / 3,502 |

Separate diagnostic runs confirm the representation paths: the completed
100k-row store has 3,126 packed blocks or 3,126 reference blocks (200k slots),
and the reference variant inherits no packed calculated block. During the
100k-row dispersed edit, calculated full reads take 4.47 ms packed versus
0.25 ms with references, and calculated block sealing takes 7.64 versus
2.31 ms. Both rebuild 2,560 slots in 40 blocks. These spans include probe
overhead and are not additive to plain command timings. Initial literal
projection directly projects 313 packed blocks per 20k batch; the reference
variant instead constructs 313 reference drafts.

| Post-GC heap, decimal MB | Packed | References |
| --- | ---: | ---: |
| 100k formulas, after construction (three-run median) | 81.12 | 86.96 |
| 100k, with 50 additional retained edit histories | 115.54 | 116.13 |
| 100k, after releasing histories | 100.88 | 103.96 |
| 250k formulas, after construction (one fresh pair) | 181.33 | 194.61 |
| 250k, with histories / after release | 240.52 / 219.60 | 243.05 / 226.98 |

The 250k case also has 250k literals and completes document reload and history
checks. Its process peak RSS is 2.378 GB packed versus 2.410 GB reference in
one pair; 100k peak readings vary enough that they do not establish a peak
advantage for either variant. Peak RSS includes document materialization and
reload. All paired runs agree on calculated values, dependency fingerprints,
resource-limit behavior and document digests; retained snapshots, undo/redo
and reload checks pass.

The initial small-workload result suggested an edit advantage. The completed
capacity and browser check below decides whether that advantage warrants a
production switch. Production storage remains packed.

### Capacity and release-workflow decision

The follow-up uses the existing 100k-row, 10-column **1M all-formula** capacity
inputs and a separate **1M calculated-cell, 900k-formula** numeric profile.
The numeric profile has varied A-column literals and nine dependent formulas
per row; edits change their numeric results. The preceding 100k-row mixed
profile remains the control. Six fresh timing processes per capacity profile,
ordered packed/reference/reference/packed/packed/reference with 20-second idle
intervals, use ordinary GC. Each full-size run verifies calculated values and
dependency fingerprints, exact undo/redo restoration and retained snapshots.
The table shows complete-command medians in milliseconds:

| Profile and command | Packed | References |
| --- | ---: | ---: |
| 1M all-formula construction, 50 × 20k-cell writes | 16,424 | 16,677 |
| All-formula 1 / 32 clustered / 32 dispersed A-formula edits (10 / 320 / 320 affected formulas) | 4.13 / 10.47 / 52.41 | 2.99 / 7.75 / 38.37 |
| All-formula 20k A-formula edits (200k affected formulas) | 3,075 | 2,929 |
| All-formula full 1M-formula recalculation | 9,447 | 9,626 |
| Numeric construction, 50 × 20k-cell writes | 15,792 | 15,199 |
| Numeric 1 / 32 clustered / 32 dispersed A-value edits (9 / 288 / 288 affected formulas) | 4.97 / 10.08 / 81.09 | 2.89 / 7.28 / 44.89 |
| Numeric 20k A-value edits (180k affected formulas) | 3,233 | 2,544 |
| Numeric full 900k-formula recalculation | 8,953 | 8,131 |

Controlled-GC memory runs use fresh processes and retain 50 additional edit
histories before releasing all histories and snapshots. Decimal MB of retained
heap are **577.5 / 680.7 / 606.9 packed** versus **664.5 / 765.3 / 707.9
references** for all-formula after construction / with history / without
history. The corresponding numeric values are **594.6 / 698.7 / 632.4**
versus **626.8 / 715.8 / 666.0**. Normal-GC operating peak RSS medians were
3.227 versus 3.383 GB all-formula and 3.467 versus 3.168 GB numeric; their
direction varies by fixture, so they do not establish a general peak advantage.

Fresh export and fresh reload processes keep their high-water RSS separate
from operating peaks. Strict native export/import/reopen, full canonical
document digests and the unchanged 64 MiB compressed / 256 MiB JSON caps pass
for both variants. All-formula export peaks at **2.718 / 2.593 GB** and reload
at **3.026 / 3.045 GB** (packed / references); numeric peaks are **2.674 /
2.472 GB** for export and **3.069 / 2.988 GB** for reload. These single-pair
peaks include document hashing and are not retained-memory readings.

The compiled VLRP paste gate is decisive. With the same 9,936,616-character
paste and verified 107,384 stored cells, packed completed in **930 and 884 ms**;
references took **1,632 and 1,712 ms**, both above the unchanged 1,000 ms
limit. Packed passed the complete gate on the second run; its first run narrowly
missed the 100 ms paint limit at 107 ms. Both variants passed the autosave and
IndexedDB restore gate (1,073 ms / 51 ms gap packed; 1,049 ms / 42 ms gap
references). Instrumented native import and startup reopen passed through 1M
formulas in both variants: all-formula native open took 21.877 / 20.045 s and
reopen 18.865 / 18.016 s (packed / references). The open probe has no time
budget. Its larger XLSX fixtures hit the same XML token-count export limit in
both variants before browser timing.

The unmodified production build is **3,741,810 B** raw JavaScript, within the
unchanged **3,742,000 B** ceiling. The benchmark-only Vite builds are
3,742,645 B packed and 3,742,648 B reference; both exceed the ceiling because
they include the comparison switch and marker. Their 3 B difference is not a
production-integration measurement. The failed paste gate makes the requested
condition for preparing that integration false, so production source and its
bundle remain unchanged.

**Decision: no-go for reference-backed calculated payloads.** They improve
edits, especially dispersed numeric edits, but cost retained heap and repeatedly
miss the existing browser paste limit. Keep packed calculated payloads and the
current bundle ceiling; no adaptive representation, cache or scheduler change
is justified by this comparison.

## Archived packed-block unchanged-slot reuse (2026-10-18)

The bounded candidate at `c066a1c0` on `codex/packed-block-unchanged-reuse`
starts from accepted `efe4d56e` and remains unmerged. For a touched packed
calculated-cell block with at least eight final cells, it copies encoded data
for unchanged slots into the replacement block. Changed slots still take the
validated write path; smaller and reference-backed blocks use the existing
generic path. It does not change the storage format, 64-cell blocks, batching,
compiler or scheduler. The benchmark and owning tests live in
`packages/workbook-runtime/benchmarks/profiling/packed-block-reuse/` and
`packages/workbook-runtime/src/__tests__/packed-block-reuse.test.ts` on that
candidate branch. Temporary bundles and raw samples stay under
`.tmp/packed-block-reuse/`.

Separate diagnostic builds confirm the target work was removed. Across 32
dispersed edits, unchanged slots decoded and recaptured fall from **2,016 /
2,016** to **0 / 0**, with 2,016 encoded extractions instead. During the 20k
numeric bulk edit, those counts fall from **32 / 32** to **0 / 0**, with 32
extractions. These instrumented counts are not command timing samples.

Uninstrumented Node 24.13.1 runs used three fresh processes per variant in
alternating order with 20-second idle intervals and ordinary GC. The mixed
control has 100k literals and 100k formulas; the numeric capacity case has
100k varied inputs and 900k dependent formulas. Complete-command medians in
milliseconds were:

| Command | Mixed baseline / candidate | Numeric baseline / candidate |
| --- | ---: | ---: |
| Construction | 2,223 / 2,276 | 16,007 / 15,841 |
| Single edit | 2.44 / 2.13 | 5.08 / 3.99 |
| Clustered edit | 2.00 / 1.87 | 7.66 / 9.28 |
| Dispersed edit | 26.04 / 18.00 | 80.08 / 61.93 |
| Bulk value change | 344.91 / 340.43 | 3,635.76 / 3,356.49 |
| Full recalculation | 917.84 / 866.37 | 9,271.11 / 8,942.50 |

The dispersed improvement repeats across all three samples for each workload.
The numeric bulk result is directionally better; the clustered numeric control
regresses. Paired runs agree on calculated values and dependencies. The owning
tests also cover offset shifts after delete/insert, retained nested aliases,
no-op identity, generic fallback, cancellation, snapshot, undo/redo and reload.
In a separate controlled-GC numeric capacity pair, retained heap after
construction / with history / after releasing history is **595.12 / 698.24 /
630.42 MB baseline** versus **595.20 / 699.87 / 630.44 MB candidate**.
Operating peak RSS is 3.241 versus 3.235 GB, including the measured workload;
these one-pair peaks establish no memory gain.

The compiled VLRP browser paste gate passed on the baseline at **987 ms**.
The candidate missed the complete gate twice: paste took **1,030 ms** in one
run; in the other it took **991 ms**, but paint reached **106 ms** over the
unchanged 100 ms limit. This does not establish a repeatable paste slowdown,
but it does not meet the required browser gate. The candidate production build
is **3,742,560 B** raw JavaScript versus **3,741,810 B** baseline, exceeding
the unchanged **3,742,000 B** ceiling by **560 B**. Staff review found no
additional correctness blocker and recommended archiving. **Decision: reject
the candidate despite the dispersed-edit gain.** Keep the accepted packed
storage path and bundle budget; do not tune this candidate into a codec rewrite.

## Accepted `rust` browser paste and paint attribution (2026-10-18)

Five fresh compiled-browser VLRP runs on accepted `rust` at `3e4cdb93`, with
20-second idle intervals, put paste at **846–874 ms** and the sampled paste
main-thread gap at **116–121 ms**. Clear, undo-clear, redo-clear, handler,
interaction-latency and cell checks passed. Every run missed only the strict
`<100 ms` input-to-observed-frame gate: **105, 101, 103, 100 and 103 ms**.
The gate observes a name-box change on an animation frame; it is not a direct
pixel-paint measurement.

Two separate instrumented compiled-browser runs located **7–8 ms** in TSV
parsing, **54–57 ms** in paste write construction and about **48 ms** in the
first runtime planning resume. Their initial frame-sampler gaps were
**142–144 ms**; a sampler gap bounds the interval between callbacks and does
not prove continuous JavaScript execution. The later interaction frame that
missed the gate had a **91–93 ms** callback interval after measured grid and
canvas JavaScript of about **1 ms** each. Runtime planning accounted for only
about **2 ms** there. Following publication, a grid frame took **7–8 ms**
and its canvas call **4–5 ms**. This WebView exposed neither Long Tasks nor
browser heap timing, so the remaining interval cannot be assigned to native
painting, garbage collection or scheduling from these traces.

**Decision:** retain the accepted implementation and unchanged gates. The
measured write-construction cost is in the initial paste, which already meets
its limits; staff review found no causal evidence that reducing it would fix
the later paint-proxy failure and no bounded rendering change justified by
these traces. No production candidate or acceptance reruns were made. A new
slice should first distinguish frame scheduling, compositor work and GC, or
check whether the name-box proxy tracks visible paint, before choosing code.

An interaction-identified follow-up on the same accepted `rust` build recorded
dispatch, handler completion, exact session selection publication, name-box
value, grid frame, canvas draw completion and the proxy's animation-frame
callback on the browser clock. It required the expected `C3`/`C4` target,
rather than any changed label. In two compiled WebKit runs, the **21 / 25**
interactions dispatched while paste was pending each published and drew the
expected selection; the slowest proxy callbacks were **119 / 119 ms**, with
**1 / 2** interactions at or above 100 ms. Eight idle interactions per run
reached at most **22 / 23 ms**, and twelve after-paste interactions per run
at most **40 / 40 ms**. The first paste took 872 ms; a simultaneous macOS
system-trace attempt perturbed the second run, whose 1,226 ms paste time is
not an acceptance comparison.

For the first run's 119 ms keyboard interaction, selection publication and
handler completion were immediate, the grid frame ended at 3 ms, canvas
JavaScript at 4 ms and the name-box value became `C4` at 12 ms. The proxy
callback arrived at 119 ms. In the second run's 119 ms keyboard interaction,
publication was at 1 ms and canvas JavaScript finished at 5 ms, but the
name-box value itself did not become `C4` until the 119 ms callback. Both
results are valid navigation; they place the delay after selection publication
and the first canvas call, but at different points relative to the DOM update.
Canvas JavaScript completion does not establish that pixels were presented.

A minimal WebKit page using the same synthetic pointer/key dispatch and
first-changed-label animation-frame observation had no comparable tail:
the maxima were **38 ms** across eight idle interactions, **17 ms** across
52 interactions during a cooperative 850 ms timer workload, and **16 ms**
across twelve after-workload interactions. This control isolates basic
WebView/event/proxy overhead, not the full app's work or rendering cost.
[Bun.WebView's WebKit backend](https://bun.com/docs/runtime/webview) has no
DevTools trace bridge; the bounded macOS Animation
Hitches attempt produced no exportable trace. Thus these runs cannot assign
the 119 ms to React, browser paint, compositing, GC or scheduling.

A separate Chrome trace of the same compiled app did not miss the limit
(maximum **55.9 ms** during paste), so it cannot explain the WebKit failure.
It does show why the proxy is not a visible-paint timestamp: for its slowest
interaction, the expected selection published at 0.2 ms, the final canvas
call returned at 55.1 ms, the proxy callback ran at 55.9 ms, browser `Paint`
began at 56.2 ms and the compositor reported presentation at 59.5 ms. A
51.6 ms React-vendor function call overlapped that Chrome interaction; the
trace does not establish the corresponding WebKit work.

**Current measurement after separate review:** the compiled bulk-edit test now
reports `selectionObservedOnFrameMs`: elapsed time from interaction dispatch
until an animation-frame callback observes the exact expected cell address in
the name box. It rejects a target already selected before dispatch and does
not accept an intermediate wrong label. The strict `<100 ms` limit is
unchanged. The historical **105 / 101 / 103 / 100 / 103 ms** values above
retain their original first-changed-label definition; they are not relabeled
as results of this corrected assertion.

One compiled-browser run with the corrected test observed all expected
keyboard and pointer targets, preserved the full paste/clear/undo/redo and
cell assertions, and failed the unchanged frame limit at **118 ms**. Paste
was **871 ms** and the sampled paste main-thread gap **121 ms**. This is a
single diagnostic validation, not a repeat-until-pass series. The WebKit
delay remains unresolved; early canvas JavaScript completion does not replace
the failed observation metric. A visible-paint gate or rendering optimization
needs a usable same-engine presentation trace. No production, storage or
engine code changed in this slice.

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
