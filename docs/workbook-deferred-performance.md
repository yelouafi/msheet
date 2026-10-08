# Deferred performance review

The user deferred performance optimization on 2026-09-23 to prioritize product
correctness and legacy cleanup. These are follow-up measurements, not blockers
for that phase. Do not relax or silently replace the benchmark targets. Resource
limits, atomicity, cancellation, ownership and save integrity remain correctness
requirements.

## Current priority

The user resumed performance work on 2026-10-06 after the correctness refactor.
The original bulk-edit, autosave and bundle acceptance targets are now the gates
for that work. See [the measured performance pass](workbook-performance-2026-10-07.md)
for retained changes, original-scale samples, source identity and validation.
The entries below preserve historical observations and additional profiling leads;
their former correctness-phase deferral does not override the resumed request.
No timing or resource target has been relaxed.

The [2026-10-08 formula pass](workbook-formula-performance-2026-10-08.md) follows
the investigation at `994080c7`. It reduces AST copying, observed-read allocation,
exact replay-record storage work and formula ordering costs, including disjoint
column ranges. Three paired control processes distinguish unchanged results,
changing results and changed dependency traces. Formula outliers and broader
allocation/retained-history attribution remain open; no new formula timing gate
has been inferred from the historical legacy observations.

The [changed-dependency follow-up](workbook-dependency-performance-2026-10-08.md)
profiles trace construction, dependency-store finalization and reverse-index edits
separately. A private transaction editor reduces branch-switch control medians
from 623 to 407 ms while preserving frozen snapshots and exact budget/replay
accounting. The phase/CPU harness and raw captures are committed with the report.
Fanout outliers remain open: optional diagnostics capture long ownership-registry
`WeakSet.add` calls, without establishing their engine mechanism or the cause of
the original benchmark's outlier. Investigate retention/churn with matching traces;
the ownership implementation and all acceptance thresholds remain unchanged.

The [ownership tail-latency investigation](workbook-ownership-performance-2026-10-08.md)
isolates transaction probes from assertions and records cumulative registration
activity from setup. Fixed-size retention/churn controls reproduce long calls in
Node and Chrome; WKWebView has no comparable hundreds-of-milliseconds call in
these samples. A clock-matched Chrome capture has no recorded renderer GC overlap
during its longest registration calls, and a targeted Node native dump observes
backing-table replacement across one slow call. The mechanism of larger stalls
and the unprofiled Vitest outlier remain open. A partitioned private-WeakSet
prototype reduces individual-call maxima but has no demonstrated net benefit in
the two browser processes per variant, so production ownership stays unchanged.
Raw profiles and reproduction switches
are committed; the next pass needs mechanism attribution and a browser tail gain
without sacrificing the existing throughput and acceptance gates.

The [allocation/native replacement follow-up](workbook-allocation-performance-2026-10-08.md)
attributes 77,533 registrations per fanout edit and captures the complete private
ownership-table replacement path in a source-matched Node build. Population
accounts for 53.3 ms of a 56.8 ms call; old-table clearing takes 0.7 ms in that
capture. The larger Chrome pause remains unexplained by native phases. Removing
10,001 temporary presence wrappers improves browser fanout median/p95 but also
reproduces a Chrome range-tail regression after branch churn (30.4 → 133.5 ms
worst). The candidate is retained as an experiment and production behavior is
restored. Original app gates pass on the candidate; no thresholds change. A future
allocation optimization must measure this mixed/churn control as well as fanout.

The [V2 range sequence investigation](workbook-range-sequence-performance-2026-10-08.md)
supports shifted maintenance timing: fresh/reordered range execution stays fast,
while pauses move among setup, warmup and measured edits as preceding branch
activity changes. Separate Chrome captures reproduce major GC and a shorter,
mostly separate registration stall in slow V2 range edits; baseline shows the
same pattern in warmup. These captures do not explain every uninstrumented pause
or the earlier 406 ms call. The report retains 34 clean sequences, with two
additional monitored original-order repeats pending a quiet window. Prior guards
also allocate into the shared heap, so a focused guard-allocation control is the
next causal experiment. Production remains unchanged and V2 experimental.

## Historical compiled bulk editing

Historical correctness-phase run: `.tmp/bulk-after-608.log`, original VLRP fixture with
9,989 rows, 13 fields, 9,936,616 text characters and 107,384 stored cells.

| Measurement | Observed | Existing target |
| --- | ---: | ---: |
| Paste | 1,684 ms | <1,000 ms |
| Clear | 1,174 ms | <500 ms |
| Undo clear | 303 ms | <500 ms |
| Redo clear | 48 ms | <500 ms |
| Main-thread gap | 168 ms | <200 ms |
| Interaction latency | 137.69 ms | <200 ms |
| Interaction handler | 2 ms | <16 ms |
| Interaction paint | 127 ms | <100 ms |

The run executes 129,866 assertions and checks values, clearing and history before
failing its first timing assertion. Later measurements are reported values, not
individually executed passing assertions after that failure. A single run is not a
statistical estimate. Increments 609 and 610 tested and reverted array-descriptor
and row-cache changes; their timings do not describe retained production code.

Reproduce with `npm run bench:bulk-edit` on an otherwise idle machine. Use the
repository Bun.WebView skill and ephemeral storage. Separate correctness from
timing when investigating failures; retain the original fixture and thresholds.

## Historical measurements and additional profiling leads

Bulk editing, autosave and bundle gates are now covered by the passing final
samples in the 2026-10-07 report. Their older results below remain historical.
Formula fanout, broader retained-memory attribution and the other unmeasured
workbook shapes remain profiling leads rather than new acceptance thresholds.

- **XLSX hidden-row recovery (1064–1065):** when a hidden row inside an active filter
  passes the recalculated criteria, import restores manual hiding and performs
  another private import to recalculate visibility-sensitive formulas. Recovery
  repeats because restored visibility can change another filter's formula.
  Each additional import restores at least one previously unrestored decoded
  hidden row, bounding imports by that row count plus one. The extra preparation
  cost for affected large workbooks is unmeasured, particularly dependency chains
  across filters. Each import preserves calculation limits and uses the same
  evaluation inputs; no timing target changed.

- **Formula metadata capture (1062):** file-format setup now eagerly captures
  trusted formula definitions to prevent later host mutation from changing I/O.
  Captured registries can be reused by validation/load with per-runtime numeric
  services. Startup/capture cost remains unmeasured. The production runtime chunk
  is 1,458.61 kB (389.67 kB gzip); existing size warnings and targets are unchanged.

- **Error-feedback build (1060):** the production build emits a 1,458.47 kB
  runtime chunk (389.61 kB gzip), retaining the existing chunk-size warning.
  The change adds localized command-failure feedback; no size threshold or
  optimization was changed. Log: `.tmp/product1060-build-verified.log`.

- **Uniform-name export proof (1057):** export checks each caller worksheet's
  binding program and resolves one formula per worksheet, without enumerating
  cells. Cost for large numbers of sheets, names and captured conversion steps
  remains unmeasured. Review later; calculation limits and targets are unchanged.

- **Caller-specific name resolution (1056):** each `definedNameFormula` read
  builds a budgeted binding reader for one exact name. Repeated queries over
  many caller cells have not been measured. Preserve the existing calculation
  limits and live-reference semantics when reviewing future export costs; no
  optimization or budget adjustment is included in this correctness step.

- **Production bundle size (1055):** the fresh correctness browser build still
  emits a 1,457.95 kB main runtime chunk (389.51 kB gzip) and Vite's >500 kB
  chunk warning. All 194 compiled browser cases pass. This validates behavior,
  not startup latency or memory performance; defer bundle work and retain the
  existing size targets. Log: `.tmp/product1055-browser-release.log`.

- **Slicer busy metadata and coordination (increment 971):** affected-source
  status currently enumerates objects across worksheets; its cost in large
  workbooks is unmeasured. Selections sharing a source also serialize even when
  they target different reports, while independent sources remain concurrent.
  Review enumeration cost and opportunities for narrower safe ordering later,
  preserving both filters, atomic refresh, cancellation and stale-owner guards.

- **Automatic Pivot preemption:** the current atomic source-write model preserves
  both source and field edits in either completion order, including coherent
  intermediate publications and cancellation (increment 967). It does not promise
  the legacy worker's synchronous cancellation when a field command arrives.
  Whether earlier preemption would reduce wasted computation or edit latency is
  unmeasured and deferred. Do not weaken atomic publication or stale-owner guards
  to optimize it. Evidence: workbook-pivot-priority-retirement.json.
- **Autosave:** last recorded original-scale result in increment 569 was 2,297 ms
  edit-to-complete-save and 82 ms maximum gap, versus 1,500 ms / 75 ms targets.
  This is stale after subsequent persistence and runtime changes; rerun
  `npm run bench:persistence` before choosing a fix.
- **Formula recalculation:** increment 591 still recorded approximately 533 ms
  for 10,000-formula fanout and 252 ms for a chain, versus legacy observations
  around 22 ms / 12 ms. These are environment-specific observations, not a new
  acceptance threshold. Rerun `npm run bench:formula:large -- --run` with Node 24
  and the existing correctness guards before comparison.
- **Retained memory:** distinct-formula churn has produced variable residuals.
  Increment 602 includes a 16.47 MiB / 162,196-object sample; other equivalent
  runs were substantially smaller. Heap conversion omitted root paths for many
  nodes, so it does not establish an ownership leak or explain retention.
  See `packages/workbook-runtime/benchmarks/README.md` and the
  `retained-memory-2026-09-22.json`, `retained-heap-paths-2026-09-22.json` and
  `retained-heap-islands-2026-09-22.json` artifacts in that directory. Attribution
  and broader populations remain open. Any demonstrated live ownership leak is
  still a correctness issue and should be fixed during cleanup.
- **Bundle size:** increment 949 measures 4,299,821 raw JavaScript /
  1,109,936 gzip against the unchanged 1,107,950 gzip ceiling: 1,986 bytes over,
  45 gzip bytes above increment 940 after intervening correctness fixes.
  Other limits pass; raw JavaScript has 179 bytes of remaining headroom.
  Evidence: `.tmp/pivot949-bundle.log`. Optimization
  remains deferred and budgets unchanged.
  Checkpoint history: increment 928 measures 4,297,888 raw JavaScript /
  1,109,346 gzip against the unchanged 1,107,950 gzip ceiling: 1,396 bytes over,
  34 gzip bytes above checkpoint 892 after intervening correctness changes.
  Other bundle limits pass. Evidence: `.tmp/pivot928-bundle.log`. Optimization
  remains deferred and budgets unchanged.
  Checkpoint history: checkpoint 892 remeasures 4,297,821 raw JavaScript /
  1,109,312 gzip against the unchanged 1,107,950 gzip ceiling: 1,362 bytes over.
  Other bundle limits pass. Evidence: `.tmp/bundle892.log`. This is unchanged
  from checkpoint 869; optimization remains deferred and budgets unchanged.
  Checkpoint history: checkpoint 869 measures 4,297,821 raw JavaScript /
  1,109,312 gzip against the unchanged 1,107,950 gzip ceiling: 1,362 bytes over.
  Other bundle limits pass. Evidence: `.tmp/bundle869.log`. This is 166 gzip bytes
  above checkpoint 853 after clipboard correctness changes. Optimization remains
  deferred; budgets are unchanged. Previous checkpoint measurements follow.
  Checkpoint history: checkpoint 853 measures 4,296,930 raw JavaScript /
  1,109,146 gzip against the unchanged 1,107,950 gzip ceiling: 1,196 bytes over.
  Other bundle limits pass. Evidence: `.tmp/bundle853.log`. This is 406 gzip bytes
  above checkpoint 841 after the correctness fixes and atomic chart command.
  Optimization remains deferred; the budget is unchanged.
  Previous checkpoint measurements follow for historical comparison.
  Checkpoint history: checkpoint 841 measures 4,295,201 raw JavaScript /
  1,108,740 gzip against the unchanged 1,107,950 gzip ceiling: 790 bytes over.
  `npm run check:bundle-size` exits 1; all other size limits pass. Evidence:
  `.tmp/bundle841.log` (unchanged from checkpoint 829 and increment 824). Checkpoint 818 measured 4,295,222 raw / 1,108,748 gzip
  (unchanged from increment 816). Increment 815 measured 4,294,978 raw / 1,108,693 gzip.
  Increment 814 measured 4,294,905 raw / 1,108,687 gzip.
  Increment 811 measured 4,294,595 raw / 1,108,570 gzip.
  Increment 810 measured 4,294,530 raw / 1,108,557 gzip.
  Increment 794 measured 4,294,304 raw / 1,108,524 gzip.
  Increment 792 measured 4,293,986 raw / 1,108,447 gzip.
  Checkpoint 791 measured 4,293,961 raw / 1,108,445 gzip
  (same sizes as increments 786 and 790). Increment 785 measured 4,293,990 raw / 1,108,454 gzip.
  Increment 784 measured 4,293,951 raw / 1,108,443 gzip.
  Checkpoint 775 measured 4,293,823 raw / 1,108,411 gzip.
  Checkpoint 758 measured 4,293,077 raw / 1,108,153 gzip.
  Checkpoint 744 measured 4,293,390 raw / 1,108,262 gzip.
  Run `npm run check:bundle-size` after production changes. Cleanup may recover
  space; this document does not authorize increasing the budget.

## Evidence needed for the later review

Collect fresh retained-source results after legacy retirement. Record source
revision/worktree identity, runtime versions, workload dimensions, correctness
checks and multiple sequential samples. Do not run timing benchmarks alongside
builds or test suites. Treat any algorithm proposal as provisional until its
compiled application behavior supports it; isolated speedups alone were not
sufficient in the rejected experiments.

## Current canvas paint scheduling

Increment 629 retires the legacy runtime-owned paint-queue test after checking
current host lifecycle behavior. WorkbookGridCanvas paints in React layout effects;
it has no corresponding legacy scheduleRepaint queue or cancellation handle.
Current DOM tests verify painting replacement frames, size/pixel-ratio changes,
StrictMode remounts, workbook rebinding and no paints from detached or unmounted
sessions. These correctness checks do not prove equivalent coalescing under rapid
updates. Review paint frequency and interaction latency with the existing product
fixtures after cleanup; do not restore the obsolete runtime merely to retain its
private callback-count assertions. No new timing measurement is claimed here.

Increment 631 also retires two tests of the old interaction refresh scheduler:
arrow-key invalidations and repeated cell-pointer invalidations were coalesced
into one scheduled callback while holding the old renderer model until that
callback ran. Their original bodies remain identified in the renderer baseline
(and the local pre-removal source backup). The current React/session path does not
expose that scheduler contract. Functional key repetition, pointer selection and
cancellation remain covered; equivalent frame counts and intermediate-model
retention are unproven and deferred. Include held-arrow navigation and rapid
pointer movement when measuring paints and publication frequency after cleanup.

Increment 634 retires the old runtime's automatic-row-measurement callback-count
test: one initial measurement, none on an unchanged document invalidation, and one
on a new document revision. Current row-height and font-refresh tests validate
measured geometry, edits, history, cancellation and unmount behavior. Equivalent
cache counts are not claimed; measure redundant text measurement alongside paint
frequency after cleanup. The old scrollbar hide timer is a presentation difference,
not a performance benchmark: current canvas scrollbar thumbs remain visible.


### Orphan runtime scheduler helpers (increment 635)

The removed publication/repaint helper suites tested request coalescing, manual
flush timing and private queue cancellation counts. Current semantic publications
and actual-host teardown retain correctness coverage; compare paint/publication
frequency under representative workloads during the later performance review.
The retired sheet-overlay flush emitted a deferred duplicate notification; that
old implementation detail is not a performance target or correctness requirement.
No timings or optimization changes were made during this cleanup.


### Legacy row-measurement scan counts (increment 638)

The removed measurement helper tested one read for a distant multiline cell and
no reads for 10,000 ordinary single-line or blank formatted cells. Current tests
preserve exact height/no-height outcomes, atomic history and automatic provenance
restoration. Compare candidate scanning/read counts separately in the later
performance review; no timing gate or optimization was introduced here.


### Retired session/cell-source adapter cache contracts (increment 641)

The removed adapter tests asserted shared border/table objects across selection,
one cell-read batch per frame, reuse of document cell sources until revision
changes, and one pagination read across selection/mode changes. Current tests
retain correct content, captured ownership, geometry and actual command results.
Compare allocation/read counts and pagination reuse in the later performance
review; private legacy cache identity and serialized render-key shapes are not
required product APIs. No performance tuning or timing gates were added.


### Single-cell read allocation (increment 707)

Legacy getStableEffectiveCellData/getStableCellMergeState accepted a previous
object and reused its identity for unchanged content. Current single-cell
getWorkbookCellReadModel returns immutable, equal contents for a captured snapshot
but allocates a new read-model object per call; batch reads have a separate bounded
cache. The migrated correctness tests verify frozen content, snapshot isolation
and updated merge/cell results. Measure single-cell allocation and render selector
impact during the later performance review; no cache tuning or identity requirement
was added to the current API.


### Cross-selection read reuse and paste history storage (increment 709)

Retired legacy integration fixtures asserted zero getCellData/getMergeInfo/
getPivotGeneratedCell calls after a selection-only change, plus lazy `after` data
on a `cellRange` paste-history entry. Current tests retain cell contents, correct
selection flags, captured batch stability, per-sheet expansion, one undo entry and
exact document undo/redo. Compare cross-selection read work and paste-history
allocation in the deferred review; private legacy engine counters and history
representation are not required current APIs. No performance tuning was attempted.

### Contiguous clipboard selection tiling (increment 855)

Ordinary copy now repeats into an exact multiple-sized rectangular selection.
Session prepares one atomic workbook batch containing a range paste per tile;
formula translation and full copy metadata use the existing range-paste planner.
This prioritizes correctness and retains the existing clipboard field limit.
Large repeated single-cell pastes may incur substantial batch preparation and
history allocation. Measure those costs in the later performance review before
considering a dedicated tiled-paste planner. No timing claim or budget change is
made here; cuts and inserted cells retain single-destination behavior.

## XLSX percent-format classification (increment 983)

Correctness review replaced a percent-character regular expression with the
shared format compiler/active-section selector. Import now correctly handles
quoted/escaped percent signs and inactive sections. Repeated numeric cells with
the same format may repeat compilation in this bridge path. The import cost is
unmeasured; review reuse/caching only in the deferred performance phase, preserving
the ten semantic regression cases. No timing or bundle target was relaxed.

### XLSX settings-loss comparison — increment 993

Export now creates and disposes an empty default runtime to obtain authoritative
settings defaults for loss reporting. The incremental cost is unmeasured. Review
whether a public immutable defaults read API is warranted during the later
performance phase; no timing target or optimization experiment was added here.

### XLSX qualified-name rewriting — increment 994

Export of a workbook with an explicit name now tokenizes formula-bearing owners
and may add auxiliary global names for qualified references. Nested name aliases
are processed until all added definitions have been visited. Cost is unmeasured;
review formula traversal and alias processing in the later performance phase.
No existing benchmark target was changed.

### Auxiliary-name reservation scan — increment 995

Global-reference and multi-area hyperlink export now conservatively scan document
string values for already-used auxiliary-name spellings before allocating names.
The cost, including potentially large literal/image metadata strings and repeated
scans when both features are present, is unmeasured. Review traversal reuse and
scope during the deferred performance pass; correctness coverage must retain
unresolved and literal-reference collision protection.

### Validation concurrency observation — increment 996

The default-concurrency workspace run reported runtime failures in 16 files while
host load rose sharply; it was deliberately interrupted after process verification.
All 54 tests in those files passed with one worker, then all remaining workspace
suites passed with two workers (app=1), without changed assertions/timeouts. This
is evidence of a concurrency-sensitive validation environment, not a measured
product regression or a clean default npm test pass. Preserve both logs and review
runner/host capacity separately; no runtime optimization or benchmark relaxation
was performed. The complete record is workbook-validation-996.json.

## Scatter category retention (correctness 999)

Preserving independent Scatter labels adds a pass over the existing category
label map and retained position entries. It uses the existing materialization
budget; no threshold changes or optimization experiment was made. The incremental
cost is unmeasured and should be included in later large-chart profiling.

## Runtime oracle cleanup (1006)

Replacing live old-engine test oracles with captured reference data is dependency
cleanup. No product performance measurements were made, and no speed or bundle
size improvement is claimed. Review the retained gaps above after product
correctness and legacy retirement are complete; budgets remain unchanged.

## Relocated Pivot export source (correctness 1011)

XLSX export compares a retained range source's field IDs and dimensions with its
current authored source before updating its refresh location. Retained records
are unchanged. This adds a field-ID comparison per exported range-backed Pivot;
its cost is unmeasured and should be included in later many-Pivot profiling. No
budgets or performance targets changed.


## Retired legacy Pivot benchmark command — cleanup 1031

The root `bench:pivot` command targeted the retired @msheet/workbook implementation
and was removed with that package. Its original benchmark source, package script,
and any retained results are preserved byte-for-byte in
`workbook-package-retirement-1031.json`; the original root script is in
`workbook-retirement-tooling-1031.json`. This is removal of an obsolete execution
target, not a measured performance improvement or a relaxed budget. During the
later performance review, compare the archived fixture with current runtime
`benchmarks/table-pivot-chart.ts` and retain the original workload/targets when
porting a meaningful comparison. No optimization or benchmark rerun was performed.

## Pivot source schema reconciliation — correctness work in progress

The draft XLSX export fix for inserted/deleted source columns maps retained cache
records onto current field identities. Its additional traversal and allocation
cost is unmeasured. Include large caches and multiple reports sharing a cache in
the later performance review; do not optimize this path before the strict import,
reload and refresh regression passes. The current blank-header import failure
is a correctness blocker, independent of speed. Preserve authored cells and
manual refresh semantics when completing the fix. Existing limits and benchmark
targets remain unchanged.

Follow-up 1035 retains decoded Pivot cache records instead of discarding them
after validation. This adds storage proportional to cached row/field counts;
shared-item references remain shared in the immutable format model. Peak import
memory and many-cache workloads are unmeasured and belong in the later review.
The existing parser limits are unchanged.

Follow-up 1036 calculates imported source captures under the runtime import
budget, then verifies the resulting calculations through the existing strict
retained-result decoder. This deliberately retains repeated calculation and
validation work. Its cost is unmeasured; review reuse later without weakening
source validation, ownership checks, budget accounting or strict native reload.

Follow-up 1037 maps retained XLSX records into temporary typed cells to reuse
source field classification, then passes captured inputs to runtime validation.
The additional record copies and field scans are unmeasured. Include cache size,
shared-cache report count and date-format classification in later import profiling.
No timing or resource threshold changed.

### Table conversion formula bindings — in progress 1040

Historical conversion transforms retain the departing table's column schema and
resolve structured references when a bound formula is replayed. This adds schema
storage and replay work under the existing budgets. Measure large converted
tables with many conditional-format, validation and name bindings in the later
review. No performance optimization or threshold change is part of this work.

### Table conversion orchestration — in progress 1041

Conversion materializes implicit table presentation, scans formula-bearing
owners, resolves chart vectors and rebuilds the candidate calculation before
atomic publication. Large-table conversion latency and allocation are unmeasured.
Review these costs later while retaining exact history, resource limits and
dependent-owner preservation; no benchmark targets were changed.

Follow-up 1042 captures affected unbound rules and names before conversion.
Named formulas retain rectangular coverage per caller worksheet, and affected
rules retain their original formula slots. Schema/rule scan and retained-program
costs are unmeasured; profile them later without collapsing distinct caller
contexts or changing resource limits.

Follow-up 1043 resolves source category metadata during table conversion even
when chart value ranges are explicit. That can add a table-source matrix read;
the cost is unmeasured and is deferred to the later conversion profiling pass.
Ordinary series-definition reads retain their previous behavior. No limits or
benchmark targets changed.

Follow-up 1044 checks physical header values and column contiguity when exporting
an explicit Pivot region as a refreshable XLSX range. The bridge scans each
source schema; repeated regions may repeat that work. Cost is unmeasured and
optimization is deferred. Explicit chart categories no longer use an inferred
source length as a truncation bound; correctness requires preserving the authored
vector. No resource limits, benchmark targets or budgets changed.

### Compiled acceptance build — increment 1047

The 1053 cleanup build still reports a large-chunk warning, including
`msheet-runtime` at 1,457.95 kB (389.51 kB gzip). Removing the unused preference
models is source cleanup; no runtime-speed or bundle-size improvement is claimed.
Log: `.tmp/product1053-app-build.log`. Optimization remains deferred.

The fresh production build still emits Vite's large-chunk warning. Reported
artifacts include `msheet-runtime` at 1,456.05 kB (389.03 kB gzip) and
`mount-workbook-workspace` at 1,005.05 kB (232.38 kB gzip). These are build-reported
artifact sizes, not a startup/network timing measurement. Source:
`.tmp/product1047-browser-release.log`. All 194 compiled browser cases pass;
that proves exercised behavior, not acceptable large-workbook responsiveness.
Bundle splitting, startup cost and memory/throughput profiling remain deferred.
No size budget, timing threshold or calculation limit was changed.

Follow-up 1048 compares each converted source-series label with its header-cell
label before choosing a live reference or materialized generated name. The extra
label reads are bounded by the existing calculation budget; their cost is
unmeasured. Include repeated/reordered chart-source columns in the later conversion
profile. No performance targets or resource limits changed.

### Caller-specific XLSX rule expansion — increment 1049

Follow-up 1052 adds one auxiliary defined name per exported historical named-list
instance. Output and name-catalog processing grow with covered cells; costs are
unmeasured and deferred. The existing expansion bound and calculation budgets
remain unchanged. Any future sharing must preserve worksheet/name scope and
avoid capturing unresolved names.

Follow-up 1051 extends the same bounded expansion to cell-value, text and date
formula operands, including two-operand comparisons. Additional export size and
formula-walk work remain unmeasured; review them with the existing rule-expansion
costs. The 65,534-cell bound and calculation budgets are unchanged.

Independent historical formula rules now expand to explicit cell-level XLSX
rules. Work and output size grow with covered cells, formula slots and referenced
tables. Runtime queries retain calculation-budget accounting; the host imposes a
65,534-cell per-rule expansion bound and the format writer retains its record
limits. Excess expansion fails rather than changing the conditions silently.
Future optimization may group equivalent translated expressions only if rule
anchors, ordering and aggregate-dependent semantics remain exact. No optimization
or benchmark-budget relaxation is included. The exporter also disposes its
temporary runtime on success/failure as an ownership correction.
