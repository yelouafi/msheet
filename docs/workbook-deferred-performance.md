# Deferred performance review

The user deferred performance optimization on 2026-09-23 to prioritize product
correctness and legacy cleanup. These are follow-up measurements, not blockers
for that phase. Do not relax or silently replace the benchmark targets. Resource
limits, atomicity, cancellation, ownership and save integrity remain correctness
requirements.

## Current priority

The user reaffirmed this ordering on 2026-09-27: finish product correctness and
legacy cleanup first, then review performance gaps together. Continue recording
newly discovered performance gaps here; do not start optimization experiments or
make timing targets completion gates for the current correctness phase. Existing
benchmark targets remain available for the later review.

## Compiled bulk editing

Latest retained-source run: `.tmp/bulk-after-608.log`, original VLRP fixture with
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

## Other outstanding measurements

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
- **Bundle size:** checkpoint 869 measures 4,297,821 raw JavaScript /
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
