# Performance baseline

Exploratory performance work closed on 2026-10-19 at the accepted `rust` baseline
(`e46088ce`; last runtime/app source change `28c4da7a`). Keep the current packed
calculated-cell storage, compiler, dependency index, scheduler and cache policy.
Remeasure a concrete regression before changing them. Budgets remain in their
owning tests and `scripts/check-build-budgets.mjs`; none was raised to pass a run.

This is the decision record. The detailed measurements, caveats and experiment
plans formerly in this file are available at `git show e46088ce:docs/performance.md`.
Archived candidate source remains at the commits and branches below. Ignored
`.tmp` captures are optional diagnostics, never the only source for a baseline
fixture, assertion or reproduction command.

## Accepted evidence

| Area | Accepted observation | Reproducible guard |
| --- | --- | --- |
| Compiled VLRP bulk edit | On accepted `rust`, five paste samples were 846-874 ms with 116-121 ms sampled main-thread gaps. Paste, clear, undo, redo, handler, interaction-latency and cell assertions passed. The separate frame observation still fails (below). | `npm run bench:bulk-edit` |
| Autosave and restore | The VLRP test enforces edit-to-save <1,500 ms and main-thread gap <75 ms, with native validation and IndexedDB restore. | `npm run bench:persistence` |
| Native capacity | The default-heap 1M typical and 1M all-formula cases strictly export, import, reopen and compare full documents within the 64 MiB compressed / 256 MiB JSON caps. They build their own fixtures in 20k-cell command batches. | `env -u NODE_OPTIONS npm --workspace @msheet/msheet-format run test:large` |
| Native and XLSX opening | The compiled WebKit probe generates fixtures from tracked source and checks middle/tail calculated values and grid navigation. It has no timing budget; large XLSX export can hit the existing XML token cap. | `npm --workspace @msheet/app run bench:open` |
| Bundle | The last unmodified production build measured 3,741,810 B raw JavaScript against the unchanged 3,742,000 B ceiling. This reading is build-specific, not a future size allowance. | `npm run build` then `npm run check:bundle-size` |

The accepted contiguous-range and direct-reference work at `ca93a70b` gave
complete browser-command medians of 70 -> 35 ms for active `IF`/`LEN` range
edits, 52 -> 17 ms for inactive range edits and 117 -> 55 ms for active full
recalculation; the scalar full control stayed 14 -> 14 ms. The direct-cursor
fanout gain originally missed its 15% target (55.5 -> 48 ms); the owner
accepted that one-off exception. The accepted reverse-index draft-bounds
change at `24879585` reduced the 3,000-formula branch-switch median
111 -> 67 ms in a paired browser comparison, with unchanged-trace, sparse-edit,
range-edit and full-recalc controls flat at the measured resolution. These
are separate historical comparisons, not additive gains or current latency
guarantees. Their correctness cases are retained in the owning package tests.

The tracked `formula-recalc-matrix.ts` and `profile-formula-matrix-webview.ts`
retain fanout, chain, equal-valued branch, switching-branch and disjoint-range
controls. They check calculated values, dependency traces, evaluation stamps
and root identity outside command timers. The WebView runner creates its own
ignored output directory from a fresh checkout; no captured `.tmp` bundle or
fixture is needed. To reproduce a small browser control:

```sh
FORMULA_COUNT=1000 FORMULA_WARMUPS=2 FORMULA_ITERATIONS=6 \
  PROBE_SHAPES=chain-equivalent,branch-switch,range-disjoint \
  bun packages/workbook-runtime/benchmarks/profiling/profile-formula-matrix-webview.ts
```

Run timing comparisons in fresh processes on an idle machine, separately
from builds and tests. Retain every sample and label the source revision,
engine, workload and measurement boundary. The matrix is a diagnostic,
not an acceptance budget. Its larger sequence and profiling switches remain
documented in the owning benchmark README.

## Archived decisions

| Candidate | Decision and evidence | Source |
| --- | --- | --- |
| Native checkpoint restoration | Rejected: 1M opening improved 41.220 -> 27.256 s (1.51x), short of the predeclared 2x benefit; browser acceptance was not completed. Production still recomputes. | `codex/native-restoration-experiment` |
| Retained dependency descriptor pages | Rejected: retained heap fell, but cold edits rose 37.08 -> 45.24 ms, sparse construction regressed and the bundle exceeded its ceiling. | Prior detailed record at `e46088ce` |
| Aggregate range-value cache | Rejected: overlap edits gained about 3-5 ms, nonreused ranges were flat/slower, and another invalidation path was not justified with only 43 B of bundle margin. | `bef25469` |
| Packed-scalar reader | Rejected: first-use commands did not improve repeatably and the candidate exceeded the bundle ceiling by 1,579 B. | `b40e2b68`, `codex/packed-scalar-reader` |
| Reference-backed calculated payloads | Rejected: dispersed numeric edits improved (81.09 -> 44.89 ms at 1M calculated cells), but retained heap rose and compiled VLRP paste took 1,632/1,712 ms versus packed 930/884 ms, missing the unchanged <1,000 ms limit twice. | `98891c23`, `codex/calculated-cell-representation` |
| Reusing unchanged packed slots | Rejected: dispersed edits improved, but the candidate missed the complete browser gate twice and exceeded the raw-JavaScript ceiling by 560 B. | `c066a1c0`, `codex/packed-block-unchanged-reuse` |
| Earlier ownership/allocation and range prototypes | Archived after mixed/churn range tails regressed or full-command gain was absent. The old WeakSet registry itself was removed at `4a809eb5`; its pauses do not describe current production. The SUM compiler spike missed its bundle/performance case. | Detailed record at `e46088ce`; tracked matrix controls |
| Packed coordinate identity comparison | Kept isolated: 1M recalc improved 23.018 -> 20.297 s, but an uncollected recalc endpoint rose 644.5 MB; no general retained-memory gain was established. | `86eb22b6`, `codex/packed-coordinate-keys` |

These outcomes close the exploratory phase. They are evidence against
promoting those candidates, not proposals for another compiler, cache, storage
or scheduler experiment. The detailed pre-consolidation record contains
the samples, limits and review caveats for each comparison.

## Unresolved WebKit selection observation

The strict compiled bulk-edit limit remains
`selectionObservedOnFrameMs < 100 ms`: from interaction dispatch until an
animation-frame callback observes the exact expected cell address in the name
box. The corrected test rejects an already-selected target and an intermediate
wrong label; its helper and focused tests are tracked beside the browser test.

Five earlier accepted-build runs measured 105 / 101 / 103 / 100 / 103 ms
using the original first-changed-label definition. They must not be relabeled
as corrected-metric samples. One compiled run of the corrected test observed
all expected keyboard and pointer targets, with 871 ms paste and 121 ms sampled
paste gap, but measured **118 ms** against the unchanged `<100 ms` limit.
That is a recorded failure, not a passing baseline.

Additional WebKit diagnostics saw expected selection publication and canvas
JavaScript completion before a 119 ms callback, but did not capture a usable
same-engine presentation trace. Canvas-call completion does not prove visible
pixels. A separate Chrome trace passed at 55.9 ms and placed presentation
after that callback; it does not explain WebKit. The WebKit delay remains
unattributed. Do not replace the failed metric with early canvas completion
or infer a rendering, GC or scheduler fix from these observations.

## Validation list sources

A write-validation pass resolves unbound fully absolute reference lists once
per rule and host sheet, and memoizes lists by source sheet and clipped area
against its settled candidate. Mixed/relative references and bound programs
still resolve at each written cell. Absolute classification uses parsed reference
endpoint flags, including whole-axis pins. Each unbound reference rule charges
its formula length in expression steps and one materialized eligibility entry;
an absolute result charges one additional memo entry per host sheet. Cache hits
add no formula evaluations. Tests pin two passes to two evaluations and reject
a third pass at that exact limit. The traversal clips worksheet-space references to the source sheet's
materialized grid before reserving cells. Named sources still resolve per written
coordinate: formula names and historical bindings may be relative to that cell.
For N writes sharing a named whole-column list on R materialized rows this costs
N × R source reads (within the shared calculation budget). Reproduce with a
100-row generated sheet, a named `=Sheet1!$C:$C` list and a multi-cell write to
its rule; compare an absolute =$C:$C reference source before considering a name cache.

Generated 10,000-cell absolute-list measurements (Node 24.13.1; three fresh
processes per version, three samples per process, median of process medians;
2026-11-17):

| Operation | HEAD (`4283e9a1`, direct range) | Reference list with absolute cache |
| --- | ---: | ---: |
| Values paste into the list rule | 110.50 ms | 110.73 ms (+0.2%) |
| Validation writes | 106.50 ms | 106.97 ms (+0.4%) |

Reproduce on a generated 10,000-row, 10-column runtime: H1 = `allowed`,
H2 = `second`, B1:B10000 = `allowed`, and A1:A10000 validated against
`=$H$1:$H$3` (HEAD uses its equivalent direct range). Each sample captures
B1:B10000 before timing, times a values-only paste to A1:A10000, then times a
10,000-cell write of `second` to that range. Check the last value and the single
rule after each sample. Bundle each version for Node with Bun and alternate
fresh HEAD/current processes. The earlier uncached S1 measurements were
198.61 / 194.37 ms against HEAD's 120.52 / 112.31 ms; the fresh comparison above
uses the same method and includes both sides again. No budget was changed.

## Print context lookup

Print context lookup enumerates all non-blank cells in printed rows × up to
256 physical columns per side of every column block before keeping its few
owners/blockers. `maxContextCells` counts only kept cells, not enumerated
candidates. A wide dense sheet with a narrow print area can therefore stall
preview generation despite a small context budget. Reproduce with generated
dense rows and a narrow central print area before choosing an optimization.

## Automatic row sizing with centre-across owners

Automatic row height and row auto-fit measure wrapped centre-across owners at
run width. B1d-perf retains those semantics and the 1/64 fractional yield charge
and 128-unit threshold. Session now caches a normalized merge interval tree by
captured sheet-view identity, with one node per merge (including tall merges).
Runtime `cellLayoutFacts` reads primitive fields from sparse stored layers,
sharing candidate value precedence and region-area limits with `cells`, without
materializing public cell records. Frozen field paths reuse packed-template
lookups; single-band field traversal without a visit observer uses a point
lookup, while observed traversal keeps its exact visit accounting.

Generated fixtures, Bun 1.3.12 on macOS arm64: three fresh processes per
fixture/mode/version, seven edits per process, no discarded warm-up edits. Every
shape uses the same `setTimeout(0)` yield host. Values below are the median of
the three seven-edit medians, **edit / sizing milliseconds**. HEAD is `c630cafa`.
Isolating the single-band field shortcut (all other code identical) reduced dense CAS sizing 320.13 → 295.71 ms (7.63%); retain it.

Auto-fit performs one row auto-fit over all 5,000 selected rows after each edit;
its sizing column times the resolver, and edit includes the edit and auto-fit.
Repeated matching dimensions correctly return `unchanged`.

| Fixture | HEAD left | HEAD centre-across | After left | After centre-across |
| --- | --- | --- | --- | --- |
| Sparse bold, 100 titles | 58.7 / 57.6 | 64.7 / 63.6 | 57.8 / 56.8 | 60.3 / 59.3 |
| Sparse + 300 away merges | 60.6 / 59.2 | 70.0 / 68.8 | 59.3 / 58.2 | 60.9 / 59.8 |
| Dense whole-row alignment | 212.2 / 199.0 | 413.7 / 399.3 | 202.9 / 190.4 | 290.4 / 278.0 |
| 100 title merges + 3,000 away | 58.3 / 57.1 | 76.2 / 75.0 | 56.6 / 55.2 | 61.1 / 59.7 |
| Sparse + 3,000 away merges | 67.3 / 65.7 | 88.8 / 87.2 | 63.0 / 61.6 | 66.7 / 65.2 |
| Dense + merge every tenth row | 256.6 / 244.4 | 628.6 / 614.5 | 244.2 / 231.8 | 363.9 / 351.0 |
| Dense, auto-fit all 5,000 rows | 182.7 / 175.4 | 446.8 / 438.3 | 176.3 / 169.0 | 329.9 / 322.1 |

Sparse fixtures have 6,400 × 26 authored bold cells and 100 wrapped titles at
64-row intervals, aligned across A:F. Dense fixtures have 5,000 × 8 cells with
whole-row alignment and wrapped owners in A. Away merges occupy K:L on rows
`20m+3` (300) or `2m+1` (3,000); title/dense merges occupy D:E on each title row
or every tenth dense row. All merges in this measurement are two columns wide.
The 3,000-merge fixtures are constructed in batches of 50, because one setup
batch exceeds the existing dependency-edge limit. No limits were changed.

**A8 results:** semantics tests pass. Dense centre-across sizing meets the
no-`cells()`-time and ≥100 ms improvement exits: it removes all `cells()` time
and falls 121.3 ms below HEAD (399.3 → 278.0 ms). Sparse merge variants are
within 10% of their left controls: +2.8%, +8.0% with title-row merges, and +5.9% with 3,000 away
merges. The 10% target remains unmet for dense sizing (+46.0%), dense sizing with
merges (+51.4%), and dense auto-fit (+90.6%). The dense-with-merges variant
therefore misses the merge-parity criterion. Left-control sizing changes are
−1.4%, −1.6%, −4.3%, −3.3%, −6.2%, −5.2%, and −3.7% in table order. The
3,000-away and dense-merge controls are 6.2% and 5.2% faster, respectively,
but miss the requested ±5% stability exit; the other five controls meet it.
A8 is therefore not fully met.

Yield counts are unchanged. Each entry is **count / milliseconds in yields**,
again the median of the three process medians:

| Fixture | HEAD left | HEAD centre-across | After left | After centre-across |
| --- | --- | --- | --- | --- |
| Sparse bold, 100 titles | 1 / 13.0 | 1 / 14.0 | 1 / 13.0 | 1 / 13.1 |
| Sparse + 300 away merges | 1 / 13.9 | 1 / 14.7 | 1 / 13.4 | 1 / 13.6 |
| Dense whole-row alignment | 42 / 52.5 | 46 / 82.8 | 42 / 52.4 | 46 / 72.5 |
| 100 title merges + 3,000 away | 1 / 14.1 | 1 / 14.3 | 1 / 13.6 | 1 / 14.1 |
| Sparse + 3,000 away merges | 1 / 15.0 | 1 / 15.2 | 1 / 13.5 | 1 / 13.6 |
| Dense + merge every tenth row | 42 / 52.3 | 46 / 79.5 | 42 / 51.7 | 46 / 77.0 |
| Dense, auto-fit all 5,000 rows | 41 / 51.1 | 45 / 74.6 | 41 / 50.2 | 45 / 67.1 |

The earlier B1d HEAD measurement had **control 42 yields / 49 ms** and
**centre-across 46 / 78 ms**: the incremental yield cost was about **28 ms**, not
all 78 ms. In this rerun, dense HEAD is 42 / 52.5 versus 46 / 82.8, and after is
42 / 52.4 versus 46 / 72.5. Yield policy and cancellation checks remain intact.

The dense profile confirms the materialization bottleneck moved: HEAD spent
129.7 ms in `cells()` (three-process median); after spends **0 ms**, with
43.4 ms in primitive layout-fact reads. Remaining timed work includes
28.9 ms in sparse owner discovery, 59.7 ms in individual cell/format reads, and
72.5 ms in yields. These are independent medians, so they need not sum to total
sizing time. A separate seven-edit CPU profile attributes 35.5% of HEAD samples
to `cells()` descendants; after has no `cells()` samples and 17.5% in
`readCellLayoutFacts`. Packed field readers/traversal remain visible; the
flat fact records still require freezing, and full record copy/freeze/ownership
work continues in owner discovery and text-model reads. Remaining work:

- Per-window conditional-format alignment-rule filtering and normalization in
  session `workbook-cell-read-model.ts` still repeats for each run window.
- Dense owner per-row call overhead remains about 43 ms; batching owner rows
  would undo sparse windowing.
- Four extra yields cost about 20 ms under the current yield policy.
- Dense auto-fit remains unprofiled and needs a separate slice.

No budget or capacity ceiling was relaxed.

Run-to-run sizing noise reached about 15% on sparse rows; retain that spread
when interpreting small differences.

## Rich cell text load

Measured 2026-12-18 on `rust` at RT-1b (`73a58755`), decoding 50,000 authored text
cells through `planAuthoredCellPages` (median of 7, Node, M-series laptop):

| Rich cells | Median |
| --- | --- |
| none | 36 ms |
| 1 in 1,000 | 50 ms |
| 1 in 256 (about one per page) | 96 ms |
| all | 602 ms |

One rich cell sends its whole page through full per-cell decoding instead of the
ordinary-template fast path, so sparse rich text costs about 2.7x per affected
page. Real files have few rich cells (the owner's benchmark workbook has 8), so
this is accepted. Decoding only the rich cells on the slow path is a possible
later slice; remeasure before choosing it.

## Reproduction and provenance

The commands above use tracked source to generate fixtures, builds and
results; `.tmp` is an output location. The capacity suite is expensive and
should run alone with the default Node heap. `npm run verify:change` and
`npm run check` protect ordinary changes; the owning tests protect spreadsheet
semantics. `docs/e2e-testing.md` documents the release browser suite.

Earlier raw evidence and the full pre-consolidation narrative are recoverable
from Git history. The older September/October reports and profile archives
were last in `06018fb6` (see `docs/HISTORY.md`). Rejected candidate source
is identified above; do not treat an ignored local `.tmp` path as a required
input or as a durable result record.
