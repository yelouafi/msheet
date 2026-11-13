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

A write-validation pass memoizes direct range lists per rule against its settled
candidate. The traversal clips worksheet-space references to the source sheet's
materialized grid before reserving cells. Named sources still resolve per written
coordinate: formula names and historical bindings may be relative to that cell.
For N writes sharing a named whole-column list on R materialized rows this costs
N × R source reads (within the shared calculation budget). Reproduce with a
100-row generated sheet, a named `=Sheet1!$C:$C` list and a multi-cell write to
its rule; compare a direct C:C source before considering a name cache.

## Print context lookup

Print context lookup enumerates all non-blank cells in printed rows × up to
256 physical columns per side of every column block before keeping its few
owners/blockers. `maxContextCells` counts only kept cells, not enumerated
candidates. A wide dense sheet with a narrow print area can therefore stall
preview generation despite a small context budget. Reproduce with generated
dense rows and a narrow central print area before choosing an optimization.

## Automatic row sizing with centre-across owners

Automatic row height and row auto-fit measure a wrapped centre-across owner at
its run width, so every authored command reads run facts for each such owner.
Generated-fixture Bun measurements (median of seven edits; edit / sizing ms):

| Fixture | Left-aligned control | Centre-across |
| --- | --- | --- |
| 6,400 × 26, all cells bold, 100 wrapped titles spanning six columns | 44.6 / 43.5 | 43.9 / 43.2 |
| Same, with 300 merges away from the titles | 46.0 / 45.1 | 53.0 / 52.2 |
| Dense 5,000 × 8, whole-row centre-across, wrapped owners in column A | 203.2 / 191.5 | 407.9 / 393.3 |

Run reads visit only owner rows in column windows that start at eight and grow
on demand, and charge one yield work unit per 64 cells read. Remaining costs:
in the dense case, public runtime cell reads (record materialization, copying
and freezing; about 133 ms) and scheduled yields (about 78 ms); in the merge
case, `findIntersectingMerges` normalizes every merge on each window read
(+10% to +20% across reruns). Candidate fixes: a sparse
runtime cell traversal (also useful to other dense readers) and a merge list
built once per reader. Remeasure before choosing.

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
