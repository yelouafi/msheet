# Formula recalculation performance, 2026-10-08

The investigation's leads produce consistent improvements without changing replay
metadata or timing budgets. Across three fresh Bun control processes, the median
of process medians improves fanout by **34.2%** and the
unchanged-result chain by **39.9%**. These controls are
headless transactions; they do not measure browser painting or autosave.

The unchanged original Vitest benchmark reports final fanout means of
377.40, 337.82, 347.32 ms, and chain means of 131.18, 131.76, 133.33 ms.
Fanout still has outliers up to 973.22 ms. No new formula threshold has been
invented, and the historical legacy 22/12 ms observations are not equivalent
acceptance targets. The original bulk-edit, autosave and bundle gates remain intact.

## Source and investigation

Baseline: `rust` commit `994080c7d8e923d6fda5c386b0cf4132a45ea3b7`.
The uploaded `msheet-formula-investigation-994080c7.zip` source manifest matched
before editing. Its prose and experiments were reviewed as evidence; its fixture-only
AST-copy bypass was not applied universally. The original six October 7 groups
remain in place.

Measured candidate: commit `2fe8a56f1044e94e21347b28c41d0a2c18f4a9cc`. Changed TypeScript source/test/benchmark
fingerprint: `29fb989675cad8ebcca49237451c020a3fa0bc7d3f50f0c2e92bb571ea225fb5`. Individual file hashes, all 840 primary
matrix samples, original benchmark aggregates and private phase/GC samples are in
[the evidence JSON](workbook-formula-performance-2026-10-08.json).

Environment: macOS arm64, Node 24.13.1, Bun 1.3.12, Vitest 4.1.3. Archive Linux/Node
measurements and the historical legacy API are separate observations.

## Retained changes

- Compilation classifies ASTs containing only literals, bare cell references,
  unary/postfix operations and binary operators. Their owned ASTs stay inside the
  evaluator. Calls, names, ranges, structured/dynamic references and arrays retain
  copying; a function nested inside arithmetic also excludes the complete AST.
  Extension functions still receive mutable detached arguments on every execution.
- Read collectors keep a first observation inline, promote repeated categories to
  deduplication maps only as needed, compare dependency fields directly, reuse
  matching owned arrays/records, and share empty arrays. A matching single-read
  trace needs none of the former seven Maps, seven finalization arrays or recursive
  `Object.keys` comparisons. Runtime reads remain authoritative for all seven
  dependency categories; static references do not replace dynamic observations.
- Ordinary commands collect replay writes by row/column using their one captured
  evaluation input and share identical immutable single-column stamp stores across
  rows. Every evaluated formula still receives the exact current timestamp and
  random seed, even when its program, value and reads are unchanged. Native replay
  keeps the ordinary per-cell editor for distinct retained inputs. No timestamp
  export policy changed and no deterministic-formula records were omitted.
- Point ordering reuses existing location keys and builds no range-search arrays.
  Area references lazily build row/column indexes, search the narrower axis and
  retain row/column dependency order. This also fixes the investigation's separate
  disjoint-column candidate scan. Spill aliases, explicit-stack traversal, logical
  edge charges, cancellation checkpoints and safe-integer coordinates are preserved.
- Scalar arithmetic, concatenation and comparisons call the existing scalar
  operation directly. Array/reference lifting, coercion, numeric services, operand
  evaluation order and resource accounting retain their existing behavior.
- Owned record capture avoids traversal maps when every child is already owned or
  scalar. Fresh nested graphs retain alias/cycle validation. Private array copies
  use a temporary null prototype during assembly, then restore the ordinary array
  prototype before freezing. New radix branches whose leaves occupy distinct slots
  assemble directly, avoiding one singleton Map per leaf; collisions retain the
  existing general path.
- Incremental array builders seal each appended index. Finish locks length and
  prevents extensions, publishing the same frozen, owned ordinary array without
  rescanning all indexes. The isolated 107,384-entry construction probe retains all
  15 samples per construction mode in the JSON: ordinary final freezing costs roughly 25 ms; incremental
  sealing removes that synchronous finishing scan. Owning-layer tests verify
  frozen descriptors, ownership, rejected writes/deletion/extension and closure.

## Controlled full-transaction measurements

The new [matrix](../packages/workbook-runtime/benchmarks/formula-recalc-matrix.ts)
complements the original large benchmark, which is unchanged. It runs one workbook
at a time with five warmups and twenty measured edits, in three fresh processes
per source. Baseline/candidate order was reversed in the middle pair; no builds,
other suites or forced GC ran alongside the series. Outputs were flushed after
measurement. Values, exact stamps, trace identities, reverse-index identity and
changed-result counts are checked outside each timer. Guards can affect subsequent
heap pressure, identically for both sources.

| Workload (formulas) | Baseline process medians (ms) | Candidate process medians (ms) | Median reduction |
| --- | ---: | ---: | ---: |
| fanout (10,000) | 272.2–335.0 | 188.1–199.3 | 34.2% |
| chain-equivalent (10,000) | 119.6–125.7 | 70.4–74.1 | 39.9% |
| chain-source (10,000) | 277.0–291.2 | 180.0–181.9 | 37.2% |
| chain-changing (10,000) | 155.5–160.0 | 105.6–107.3 | 31.6% |
| branch-same (10,000) | 302.9–341.9 | 229.2–244.6 | 27.7% |
| branch-switch (10,000) | 768.6–809.4 | 642.3–656.4 | 19.0% |
| range-disjoint (1,000) | 31.2–35.5 | 19.2–24.5 | 32.0% |

The equivalent chain edits the 5,001-formula suffix while retaining its calculated
root. The source-chain control changes all 10,000 results; the changing-midpoint
control changes the same suffix. Branch controls invoke `IF(A1,B_i,C_i)` with equal
B/C values. Same-branch edits retain every trace and the reverse index; branch
switches replace all 10,000 traces and the index while all formula values stay equal.
Every formula evaluated in those controls receives the new exact replay input;
unrelated formulas retain their old input. Disjoint ranges are in an unevaluated
branch to isolate static ordering work from scanning 1,000 range values per formula.

The single fresh original Vitest baseline was fanout mean 459.77 ms (406.07–624.82)
and chain mean 244.97 ms (169.62–854.46). The baseline chain mean includes a large
outlier. The final original benchmark ran three fresh times and retained all
outliers. Its two live fixtures, runner and heap pressure differ from the Bun
matrix, so neither series substitutes for the other or establishes browser latency.

## Private CPU, phase and GC diagnostics

The archive's private preparation probe was adapted to capture CPU profiles and
GC observations after fixture setup. Three warmups and twenty measured iterations
were used per source/shape. Profiling overhead and out-of-timer guards make these
diagnostic figures separate from primary transaction claims. Phase medians are
not additive whole-operation medians.

| Shape | Phase | Baseline median (ms) | Candidate median (ms) |
| --- | --- | ---: | ---: |
| fanout | dirtySelectionAndProgramEdits | 24.36 | 23.62 |
| fanout | cleanProjection | 27.73 | 26.53 |
| fanout | formulaOrder | 35.61 | 30.26 |
| fanout | evaluationAndWrites | 140.80 | 81.48 |
| fanout | resultTreeFinalization | 60.58 | 56.54 |
| fanout | traceAndMetadataSettlement | 63.54 | 39.56 |
| fanout | evaluationProvenanceTree | 56.12 | 37.74 |
| chain | dirtySelectionAndProgramEdits | 16.97 | 16.78 |
| chain | cleanProjection | 13.92 | 12.83 |
| chain | formulaOrder | 16.01 | 14.06 |
| chain | evaluationAndWrites | 64.70 | 35.85 |
| chain | resultTreeFinalization | 0.02 | 0.02 |
| chain | traceAndMetadataSettlement | 29.69 | 18.75 |
| chain | evaluationProvenanceTree | 33.46 | 22.81 |

Fanout's private median fell from 408.40 to 297.35 ms; chain from 176.55 to
123.05 ms. Budget counters matched on every paired sample: fanout 10,000 formula
and 30,000 expression evaluations, 10,000 cell reads and zero ordering edges;
chain 5,001 formulas, 15,003 expression evaluations, 5,001 reads and 5,000 edges.
Dependency roots and reverse-index roots stayed identical; the chain's result
root stayed identical. Every replay-stamp identity guard passed.

CPU profiles include authored editing and guards outside calculation. They show
AST copying among baseline costs and reduced owned-data sealing work in the
candidate. Owned-data capture, persistent tree updates, cell lookup, cleanup and
ordering remain material costs. Raw profiles are retained under `.tmp/formula-cpu-*`;
top self-time summaries and phase/GC observations are in the evidence JSON.

GC events overlap the slowest private samples: the candidate fanout's 679.04 ms
sample includes 83.69 ms of reported GC events; the 417.71 ms chain sample includes
13.22 ms. Reported GC duration does not account for the whole slowdown. These are
private profiled samples, not evidence assigning the original Vitest 973.22 ms
outlier to GC. No CPU/GC trace was captured around that specific public outlier.

## Correctness and compiled acceptance

The complete owning-layer suites pass: core 28 files / 132 cases, runtime 826 / 3,947, evaluator
19 / 226, session 415 / 1,841, native format 26 / 77, renderer 89 / 398 and app 154 / 1,006. New regressions cover AST
eligibility/mutable extension arguments, scalar/reference dispatch and resource
charges, trace deduplication/ownership, exact partial replay stamps/native reload/
history, cancellable stamp publication, disjoint ranges, spill aliases and large
coordinates. Existing dynamic reads, names, input reads, spills, cycles, numeric
backends, environment replacement, cancellation and budget suites remain passing.
The archive differential against the production evaluator passes 7,056 combinations
and 16 owned-AST cases; core error/numeric modules were shared to preserve class
identity across the copied baseline and production modules.

Full repository build and checks pass, including unchanged reviewed parity evidence
871/871. Compiled release: 198 passing cases across 12 files; 0 failures.
The first app-suite run overlapped the repository build and runtime suite and
failed one PivotTable UI wait (1,005 passing cases). The same file passed all
32 cases in isolation, and the complete app suite was rerun separately without
changing source, assertions or waits. Both attempts are retained in the evidence.
Formula pack suites pass 2,104 cases across 18 packages.

| Check | Three final samples (ms) | Existing target |
| --- | --- | --- |
| Paste | 864, 927, 939 | <1000 |
| Clear | 350, 344, 337 | <500 |
| Undo clear | 178, 244, 191 | <500 |
| Redo clear | 49, 50, 49 | <500 |
| Paste main-thread gap | 123, 121, 124 | <200 |
| Interaction latency | 93.28, 82.9, 85.16 | <200 |
| Interaction handler | 2, 2, 2 | <16 |
| Interaction paint | 81, 69, 73 | <100 |
| Autosave | 681, 620, 651 | <1500 |
| Autosave main-thread gap | 63, 63, 64 | <75 |

Intermediate candidates failed timing gates: paste 1,046, 1,018 and 1,004 ms,
plus autosave main-thread gaps of 81, 92 and 120 ms. Those failures are retained in
the JSON with their source stage; they are not discarded passing observations.
The 120 ms gap led to the incremental sealing change, and the paste misses led to
measuring and removing singleton Map allocation in new compact rows. All final
samples above come from the final source; budgets and fixtures are unchanged.

The final clear samples (337–350 ms) are higher than the October 7 report's
299–305 ms, while remaining below the original 500 ms gate. These are separate
browser runs; no paired browser baseline was captured to attribute that shift.

Each bulk sample retains the original 9,989-row / 13-field / 9,936,616-character
fixture and checks all values, clear coverage and history (129,877 assertions).
Each autosave sample checks strict native restoration and IndexedDB reopening.
Production budget measurements: largest JavaScript 1,469,639 bytes / 388,920 gzip;
total JavaScript 3,606,788 / 935,562 gzip; CSS 58,121 bytes. Every existing bundle
limit passes. Vite's existing large-chunk warning remains.

## Reproduction and remaining work

Run sequentially on an idle host:

```sh
npm run bench:formula:large -- --run
bun packages/workbook-runtime/benchmarks/formula-recalc-matrix.ts
npm run build
npm run check
bun test apps/msheet/tests/webview/bulk-edit-performance.test.ts
bun test apps/msheet/tests/webview/persistence-performance.test.ts
npm run check:bundle-size
npm run test:webview:release
```

The matrix supports `FORMULA_COUNT`, `FORMULA_WARMUPS` and `FORMULA_ITERATIONS`;
the reported run uses defaults. The private probe uses the uploaded archive loader
and instrumented calculation boundaries; the adapted harness is saved in
[`benchmarks/profiling`](../packages/workbook-runtime/benchmarks/profiling/README.md).
Raw profiles remain under `.tmp/formula-cpu-*` for local inspection.

Large public fanout outliers and broader allocation/retained-history attribution
remain open. The range fix searches the narrower sorted axis; it is not a general
2D spatial tree and can still inspect unrelated points when both axis intervals
are broad. Whole-order caching and shared evaluation contexts were not introduced.
Paste/autosave headroom and the historical legacy performance gap remain practical
limits, without any relaxed acceptance budget.
