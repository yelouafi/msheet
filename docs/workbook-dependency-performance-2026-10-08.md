# Changed-dependency performance, 2026-10-08

Batching reverse-index edits reduces the branch-switch control from **623.3 to
407.5 ms (34.6%)**, measured as the median of three fresh-process medians.
Same-branch edits remain approximately 234 ms. The other controls show small mixed
shifts; this pass makes no broader formula-speed claim. Original browser and
bundle gates pass without relaxed thresholds.

## Measured source and reproduction

Baseline: `2fe8a56f1044e94e21347b28c41d0a2c18f4a9cc`. Measured candidate: `782d9e567cd34d019b32e7db63c025b7593d3110`.
The candidate was measured before committing, with the exact source retained in
that commit. The source/test/benchmark/harness hash manifest is in
[the evidence JSON](workbook-dependency-performance-2026-10-08.json), fingerprint
`d25f0505d8d167e5c37c78a60525ae53428b55b617a2b8ec99168326455d2bb7`. The previous formula report now identifies its measured
candidate as `2fe8a56f`, without changing its recorded metrics.

The [committed phase/CPU harness](../packages/workbook-runtime/benchmarks/profiling/README.md)
contains the adapted isolated calculation probe, a full `WorkbookRuntime.execute`
probe, the source loader, and fail-fast phase/index instrumentation. There are no
fixture-only AST/context bypass variants. Instructions include pinned-baseline
aliases for the uninstrumented matrix. The [raw profile archive](workbook-dependency-profiles-2026-10-08.zip)
retains seven CPU captures, their raw timed samples, and validation/benchmark logs.

Environment: macOS arm64, Node 24.13.1, Bun 1.3.12, Vitest 4.1.3. Run measurements
sequentially on an otherwise idle host, separately from builds and suites.
The matrix's `process.version` reports Bun's Node-compatible v24.3.0 value.

## Paired public transaction controls

Order: B1/C1/C2/B2/B3/C3. Each process runs seven shapes, five warmups and twenty
measured iterations per shape. All **840 raw samples** are retained. Values,
changed traces/results, index identity, selected IF branches, unchanged result
roots and every evaluated formula's exact replay input are checked outside timers.
These are headless transaction timings, excluding painting and autosave. Positive
reduction means faster; the small negative values are retained without filtering.

| Shape | Baseline ms | Candidate ms | Reduction |
| --- | ---: | ---: | ---: |
| fanout | 183.0 | 183.6 | -0.3% |
| chain-equivalent | 68.9 | 69.8 | -1.3% |
| chain-source | 174.0 | 172.7 | +0.8% |
| chain-changing | 100.2 | 103.6 | -3.4% |
| branch-same | 234.3 | 233.8 | +0.2% |
| branch-switch | 623.3 | 407.5 | +34.6% |
| range-disjoint | 22.7 | 23.5 | -3.8% |

## What the diagnostic pass separates

Node phase/CPU capture adds overhead; these times are diagnostics, distinct from
the Bun controls. Each source has three warmups and twenty measured iterations
for branch-same and branch-switch. Phase columns are medians and are **not
additive**: trace construction is nested in settlement, while dependency-store
finalization and reverse-index phases are nested in the broader metadata phase.

| Branch-switch source | Execute ms | Trace construction ms | Dependency-store finish ms | Index edits ms | Index sealing ms |
| --- | ---: | ---: | ---: | ---: | ---: |
| baseline | 1552.4 | 49.9 | 91.2 | 578.7 | 0.0 |
| candidate | 664.5 | 53.5 | 88.8 | 155.3 | 17.5 |

The source path confirms repeated immutable AVL rebuilding as a material cost.
For every branch-switch sample, both sources perform 10,000 formula updates,
20,000 entry Maps and 40,000 serialized entry keys. Paired removal and insertion
visit counts match exactly across all twenty samples. The first measured sample
has 140,581 removal visits and 150,778 insertion visits; the candidate seals
**10,011 nodes instead of 304,884** (96.7% fewer). Across all samples, sealed-node
counts range from 295,631–310,289 at baseline and 10,008–10,011 in the candidate.
Key creation and lookup visits are unchanged. Trace construction
and dependency-store finishing have similar medians across sources. The matching
CPU profiles corroborate the ownership/freezing work in the repeated-node path;
whole-profile sampled totals include warmups and result guards.

All paired samples retain identical logical calculation budget charges. Branch
switching still evaluates all 10,000 formulas, changes all 10,000 traces, changes
zero values and stamps every formula exactly. Same-branch controls change no traces
and retain index identity. The editor does not bypass calculation or resource work.

## Implementation and correctness

Settlement uses one private `ReadIndexEditor` per calculation. It clones published
AVL nodes on first path edit, reuses draft paths for subsequent formula deltas,
and seals only reachable drafts bottom-up at finish. Untouched frozen subtrees
are shared. The private sheet-root record is published only after sealing, with
cancellation checkpoints every 128 traversal frames. Closing or abandoning the
finish plan cannot expose mutable nodes or change any retained snapshot.

Comparator, entry semantics, rotations, interval bounds and per-formula trace
comparison remain the same. The persistent point updater remains available for
sheet-removal handling and as a test oracle. AST eligibility/copying, observed-read
collectors, scalar evaluation and exact replay-storage optimizations from the
previous pass are unchanged. Core ownership/freezing code is also unchanged.

New owning-layer tests compare twelve mixed batches of 150 edits against the
persistent updater and brute-force range membership. They check AVL balance and
bounds, frozen entries/nodes/owners, safe-integer coordinates, retained snapshots,
untouched roots, no-op identity, captured-owner aliasing, closure and abandoned
publication. An integration test switches equal-valued IF branches, edits active
and inactive inputs, undoes retained history, reloads through strict native data,
and verifies subsequent edits use the restored dependency branch.

Validation: full runtime suite **827 files / 3,949 tests**, then the final focused
index set **2 files / 9 tests** including the subsequently added integration test;
session **415 / 1,841**; native format **26 / 77**; compiled browser release
**12 files / 198 cases**. Full repository build, root checks and production bundle
checks pass. All 871 parity evidence records retain their existing hashes.

## Outliers remain a separate lead

The unchanged original Vitest benchmark's three final fanout means are
339.15, 340.52 and 375.43 ms; chain means are 132.35, 132.01 and 130.39 ms.
The largest fanout sample is **931.08 ms**. It has no matching CPU capture, so
this report does not assign its cause.

Separate Node fanout captures retain slow transactions of **537.48 ms baseline**
and **603.15 ms candidate**, with 41.49 and 43.52 ms of GC entries associated by
start time. Their phase timers locate respective 215.47 and 268.85 ms pauses in
dependency-store finalization despite unchanged dependency traces and index roots.
A pause observed inside a phase does not establish that phase's ordinary work as
the cause; allocation-triggered stalls can move between call sites.

An additional candidate probe times individual ownership-registry `WeakSet.add`
calls without modifying production code. It captures a **592.63 ms transaction**
with a **216.82 ms call** during evaluation, plus a separate 59.20 ms call in another
sample. The matching CPU capture has substantial sampled time in that wrapper.
The transaction's associated GC durations total 56.15 ms, insufficient by
themselves to attribute the whole stall. This establishes a concrete long ownership
registry call in that diagnostic run, not a proven engine rehash mechanism, a
memory leak, or the cause of the original Vitest outlier. CPU/performance-clock
mapping bounds are retained; direct call timings avoid relying on an uncertain
profile-start midpoint. Optional instrumentation adds overhead.

Next investigation: reproduce these calls across retention/churn workloads and
inspect engine-level WeakSet/table and collection behavior with matching traces.
Preserve ownership, freezing and retained snapshots. This pass changes neither
that registry nor the completed allocation optimizations, and introduces no new
formula timing target or outlier rejection.

## Original acceptance gates

Three sequential original-scale repetitions pass, including strict native/IndexedDB
restore and all value/history assertions. These are candidate acceptance samples,
not a paired estimate of browser improvement over the previous pass.

| Run | Paste ms (<1,000) | Clear ms (<500) | Autosave ms (<1,500) | Autosave gap ms (<75) |
| --- | ---: | ---: | ---: | ---: |
| 1 | 845 | 327 | 663 | 67 |
| 2 | 857 | 328 | 687 | 69 |
| 3 | 856 | 319 | 753 | 69 |

Bulk undo/redo, main-thread gap and interaction latency/handler/paint gates also
pass. The worst autosave gap retains only 6 ms of headroom; no regression margin
is claimed. Bundle checks pass at 1,472,346 bytes for the largest JS file,
389,654 bytes largest gzip JS, 3,609,495 bytes total JS, 936,303 bytes total gzip
JS and 58,121 bytes largest CSS. Existing bundle limits and the build's large-chunk
warning remain unchanged.
