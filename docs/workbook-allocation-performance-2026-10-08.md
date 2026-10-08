# Calculation allocation and native ownership follow-up — 2026-10-08

**Production behavior is restored to the baseline.** The allocation candidate
improves fanout median/p95 but regresses the Chrome range tail after branch churn
(worst **30.4 → 133.5 ms**). This does not meet the requested tail-fix standard.
The experiment and all evidence are preserved, with the registry unchanged.

The experimental change removes **10,001 temporary owned presence wrappers per
10,000-formula fanout edit**, reducing registrations from **77,533 to 67,532
(12.9%)**. The private WeakSet registry is unchanged. Paired browser fanout median
and p95 results improve in these runs; equivalent-chain and changed-dependency
medians remain essentially unchanged. Large ownership/post-churn outliers are
still open. No timing target, resource limit or undo-history policy changed.

Baseline and final production: `5370c701` (runtime unchanged since `75abc477`).
Experimental candidate: **`dccbd8eaaa76838789598af9fd14df3df6f08a70`**. These are browser-engine headless public `execute()`
transactions, including preparation, calculation and publication; they exclude
app DOM/canvas painting and autosave. Compiled app gates are measured separately.

## Caller attribution and the experimental change

The optional stack probe captures strings/counts, never owned objects. Two edits
per source give identical registration counts. Stack capture is expensive; its
transaction timings are explicitly excluded from performance comparisons. The
baseline was captured before the production edit and matches the archived
baseline source; its raw `worktree` label describes the harness, not a distinct
runtime. V1 candidate stack capture is diagnostic; the final V2 count-only capture
independently confirms 67,532 registrations on both edits. The candidate is available at the
measured commit and as a patch, rather than enabled in final production.

| Registration caller group | Baseline / edit | Candidate / edit |
| --- | ---: | ---: |
| Other records/arrays | 42 | 42 |
| Stored scalar values | 10,001 | 10,001 |
| Numeric leaves | 30,005 | 30,005 |
| Numeric branches and child arrays | 17,484 | 17,484 |
| Temporary pending-presence wrappers | 10,001 | 0 |
| Calculated-cell projection records | 10,000 | 10,000 |
| Total | 77,533 | 67,532 |

`CellEditor.read()` owns/freezes a provisional presence wrapper. Calculation
reads a pending result immediately after writing it, then uses only the payload.
That path previously spreads the pending presence into a new object and seals and
registers it, once per changed formula plus the source cell. `readValue()` returns
the already captured/frozen pending payload directly, using the existing
`readStoredCell()` for base reads. The original presence-bearing `read()` remains
available when stored undefined must be distinguished from absence. Coordinate
validation, generated-cell precedence, formula values, exact replay stamps,
dependency traces/index identity and all resource charges are unchanged.

The scalar-value, projection and numeric-tree allocations represent published
payload/storage work; this pass does not assume every remaining registration is
avoidable. No `Object.isFrozen()` ownership substitution, registry partitioning,
mutable publication or deterministic-stamp omission was introduced. The focused
test covers caller-input mutation, nested freezing, retained payload identity,
pending writes, deletion, cancellation, base-root sharing, undefined/scalar
presence and invalid coordinates. Full runtime coverage exercises ordinary
aliasing, retained snapshots, spill/cycle behavior, undo and strict native reload.

## Final V2 paired browser controls

Each source has **three fresh processes**, alternating B1/C1/C2/B2/B3/C3, for each
engine/scope. Fanout uses the fixed 10,000-formula workload with forty alternating
source edits per process. Guards check every value and exact stamp, unchanged
trace/index identity, and clear instrumentation before assertions. No forced GC,
outlier rejection, source timing hooks, CPU sampler or tracing is installed in
these controls. Timers stop at execute completion. Heap-stage observation happens
outside the timer on Chrome; WKWebView has no heap/inspector bridge.

Chrome is **154.0.8037.98 / V8 15.4.80.20**; WKWebView uses system JavaScriptCore
on macOS arm64. Bun **1.3.12** hosts WebView rather than executing the measured
browser transaction. Medians below are the median of three process medians;
p95 is the median of three nearest-rank per-process p95s (forty samples, rank 38).
The JSON contains every process statistic, range and raw-file fingerprint. The
worst column retains the maximum across every process.

Five retained history handles (240 edits per engine pair):

| Engine / workload | Median ms B → C | p95 ms B → C | Median maximum ms B → C | Worst ms B → C |
| --- | ---: | ---: | ---: | ---: |
| chrome | 229.6 → 221.3 | 323.3 → 267.4 | 702.2 → 628.7 | 761.0 → 706.9 |
| webkit | 186.5 → 180.5 | 214.0 → 205.0 | 220.0 → 221.0 | 260.0 → 237.0 |

No retained history handles (240 edits per engine pair):

| Engine / workload | Median ms B → C | p95 ms B → C | Median maximum ms B → C | Worst ms B → C |
| --- | ---: | ---: | ---: | ---: |
| chrome | 231.3 → 213.8 | 365.9 → 318.7 | 479.5 → 441.5 | 502.8 → 470.5 |
| webkit | 216.5 → 172.5 | 247.0 → 195.0 | 254.0 → 200.0 | 256.0 → 224.0 |

The five-history Chrome median changes 229.6 → 221.3 ms (3.6%), and p95
323.3 → 267.4 ms (17.3%). WKWebView median changes 186.5 → 180.5 ms (3.2%) and
p95 214 → 205 ms (4.2%). This demonstrates a fanout gain, but the mixed-control tail regression below
prevents retaining the change in production. It does not justify reducing history.

**Environment limitation:** unrelated user Node/compiler/Forge activity was
observed during the final rerun. One retained process snapshot records Forge at
99.8% CPU; other transient Node jobs were observed earlier. These jobs were not
stopped. macOS reported no thermal warning, but timing variability and especially
the no-history WKWebView percentage cannot be assigned precisely to this change.
The earlier V1 run on the same application path also showed modest fanout median
improvements; all results are retained rather than selecting only the faster pass.

Other browser controls have five warmups and twenty measured iterations per shape
per process (720 total measured transactions). Equivalent chain edits recalculate
5,001 formulas with unchanged values; branch switching changes 10,000 traces with
equal results; disjoint range tests exercise the column-separated control. Their
value/stamp/branch/dependency assertions are the existing matrix guards, outside
the execution timer. Matrix p95 is nearest rank 19 of twenty.

| Engine / workload | Median ms B → C | p95 ms B → C | Median maximum ms B → C | Worst ms B → C |
| --- | ---: | ---: | ---: | ---: |
| chrome / branch-switch | 490.8 → 491.0 | 522.0 → 512.7 | 868.9 → 967.8 | 952.1 → 992.7 |
| chrome / chain-equivalent | 91.3 → 92.6 | 101.0 → 97.1 | 130.5 → 132.5 | 131.6 → 135.5 |
| chrome / range-disjoint | 27.7 → 26.5 | 30.1 → 28.8 | 30.2 → 130.4 | 30.4 → 133.5 |
| webkit / branch-switch | 364.5 → 364.5 | 400.0 → 405.0 | 426.0 → 438.0 | 448.0 → 447.0 |
| webkit / chain-equivalent | 62.0 → 62.0 | 72.0 → 75.0 | 73.0 → 76.0 | 75.0 → 76.0 |
| webkit / range-disjoint | 20.0 → 17.0 | 24.0 → 21.0 | 70.0 → 41.0 | 93.0 → 70.0 |

Equivalent-chain and branch-switch medians are essentially unchanged. Every
final Chrome candidate process has a ~129–133 ms range sample after branch churn,
versus a 30.4 ms worst across the baseline processes. That repeated mixed-control
regression is concrete negative evidence, even with limited processes and
environment variability. The candidate is therefore rejected for production.
Fanout median/p95 gains cannot establish an overall tail fix. The three-process
sample size also does not support a precise population tail estimate.

## Earlier V1 experiment and negative evidence

V1 read the same pending payload but used direct numeric-tree lookup for base
reads. V2 narrows the change by delegating base reads to the existing reader; the
V1 patch and all measurements remain in the raw archive. Its caller count is the
same, but V1 measurements do not identify the final source.

V1 fanout, five retained handles:

| Engine / workload | Median ms B → C | p95 ms B → C | Median maximum ms B → C | Worst ms B → C |
| --- | ---: | ---: | ---: | ---: |
| chrome | 215.9 → 205.4 | 309.7 → 251.7 | 631.3 → 534.5 | 670.6 → 664.9 |
| webkit | 165.0 → 159.0 | 189.0 → 174.0 | 195.0 → 185.0 | 201.0 → 186.0 |

V1 fanout, no retained handles:

| Engine / workload | Median ms B → C | p95 ms B → C | Median maximum ms B → C | Worst ms B → C |
| --- | ---: | ---: | ---: | ---: |
| chrome | 217.9 → 207.7 | 311.4 → 299.2 | 400.9 → 400.4 | 425.5 → 460.2 |
| webkit | 165.0 → 158.5 | 191.0 → 173.0 | 199.0 → 177.0 | 206.0 → 178.0 |

V1 seven-shape Bun control (the engine executing these transactions is Bun/JSC,
not Chrome; do not equate it with browser results):

| Engine / workload | Median ms B → C | p95 ms B → C | Median maximum ms B → C | Worst ms B → C |
| --- | ---: | ---: | ---: | ---: |
| bun / branch-same | 262.6 → 241.2 | 288.3 → 258.7 | 308.6 → 268.5 | 585.8 → 359.2 |
| bun / branch-switch | 432.9 → 444.4 | 484.5 → 517.1 | 492.0 → 520.1 | 764.3 → 559.7 |
| bun / chain-changing | 111.9 → 103.9 | 134.2 → 138.8 | 147.3 → 141.7 | 185.3 → 216.8 |
| bun / chain-equivalent | 74.6 → 76.0 | 97.4 → 101.3 | 97.7 → 106.4 | 129.4 → 121.3 |
| bun / chain-source | 195.4 → 184.0 | 221.2 → 233.1 | 252.5 → 249.6 | 436.4 → 250.0 |
| bun / fanout | 200.8 → 190.5 | 236.2 → 222.6 | 258.5 → 241.9 | 490.0 → 249.5 |
| bun / range-disjoint | 22.5 → 23.5 | 27.5 → 26.6 | 92.0 → 55.5 | 94.0 → 60.2 |

V1 browser controls after branch churn:

| Engine / workload | Median ms B → C | p95 ms B → C | Median maximum ms B → C | Worst ms B → C |
| --- | ---: | ---: | ---: | ---: |
| chrome / branch-switch | 502.7 → 508.7 | 561.2 → 532.0 | 953.2 → 923.5 | 974.6 → 1141.6 |
| chrome / chain-equivalent | 95.8 → 95.3 | 104.4 → 107.2 | 133.7 → 140.5 | 146.9 → 151.9 |
| chrome / range-disjoint | 28.3 → 27.4 | 30.5 → 29.8 | 30.9 → 128.2 | 31.2 → 134.9 |
| webkit / branch-switch | 393.0 → 397.5 | 433.0 → 469.0 | 460.0 → 514.0 | 462.0 → 528.0 |
| webkit / chain-equivalent | 69.0 → 67.0 | 80.0 → 80.0 | 80.0 → 90.0 | 94.0 → 91.0 |
| webkit / range-disjoint | 21.5 → 24.0 | 28.0 → 26.0 | 74.0 → 87.0 | 114.0 → 101.0 |

The V1 Chrome candidate has one 122–135 ms post-branch range outlier in each
process, versus a 31 ms baseline worst. Fresh range-only processes are a different
scope and show no equivalent persistent median regression:

| Engine / workload | Median ms B → C | p95 ms B → C | Median maximum ms B → C | Worst ms B → C |
| --- | ---: | ---: | ---: | ---: |
| chrome / range-disjoint | 26.8 → 26.4 | 30.4 → 32.3 | 46.0 → 47.0 | 48.5 → 48.7 |
| webkit / range-disjoint | 17.0 → 17.0 | 22.0 → 22.0 | 25.0 → 24.0 | 29.0 → 24.0 |

Separate V1 instrumented Chrome matrix diagnostics captured a 509.6 ms baseline
registration call and a 368.6 ms candidate call inside slow branch transactions.
One candidate range diagnostic included a 22.3 ms registration call, whereas the
slow baseline range diagnostic had no >20 ms registration call. Instrumentation
changes collection timing: these do not explain every uninstrumented range
outlier. Narrowing to V2 preserves the existing base lookup and leaves this tail
investigation open rather than introducing a new registry scheme.

## Complete native table replacement capture

The exact [Node v24.13.1 V8 source](https://github.com/nodejs/node/blob/v24.13.1/deps/v8/src/objects/objects.cc)
and [Chrome V8 15.4.80.20 source](https://chromium.googlesource.com/v8/v8/+/refs/tags/15.4.80.20/src/objects/objects.cc)
were retrieved and fingerprinted. Both `JSWeakCollection::Set` implementations
call `EphemeronHashTable::Put`, install its returned table, and call
`FillEntriesWithHoles` on the old table when the handles differ. The replacement
path allocates with `HashTable::New` and populates with `Rehash`; an independent
in-place cleanup/explicit table-GC path is also instrumented. The generator
requires those exact source hashes and every expected anchor.

The Node engine was built from the official SHA-verified release tarball with
`--without-npm --without-corepack --without-node-snapshot --without-node-code-cache`, `make -j8`, Apple clang 21 / Python 3.13.3. This is a
**custom diagnostic source-matched Node binary**, not the installed production
binary or Chrome. Chrome instrumentation has been generated/reviewed against the
measured version but **not compiled or captured**. Full native engine/binary/source
hashes are in the JSON. Final Node binary SHA-256:
`fa8e5fe9cb7766d77b26f284cba25277196a01291042dbe96b2f8481f404bd6a`.

A six-edit no-history baseline run dumps the actual private ownership WeakSet
before/after selected cumulative registrations. The summation tool requires
adjacent dumps and matching old/new table addresses to associate a native event;
time proximity alone does not suffice. Its actual handle-equality flag separates
replacement from address movement during GC. The final capture associates
**registration 739,152**, `WeakSet.add` **56.840 ms**, with
one replacement (native `Set` **56.792 ms**).

| Native phase | Wall ms | Thread CPU ms |
| --- | ---: | ---: |
| allocate | 2.792 | 2.771 |
| populate | 53.291 | 53.277 |
| cleanup | 0.000 | 0.001 |
| put | 56.083 | 56.060 |
| clear | 0.709 | 0.679 |
| total | 56.792 | 56.741 |

Allocation/population/cleanup are nested inside Put; do not sum nested rows.
The old table has capacity **1,048,576**, occupied **699,051**,
deleted **40,093**. Those counts are unchanged after Put on the old table.
The new table has capacity **2,097,152**, occupied **699,052**,
deleted **0**. Occupied entries are V8 `NumberOfElements`, not an
independent count of reachable keys; unreachable entries can persist until GC.
Cumulative application registrations are also neither unique objects nor live
objects. This capture has 393,785 setup registrations and six × 77,533 timed-edit
registrations, with guard activity kept separate in lifetime totals.

Replacement population dominates **this call** (~94% of native Set); old-table
clearing takes ~1.2%. Total wall minus thread CPU is **0.051 ms**, so a long wait
is not evident in this sample. Tiny negative values in the zero-duration cleanup
row reflect clock resolution. Native timers use `base::TimeTicks`, the same clock
as `CpuProfile::GetStartTime`; CPU-start request/ack gives a conservative
**17.362 ms** mapping interval. No recorded Node GC event possibly
overlaps any captured replacement phase within that interval. This excludes only
recorded events, not all engine activity. Thread CPU excludes other threads;
wall minus CPU cannot identify a scheduling cause on its own.

C++ JSON output occurs after all native timers, while the outer JavaScript
`WeakSet.add` includes the emission. Dumps happen outside that call timer. There
are 30,073 logged events from **all** native weak collections in the process,
mostly unrelated small replacements. The strict association isolates one private
ownership-table event. Two earlier discovery captures missed their dump windows
and are retained as unassociated diagnostics, with their earlier binary hashes.
Registration positions shifted with collected tombstones; the final run uses
two windows, not an assumption that a fixed registration always grows the table.

This completes the proposed disposal-path measurement for Node. It **does not**
prove table replacement explains the earlier 406 ms Chrome call, the unprofiled
931 ms Vitest sample, or every current range stall. No history leak is inferred.
The next native experiment would require compiling/capturing the pinned Chrome
engine, with the same phase/clock/private-table evidence; remaining allocation
work should be chosen from measured caller evidence rather than arbitrary
partitioning or another dependency-index rewrite.

## Correctness and existing acceptance gates

Experimental V2 source validation: runtime **827 files / 3,951 tests**, session
**415 files / 1,841 tests**, native format **26 files / 77 tests**, compiled browser
release **12 files / 198 tests**, and three profiling boundary/attribution tests
all pass. Session/native suites ran against V1, whose pending-payload contract is
unchanged; final V2 reran the complete runtime suite and affected runtime/app
builds. Full repository build had passed before that narrow delegation change.
Repository checks and bundle gates pass on V2. After rejecting the candidate,
the runtime/helper test and parity file were restored byte-for-byte to the
baseline; repository checks pass again. The experimental parity fingerprint was
updated only after reviewing its mapped unrelated-authored/calculated identity,
24/41 value, undo/redo/native reload assertions and the owning projection/effects
coverage; the evidence still has 871 reviewed records.

Three fresh compiled app acceptance runs against V2 preserve the original VLRP fixture:
9,989 rows, 13 fields, 9,936,616 text characters and 107,384 stored cells after
paste, zero after clear. Strict saved-workbook restore and history guards pass.

| Run | Paste ms | Clear ms | Undo clear ms | Redo clear ms | Autosave ms | Autosave gap ms |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| 1 | 990 | 328 | 207 | 46 | 695 | 65 |
| 2 | 948 | 342 | 211 | 49 | 708 | 68 |
| 3 | 861 | 332 | 198 | 46 | 717 | 70 |

All original gates pass: paste <1,000 ms; clear/undo/redo <500 ms; autosave
<1,500 ms with main-thread gap <75 ms; paste gap <200 ms; interaction latency
<200 ms, handler <16 ms, observed paint latency <100 ms. Worst paste **990 ms**
and autosave gap **70 ms** have limited headroom. These are acceptance runs,
not a paired bulk-edit speedup claim. Bundle largest JS is **1,472,450 bytes**
(**389,684 gzip**); total JS **3,609,599 bytes / 936,328 gzip**; largest CSS
**58,121 bytes**, within unchanged budgets.

## Reproduction and evidence

The committed [profiling README](../packages/workbook-runtime/benchmarks/profiling/README.md)
contains caller, archived-source, browser, native-build/capture and summary commands.
Use source `5370c701` for the archived baseline and `dccbd8eaaa76838789598af9fd14df3df6f08a70` for experimental V2; raw candidate
labels `read-value-focused-prototype` identify this exact measured implementation,
verified by source fingerprints. V1 labels refer to the earlier patch. Final production is restored to baseline;
the V2 patch and measured commit preserve the experiment for future reproduction. The Node
loader now pins its workload through `msheet-source:` as well as package aliases;
a 1,000-formula archive/current smoke check gives the expected 1,001-registration
difference. A regression test rejects unrelated-table attribution, handles GC
address movement, checks clock-bounded phase overlap and excludes outside GC.

[Machine-readable evidence](workbook-allocation-performance-2026-10-08.json) contains
source/engine/raw-file SHA-256 fingerprints, all process summaries and caller/native
results. [Raw evidence archive](workbook-allocation-profiles-2026-10-08.zip) contains
all browser samples (including negative/outlier samples), diagnostic captures,
CPU profiles, native logs/summaries, original/instrumented engine source, build and
validation logs, V1/V2 patches and exact run scripts. No engine binary/tarball,
node_modules or workbook snapshot is committed. The archive also includes this
report generator, source manifest and instrumented Node build configuration.
