# Ownership registry and tail-latency investigation, 2026-10-08

Long ownership-registration calls reproduce in **Node and the Chrome browser**.
The clock-aligned Chrome capture shows a **406.3 ms call inside a 765.1 ms
transaction**, with no overlapping recorded renderer MinorGC/MajorGC event. A
separate targeted Node native dump observes backing-table replacement across a
**58.9 ms call**. These establish concrete maintenance behavior in the investigated
path; they do not establish the mechanism of every larger pause or explain the
previous unprofiled 931.08 ms Vitest sample.

The partitioned WeakSet prototype has **no demonstrated net benefit** and is
**not retained in production**. It lowers individual-call maxima and some
transaction maxima, but slightly worsens Chrome
and WKWebView median/p95 timings and leaves substantial tails. Ownership proof,
freezing, runtime code, dependency batching and all acceptance gates are unchanged.

## Source and durable diagnostics

Unchanged production source: `75abc4774457e797a5bae2059fd836aab48ce8f9`. Committed diagnostic harness:
`fc15a1492bc31e48a36c25e36e93fc671f41fd2b`. The [harness README](../packages/workbook-runtime/benchmarks/profiling/README.md)
contains Node/browser controls, native diagnostics, the prototype switch and probe
boundary tests. The [evidence JSON](workbook-ownership-performance-2026-10-08.json)
retains all raw transaction/heap/registration samples, source hashes, clock-matched
summaries and decisions. Fingerprint: `070710e6eb15e6f4025f15153125a9bae234c853941fd615bdb7de1023d8f0eb`.
[Raw CPU profiles, GC traces and native logs](workbook-ownership-profiles-2026-10-08.zip)
are retained locally and committed; no Library download is required.

Raw runs were labelled `worktree` during harness development. Initial controls
predate the added Chrome trace-clock marker and optional prototype, endpoint and
native-dump switches; later captures enable them explicitly. Production source
remains pinned and byte-identical throughout. Profiling line numbers refer to
transformed/bundled source, not original TypeScript coordinates.

## Corrected transaction boundaries

Both the original public-execute and isolated-calculation probes now save their
probe locally and clear `__calcProbe` in `finally` immediately after execution.
Assertions, history handling and heap sampling cannot append transaction counters
or stalls. A regression deliberately calls `ownData()` during a later guard: the
lifetime count rises while the saved transaction stays unchanged. Failure cleanup
has separate coverage. Both tests pass under original and prototype registries.

Ownership registrations are counted from module and fixture setup onward,
including activity outside transaction timers. Cumulative registration calls are
neither unique objects nor a live-object count. Stall records contain only timing,
registration position and optional array length; they retain no owned objects.
All measured edits have exactly **77,533** registrations, matching before/after
count deltas. Every recorded transaction stall lies within its transaction timer.
All formula results, exact replay inputs, unchanged dependency roots and reverse
index identity are checked outside the active probe. Logical resource charges
match across every control and prototype: 10,000 evaluations, 30,000 expression
steps, 10,000 reads, zero changed dependency-edge/materialization charges.

## Retention versus allocation activity

Twenty-one fresh processes retain **570 transactions**. The workbook always has
10,000 fanout formulas and alternates the source between 1 and 2. Modes retain no
history, a five-handle window, all forty handles, or repeatedly create/dispose the
same workbook shape. Three of the seven processes per engine perform ten edits each.
There are deliberately no warmups: startup/early table activity is part of this
investigation. No GC is forced in these controls. Run sequentially on an otherwise
idle host, separately from builds and suites. Diagnostic overhead prevents using
these numbers as uninstrumented throughput or browser painting measurements.

Each cell below is **process median / largest transaction**, in milliseconds.
The fresh-process row gives the median of three process medians / largest sample
across those processes. Other retention modes have one process each; these are
exploratory observations rather than confidence estimates.

| Control | Node/V8 | Chrome/V8 browser | WKWebView/JSC browser |
| --- | ---: | ---: | ---: |
| No retained history; 40 edits | 299.3 / 604.9 | 230.5 / 426.4 | 168.5 / 200.0 |
| Five handles; 40 edits | 298.3 / 1010.0 | 235.5 / 686.7 | 171.0 / 199.0 |
| All 40 handles | 313.3 / 590.8 | 238.9 / 453.5 | 166.5 / 227.0 |
| Four create/dispose cycles × 10 edits | 300.9 / 546.5 | 233.3 / 451.9 | 178.5 / 207.0 |
| Three fresh processes × 10 edits | 302.9 / 374.2 | 240.5 / 281.1 | 180.0 / 208.0 |

All single-workbook forty-edit modes have **3,495,105 cumulative registrations**;
four lifecycle cycles have **4,676,430**, because they perform additional setup.
A fresh ten-edit process has **1,169,115**. Lifecycle totals therefore cannot be
compared as equal work with a single workbook. Retaining more history changes
natural heap observations, but tail severity is not monotonic: the five-handle
mode has the largest pause in both V8 environments, while no-history mode still
stalls. Retained snapshots are not necessary for the observed long calls.

WKWebView has no comparable hundreds-of-milliseconds registration stall in these
controls; its largest registration call is 23 ms, in the all-history mode. This
does not prove universal absence. Node uses 24.13.1/V8; Chrome is
154.0.8037.98/V8 15.4.80.20; Bun is 1.3.12. Browser identity is stored per run.
Bun's macOS WebView uses system WKWebView/JavaScriptCore in a separate renderer.
Its API has no WebKit inspector bridge, so this capture explicitly lacks browser
heap/CPU/GC data. The Chrome backend provides those captures through CDP.
[Bun WebView documentation](https://bun.com/docs/runtime/webview).

## Clock-matched GC and native-table evidence

The additional Chrome control inserts a user-timing marker with before/after
`performance.now()` bounds. Its saved clock uncertainty is approximately 0.1 ms.
The committed summarizer matches each long-call window conservatively to the
trace and CPU capture. It unions top-level renderer MinorGC/MajorGC intervals,
avoiding nested and background-event double counting. Calls of 40.2, 93.3,
342.0 and **406.3 ms** have **zero recorded renderer GC overlap** in that capture;
sampled frames remain in the registration wrapper. This localizes the long calls
beyond the earlier aggregate GC-duration observation. It does not exclude other
engine work, unreported events or OS waits; sampled wall time is not resolved
native CPU time.

A six-edit Node control prints the original private WeakSet immediately before
and after registrations 739,153–739,155 using V8 `%DebugPrint`. Neighboring calls
take about one microsecond and retain the same table pointer. Registration
**739,154 takes 58.91 ms and changes the backing ephemeron-table pointer**. No
recorded Node GC interval overlaps that call. Printing is outside the call timer,
but this extra diagnostic still adds overhead and is not an acceptance benchmark.
It observes table replacement at a concrete call, without resolving capacity,
growth versus rehash, or the mechanism behind other 300–1,000 ms pauses.

Two native tick attempts are also retained. Combining `--prof` with the inspector
CPU sampler loses most native ticks, so the corrected run disables the inspector
sampler. The installed release binary still maps much of V8 to an unrelated
nearest C++ symbol; those names are not interpreted as evidence of engine work.
The next mechanism-level experiment needs a symbol-resolved engine trace or
explicit table-capacity/rehash instrumentation, using the committed reproduction.
[Node's tick-profiler workflow](https://nodejs.org/learn/getting-started/profiling).

## Heap endpoint intervention

Separate Node and Chrome controls retain forty history handles, then collect at
three endpoints **after all forty timed edits**: history retained, history released,
and runtime disposed. Collection is excluded from edit timers and explicitly
marked `endpointCollection=true`. The initial raw fixture scope string said
“No forced GC”; the runner override flags these endpoint collections and the final
harness wording clarifies that no collection occurs during timed edits. This is
heap attribution, not a proposed production latency fix.

| Collected endpoint heap, MiB | Forty handles retained | History released | Runtime disposed |
| --- | ---: | ---: | ---: |
| node | 876.8 | 241.5 | 146.9 |
| chrome | 442.1 | 115.5 | 67.0 |

These measurements show substantial release of retained-history storage. Remaining
heap includes the VM, loaded modules, profiling infrastructure and other retained
allocations; its roots are not attributed here. They establish neither an exact
workbook ownership size nor a leak. A WeakSet does not strongly retain its keys;
cumulative registration activity cannot be used as a live population estimate.
[V8's weak-reference documentation](https://v8.dev/features/weak-references).

## Rejected registry prototype

The diagnostic transform partitions the same private membership proof into three
WeakSets: arrays, records with an own `kind` key, and other records. Membership is
routed by immutable own-key presence, without getters, frozen-status inference or
strong key retention. The original graph capture/freezing behavior is preserved.
This tests limiting individual table-maintenance size; it does not assume a
collection-type substitution solves the cause.

Each engine runs P1/O1/O2/P2 in fresh processes, forty edits and five retained
handles: **480 transactions**, all raw samples retained. Median and p95 columns are
medians of the two process summaries; maxima list both processes.

| Engine | Median ms, original → prototype | P95 ms, original → prototype | Original maxima ms | Prototype maxima ms |
| --- | ---: | ---: | ---: | ---: |
| node | 304.1 → 306.5 | 424.1 → 397.3 | 1092.2, 979.9 | 1008.3, 854.9 |
| chrome | 235.1 → 237.7 | 328.1 → 336.3 | 710.2, 678.8 | 635.9, 562.4 |
| webkit | 171.5 → 175.2 | 193.0 → 197.0 | 207.0, 201.0 | 201.0, 203.0 |

Individual registration maxima fall substantially, but multiple maintenance calls
can still occur inside one transaction. Chrome p95 rises from 328.1 to 336.3 ms,
and WKWebView median rises from 171.5 to 175.2 ms. Two processes per variant do not
establish stable tail improvement, and this tradeoff is insufficient to land a
registry rewrite against the tight browser margins. The prototype remains an
explicit diagnostic-only switch; production stays on the original private WeakSet.

## Validation and remaining scope

Probe boundary tests pass twice, under original and prototype registries. Corrected
original execute/calculation probes pass 1,000-formula smoke controls. Chrome and
WKWebView smoke fixtures pass all values/stamps/index guards; the browser runner
build and root repository checks pass. All 871 parity evidence hashes remain
unchanged. Across the recorded controls, the capture boundaries, cumulative deltas,
stall windows and logical resource charges are independently checked in the
report generator.

No production code changed, so this diagnostics-only pass does not rerun or
relabel the previous browser/bundle acceptance measurements. The measured gates
at `75abc477` remain the evidence: worst autosave gap **69 ms / 75 ms ceiling**.
No budget or threshold changes, forced collection in production, relaxed ownership
proof, dependency-index rewrite or claim of resolving the old Vitest outlier is
included. The next implementation requires explaining the larger replacement/stall
mechanism and demonstrating a browser tail improvement while preserving throughput
and the existing acceptance gates.
