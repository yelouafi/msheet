# V2 range pause: sequence and churn investigation — 2026-10-08

**The evidence supports shifted maintenance timing, rather than a new steady
range-execution cost.** Exact V2 is fast in a fresh range workload and before
branch churn. In the original order, a large pause lands in setup, warmup or a
measured edit depending on source and run. Separate Chrome captures reproduce
slow range transactions dominated by recorded major GC plus a shorter, mostly
separate ownership-registration stall. A baseline capture has the same pattern
in warmup. Production remains unchanged; V2 stays experimental, and no tail fix
or universal net gain is claimed.

Runtime baseline: `5370c7010a99ea6b6d4ed21fd96862f1fe0cdacc`. Exact candidate:
`dccbd8eaaa76838789598af9fd14df3df6f08a70`. Harness: `6a67256d5e4c7d9913d168cb8406ead56a136ee5`. The archive fingerprints
match those commits; V2 retains the same base reader and private ownership proof.
No new registry design, dependency-index change or native engine build was made.
This follows the [allocation/native investigation](workbook-allocation-performance-2026-10-08.md).

## Decision protocol

All decisions use **34 accepted fresh Chrome processes** for six cases. Five cases have
three processes per source; the continuously monitored original-order case has
two per source, alternating B1/C2/C3/B4/B5/C6. Source hooks, counters, CPU sampling and
tracing are absent in these runs. Chrome is 154.0.8037.98 / V8 15.4.80.20, hosted
by Bun 1.3.12 on the same macOS arm64 machine. No forced collection or timing
outlier rejection is used. Every original value, exact replay-stamp,
active/inactive-branch, changed-trace and index-identity guard remains in place.

The requested sequence controls are:

- `alone`: range only.
- `current`: equivalent chain → branch switch → range.
- `before`: equivalent chain → range → branch switch. Keeping chain before range
  holds that part of the predecessor constant while moving branch after it.

Chain and branch each contain 10,000 formulas; range contains 1,000. Each normally
has five warmups and twenty measured edits. The branch sweep uses **0, 5, 10 and
25 total preceding branch updates**, including warmups. `current` is the 25-update
case. Zero still constructs, seeds and disposes the branch workbook; it is not a
zero-allocation predecessor. Range remains unchanged in every case.

The clean runner checks three consecutive quiet preflight snapshots, then
samples process load once per second through bundling/execution/exit. It excludes
its own browser process tree. Named build/Node commands at ≥5% CPU, or any other
external process at ≥50%, cause an attempt to be retained and retried. This is an
independent scheduling criterion, not a range budget or latency filter.
**34 completed attempts were retried**; all remain in the archive with
load logs and acceptance decisions. OS snapshots cannot exclude every shorter
burst or eliminate cache/frequency variability. Accepted windows have no recorded
competing heavy job under that rule.

An earlier exploratory series has 46 complete runs. Its range-alone
and original-order pairs reproduced the result before later Node/Forge activity
appeared. We stopped only our own driver/browser descendants, left external jobs
untouched, and repeated the decision set with continuous monitoring. Its complete
raw results, partially stopped log and both load protocols remain available;
exploratory high-churn/noisy data are not substituted for clean decisions.

## Range timing and pause positions

Medians and p95 below combine per-process statistics: three per source except
the monitored `current` case, which has two per source in this report. Per-process
median uses both middle values; measured p95 is nearest rank 19 of twenty, so a
single largest sample is excluded from p95. The worst columns retain every
observation in their respective phase. These are full public execute timers,
including command preparation/calculation/publication, excluding post-execute
guards. They are not DOM paint or autosave latency.

| Control | Measured median ms B → C | Measured p95 ms B → C | Measured worst ms B → C | Warmup worst ms B → C |
| --- | ---: | ---: | ---: | ---: |
| alone | 25.1 → 24.3 | 26.7 → 29.1 | 35.5 → 32.8 | 30.9 → 30.9 |
| current | 25.5 → 24.6 | 27.9 → 28.1 | 29.4 → 116.5 | 127.7 → 28.8 |
| before | 25.4 → 24.5 | 27.3 → 25.9 | 28.0 → 26.4 | 28.6 → 29.5 |

Setup and integrated workload/sequence timing expose costs hidden by measured
edits alone. Full range/sequence elapsed includes setup preparation, construction,
all warmup/measured executes, guards and disposal. Imports, bundle generation and
page launch are outside that interval. The JSON also separates guard time and
sums of each execute phase; components are not presented as exclusive native CPU.

| Control | Range setup execute median ms B → C | Range elapsed median ms B → C | Whole sequence median ms B → C |
| --- | ---: | ---: | ---: |
| alone | 94.0 → 93.0 | 808.0 → 789.8 | 808.1 → 789.9 |
| current | 69.3 → 69.0 | 825.3 → 846.3 | 18888.7 → 18654.3 |
| before | 66.5 → 64.5 | 766.6 → 740.3 | 18894.6 → 18891.7 |

The spike is not an ordinary range slowdown: fresh/reordered range edits remain
fast. Counting setup and warmup matters: a baseline pause can happen before the
measured range sample window, whereas V2 can encounter it during that window.
Whole-sequence totals are the appropriate companion measurement, not a proof
that pause placement is harmless to an interactive app. Two/three processes and
variable engine maintenance do not establish a precise population-tail or net
throughput effect.

## Varying preceding branch activity

| Control | Range setup execute median ms B → C | Warmup worst ms B → C | Measured worst ms B → C | Whole sequence median ms B → C |
| --- | ---: | ---: | ---: | ---: |
| churn0 | 70.4 → 216.4 | 94.6 → 28.0 | 28.4 → 26.4 | 5223.9 → 5166.7 |
| churn5 | 67.2 → 66.4 | 30.4 → 27.9 | 29.4 → 29.4 | 8094.7 → 7922.9 |
| churn10 | 69.7 → 68.1 | 30.8 → 30.2 | 29.6 → 27.9 | 10602.6 → 10633.7 |
| current | 69.3 → 69.0 | 127.7 → 28.8 | 29.4 → 116.5 | 18888.7 → 18654.3 |

With zero updates, baseline has ~92–95 ms range warmups while V2 moves cost into
range setup (median ~216 ms), and the whole sequences remain close. Five/ten
updates have fast range edits on both sources. At twenty-five updates the
maintenance episode can land later. This non-monotonic placement is consistent
with shared engine/heap state, not an intrinsic range algorithm getting slower
as preceding edit count grows. It does not identify a fixed live-table threshold.

Every clean range edit ≥75 ms is listed below; the reporting cutoff is not a new
acceptance target. Setup is retained separately in every process record, including
large setup samples. Total step includes warmups; measured step is absent for a
warmup. Sequence ordinal includes setup transactions.

| Case / source / process | Phase | Total range step | Measured step | Sequence transaction | ms |
| --- | --- | ---: | ---: | ---: | ---: |
| churn0 / baseline / 1 | warmup | 2 | — | 30 | 92.6 |
| churn0 / baseline / 4 | warmup | 1 | — | 29 | 94.6 |
| churn0 / baseline / 5 | warmup | 1 | — | 29 | 92.1 |
| current / candidate / 2 | measured | 8 | 3 | 61 | 116.5 |
| current / candidate / 3 | measured | 7 | 2 | 60 | 112.6 |
| current / baseline / 4 | warmup | 1 | — | 54 | 127.7 |

## Separate Chrome attribution

Eight diagnostic processes use the same inputs/assertions with ownership-call
counters, direct `WeakSet.add` timing, Chrome CPU sampling and GC tracing.
**External work continued during these captures**, and instrumentation can move
or lengthen pauses. Their elapsed times are excluded from decisions. Delaying
fixture start until capture/clock-marker installation includes module setup and
workbook setup. Transaction probes are cleared in finally before guards, including
failure. Counters record activity from module initialization onward and retain
only numbers/strings, never workbook/object references.

The user-timing marker maps performance timers to trace time with conservative
0–0.2 ms request/ack bounds. Attribution unions top-level renderer MinorGC/MajorGC
intervals, without double-counting nested/overlapping or background events. CPU
weights are sampled wall-time attribution; they do not resolve native table
operations or distinguish scheduling waits. Integrity tests independently check
that GC within a transaction but outside the long registration is not attributed
to that call.

The reproduced slow range edits are:

| Diagnostic | Range phase / total step | Execute ms | Recorded renderer GC overlap ms | Long add ms | Registration interval | Major-GC heap MB before → after |
| --- | --- | ---: | ---: | ---: | --- | ---: |
| current-baseline-5 | warmup 3 | 139.0 | 81.0 | 24.6 | 5,296,778–5,303,925 | 666.5 → 49.3 |
| current-candidate-2 | measured 9 | 139.1 | 78.5 | 22.9 | 5,300,624–5,306,770 | 642.1 → 46.0 |
| current-candidate-3 | measured 9 | 128.0 | 76.2 | 21.0 | 5,300,624–5,306,770 | 642.5 → 46.4 |
| current-candidate-6 | warmup 5 | 124.8 | 73.7 | 20.0 | 5,276,040–5,282,186 | 638.3 → 47.4 |

All three V2 slow range captures contain ~74–79 ms of recorded renderer GC plus a
20–23 ms ownership-registration call. The long calls have only 0–0.071 ms of
possible recorded GC overlap within the ~0.1 ms mapping uncertainty; the large
major GC is a separate part of the transaction. Removing those observed spans
leaves approximately ordinary range work in these captures, rather than a new
persistent application cost. A baseline warmup has the same ~81 ms GC / 25 ms
registration pattern. CPU samples predominantly identify `(garbage collector)`
and the registration wrapper during their corresponding intervals.

Major-GC trace arguments identify `finalize incremental marking via stack guard`
and large heap reductions, including **642.1 → 46.0 MB** in one V2 capture. That
is heap/collection evidence, not a live-owned-object census or a leak finding.
The cumulative counts near the pause are approximately 5.28–5.30 million calls,
which are not unique objects or occupied table entries.

The complete mixed diagnostic sequence makes **5,461,159 baseline registrations
versus 5,405,106 V2 registrations**, a reduction of **56,053 (1.03%)**. That differs
from the 12.9% reduction in the earlier changing-value 10,000-formula fanout edit.
At range setup completion V2 is 31,028 calls behind baseline; a range edit uses
6,146 rather than 7,147 registrations. This explains why comparing a fixed shape
label or sample position is insufficient when investigating shared maintenance
state. It supports timing shifts, without converting cumulative activity into a
specific growth/cleanup threshold.

The ownership registry is module-scoped and shared across the workbooks in a
page. Runtime disposal does not force GC. **Prior guards also allocate** ordinary
arrays, objects and strings (especially branch-trace comparison); clearing the
probe keeps counters clean but cannot undo their effect on the shared heap.
Therefore these results establish a harness sequence/churn dependency. They do
not isolate every preceding byte to application transactions, and they must not
be presented as proof that fewer allocations are inherently worse.

The traces explain the reproduced *instrumented* range transactions. They do
not prove the identical mechanism for every uninstrumented event, identify the
native operation within the 20–25 ms registration call, or explain the earlier
406 ms Chrome registration pause that had no recorded renderer-GC overlap. The
prior Node table-growth capture remains a separate version-specific observation.

## Decision and next useful control

Keep V2 preserved and production unchanged. **The last two continuously monitored
original-order repeats remain pending**, because another compiler stayed active.
The original exploratory current/alone cases have three pairs with no competing
build/Node job recorded at their endpoint checks; their raw values are preserved,
but the table above uses only continuously monitored accepted runs. The report
makes no definitive tail-distribution or throughput claim from the reduced count.
The resumable runner can finish the missing baseline process 5 and candidate
process 6 with `PROBE_CASES=current` during the next quiet window. There is no evidence of a new steady
range cost, and the measured range worst alone was too narrow a basis for a
causal conclusion. The evidence favors shifted GC/registry maintenance, while
pause placement remains relevant to interactive latency and an acceptable broad
tradeoff has not been demonstrated. No history reduction, arbitrary partition,
new dependency-index rewrite or relaxed acceptance budget follows from this pass.

A focused future causal control can hold application setup/updates fixed while
preserving the trace/value assertions through a comparison that creates fewer
*guard* temporaries. That would separate benchmark-generated garbage from runtime
allocation before another registry design or engine build. This pass does not
change those guards or accumulate another production optimization.

Validation: all 34 accepted full-scale sequences pass every original semantic
assertion; small Chrome smoke checks cover reordered V2 and zero branch updates.
Six integrity regressions pass, including actual transformed-runtime guard
allocation isolation and both setup/edit exception cleanup. Repository checks
pass. Production source/parity bytes remain unchanged, so the earlier compiled
app acceptance/bundle results remain historical; those suites were not rerun or
claimed as new performance measurements here.

[Machine-readable results](workbook-range-sequence-performance-2026-10-08.json)
contain every accepted process statistic/position, source hashes, rejected-attempt
choices and diagnostic clock/GC/CPU evidence. [Raw archive](workbook-range-sequence-profiles-2026-10-08.zip)
contains all accepted, rejected and exploratory samples; CPU/GC captures; load
logs; smoke/validation output; exact run scripts and the report generator.
`sequence-reproduction-harness/measured-6a67256d` retains the measured harness;
`resume-current` retains the subsequent resumable runner and instructions.
Reproduction commands are in the committed [profiling README](../packages/workbook-runtime/benchmarks/profiling/README.md).
