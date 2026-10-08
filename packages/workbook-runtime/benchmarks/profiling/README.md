# Calculation phase and CPU diagnostics

These Node 24 probes measure source directly and do not modify production files.
The loader installs timing/counter hooks in memory, fails on missing source anchors,
and resolves every msheet import against `MSHEET_SOURCE_ROOT`. Hooks support the
point-updater source at `2fe8a56f` and the transaction editor prototype. There are
no AST-copy or evaluation-context bypass variants.

`profile-calculation.mjs` retains the earlier isolated calculation fixture;
`profile-execute.mjs` adds full-transaction controls, with branch-same and
branch-switch selected by default. It can also capture fanout outliers in the
same execution timers as its phase and GC samples.

Run from the repository root, separately from builds and test suites:

```sh
mkdir -p .tmp
MSHEET_SOURCE_ROOT="$PWD" PROBE_COMMIT="$(git rev-parse HEAD)" \
PROBE_INSTRUMENT=1 FORMULA_WARMUPS=3 FORMULA_ITERATIONS=20 \
PROBE_OUTPUT=.tmp/index-profile.json PROBE_PROFILE=.tmp/index-profile \
node --disable-warning=ExperimentalWarning --experimental-transform-types \
  --import ./packages/workbook-runtime/benchmarks/profiling/resolve-msheet.mjs \
  packages/workbook-runtime/benchmarks/profiling/profile-execute.mjs
```

Set `PROBE_SHAPES=fanout` for the outlier control. Add `PROBE_OWNERSHIP=1`
to time individual ownership-registry `WeakSet.add` calls; calls exceeding 1 ms
are retained in `ownershipStalls`. This adds instrumentation overhead and does
not change ownership, freezing or production code. Registration calls are also
counted from module setup onward in `ownershipTotals`, including time outside the
active transaction. These cumulative calls are neither unique objects nor a live
object count. Transaction hooks are cleared before assertions, even on failure.
The other supported shapes match
`formula-recalc-matrix.ts`. `FORMULA_COUNT` defaults to 10,000. CPU profiles are
written with a shape suffix. Values, selected dependency branches, trace/index
identities and every formula's exact replay stamp are checked outside timers.
Setup is outside CPU capture; CPU profiles include warmups, execution and guards.
Profiling/counter overhead makes these diagnostic times distinct from the
uninstrumented Bun matrix and original Vitest benchmark.

`traceConstruction` is nested inside `traceAndMetadataSettlement`;
`dependencyStoreFinalization`, `reverseIndexUpdates` and, on the prototype,
`reverseIndexFinalization` are nested inside `indexAndMetadataTrees`. Do not sum
nested timings. Calculation resource charges are captured separately from node
allocation counters. GC entries are associated by start time inside each execute
timer; their duration alone does not attribute an entire outlier to GC.
`profileOrigin` bounds the CPU-start/performance-clock mapping for identifying
sample windows in a profile. No forced collection or outlier rejection is used.

For a pinned comparison, unpack `git archive <commit> packages` into a scratch
checkout and point `MSHEET_SOURCE_ROOT` at that checkout. This loader needs no
scratch node_modules for the msheet package aliases.

The uninstrumented comparison uses the existing Bun matrix. Its archived source
needs local package aliases. For the measured baseline:

```sh
mkdir -p .tmp/dependency-baseline/node_modules/@msheet
git archive 2fe8a56f1044e94e21347b28c41d0a2c18f4a9cc packages | \
  tar -x -C .tmp/dependency-baseline
for package in "$PWD"/.tmp/dependency-baseline/packages/*; do
  ln -sfn "$package" ".tmp/dependency-baseline/node_modules/@msheet/${package##*/}"
done
bun .tmp/dependency-baseline/packages/workbook-runtime/benchmarks/formula-recalc-matrix.ts \
  > .tmp/matrix-baseline.json
bun packages/workbook-runtime/benchmarks/formula-recalc-matrix.ts \
  > .tmp/matrix-candidate.json
```

The report retains three fresh processes per source, alternating B1/C1/C2/B2/B3/C3,
with the unchanged matrix's five warmups and twenty measured iterations per shape.
Set `PROBE_COMMIT=worktree` for a dirty checkout; only label a probe with a commit
when the measured source matches that commit.

The isolated probe uses `PROBE_SHAPE=fanout` or `chain`, `PROBE_WARMUPS`,
`PROBE_ITERATIONS`, `PROBE_PROFILE` (an exact filename), and `PROBE_OUTPUT`:

```sh
MSHEET_SOURCE_ROOT="$PWD" PROBE_COMMIT="$(git rev-parse HEAD)" \
PROBE_INSTRUMENT=1 PROBE_SHAPE=fanout PROBE_ITERATIONS=20 \
PROBE_PROFILE=.tmp/calculation.cpuprofile PROBE_OUTPUT=.tmp/calculation.json \
node --disable-warning=ExperimentalWarning --experimental-transform-types \
  --import ./packages/workbook-runtime/benchmarks/profiling/resolve-msheet.mjs \
  packages/workbook-runtime/benchmarks/profiling/profile-calculation.mjs
```

## Ownership retention and churn

`ownership-workload.mjs` keeps the same 10,000-formula fanout workbook and alternates
the source value. It checks every result/stamp and dependency/index identity after
ending each transaction probe. Samples retain diagnostic numbers, never workbook
snapshots. `PROBE_HISTORY=0`, `5` or `all` controls deliberately retained history;
`PROBE_CYCLES` controls repeated workbook creation/disposal in one process.
Cumulative registrations include setup for every cycle, so lifecycle controls
perform more allocation activity than a single workbook with the same edit count.
Compare their per-cycle sequence with fresh processes rather than equating totals.

```sh
MSHEET_SOURCE_ROOT="$PWD" PROBE_INSTRUMENT=1 PROBE_OWNERSHIP=1 \
FORMULA_COUNT=10000 PROBE_STEPS=40 PROBE_CYCLES=1 PROBE_HISTORY=0 \
PROBE_COMMIT=worktree PROBE_OUTPUT=.tmp/ownership-node.json \
PROBE_PROFILE=.tmp/ownership-node.cpuprofile \
node --experimental-transform-types --disable-warning=ExperimentalWarning \
  --import ./packages/workbook-runtime/benchmarks/profiling/resolve-msheet.mjs \
  packages/workbook-runtime/benchmarks/profiling/profile-ownership.mjs

PROBE_BROWSER=webkit FORMULA_COUNT=10000 PROBE_STEPS=40 PROBE_HISTORY=0 \
PROBE_OUTPUT=.tmp/ownership-webkit.json \
bun packages/workbook-runtime/benchmarks/profiling/profile-ownership-webview.ts
```

Repeat with five/all retained handles, then four cycles of ten edits, and finally
three fresh processes of ten edits. No forced GC, outlier rejection, registry
replacement or production-source edits occur. Heap observations are allocation
and collection snapshots, not measurements of exact live ownership. Node captures
CPU/GC and V8/process heap stages. Set `PROBE_BROWSER=chrome` plus `PROBE_PROFILE`
and `PROBE_TRACE` for Chrome browser CPU, GC trace and CDP heap stages. WKWebView
uses the system JavaScriptCore engine; its Bun API has no inspector bridge, so
heap/CPU/GC fields are explicitly unavailable rather than supplied by the Bun
host process. Both browser fixtures bundle the same runtime and diagnostic hooks;
they measure browser execution of the headless transaction, not app painting.
Timers have engine-specific resolution and instrumentation overhead.

`PROBE_REGISTRY=partitioned` selects the diagnostic-only three-WeakSet prototype:
arrays, records with an own `kind` key, and other records. It retains private weak
membership and all original capture/freezing behavior. This is an experiment,
not the production registry; no source file is modified. Compare fresh processes
in P1/O1/O2/P2 order, retaining throughput and tail samples from both variants.

For a separate heap-release diagnostic, set `PROBE_COLLECT_ENDPOINTS=1` (and Node
`--expose-gc`). Only the final history-retained, history-released and disposed
heap stages force collection. This happens after all timed edits and is explicitly
marked in the output. It establishes retention/release observations, not a
production latency improvement. Chrome uses CDP collection; WKWebView has no such
bridge and cannot provide this diagnostic. Use an uncollected control for timings.

For native V8 ticks, set `PROBE_NATIVE_ONLY=1` and use `node --prof
--no-logfile-per-isolate --logfile=.tmp/ownership.v8.log ...`. This disables the
inspector CPU sampler; running both samplers loses most native ticks. Process the
log with `node --prof-process`. Native symbol resolution varies by binary; the
installed release binary does not identify the relevant V8 internal functions,
so its nearest-symbol names must not be used to establish a rehash mechanism.

For a narrowly targeted native-table diagnostic, set
`PROBE_DEBUG_REGISTRATIONS=START:END` and pass Node `--allow-natives-syntax`.
The loader prints the original private WeakSet immediately before/after those
registrations using V8 `%DebugPrint`; output is outside the call timer. This is an
engine-specific diagnostic with additional overhead, never an acceptance run.
Registration positions vary with collection and workload; the recorded short
control uses `739153:739155` with six edits. A changed backing-table pointer
establishes replacement in that run, not its exact growth/rehash mechanism or
the cause of an unrelated outlier. The partition prototype does not support this
dump.

`node .../summarize-ownership.mjs .tmp/probe.json` matches Chrome long-call timers
to CPU frames and renderer GC events using the saved user-timing clock marker.
It reports conservative clock bounds and the union of top-level MinorGC/MajorGC
intervals, avoiding nested/background-event double counting. CPU weights are
sampled wall-time attribution, not a substitute for resolved native symbols.

Run the probe boundary regressions separately from measurements:

```sh
MSHEET_SOURCE_ROOT="$PWD" PROBE_INSTRUMENT=1 PROBE_OWNERSHIP=1 \
node --experimental-transform-types --disable-warning=ExperimentalWarning \
  --import ./packages/workbook-runtime/benchmarks/profiling/resolve-msheet.mjs \
  --test packages/workbook-runtime/benchmarks/profiling/probe-boundary.test.mjs
```
