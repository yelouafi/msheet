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
not change ownership, freezing or production code. The other supported shapes match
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
