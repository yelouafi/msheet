# Physical representation and metadata construction handoff

Continue in `/Users/yelouafi/cod/demos/msheet` with a bounded profiling and
physical-design study. The loading-checkpoint prototype failed its performance
target and was stopped. Production loading still recomputes. No further runtime
redesign or language change has been approved.

## Repository state

- Working branch: `rust`, clean at `5bb1c226` before adding this handoff.
- That commit changes only `docs/performance.md`; production runtime code remains
  at `edf82805`.
- Prototype retained locally on `codex/native-restoration-experiment`, commit
  `33417a8`. It is not merged into `rust`.
- Isolated prototype checkout: `/private/tmp/msheet-bulk-formula`, clean when the
  experiment ended. Its `.tmp` artifacts are temporary; the source branch is
  preserved in the main repository.
- Read [AGENTS.md](../AGENTS.md), [WORKFLOW.md](WORKFLOW.md) and
  [HISTORY.md](HISTORY.md) before changes. The reviewed experiment design and
  measured outcome are in [performance.md](performance.md), under
  “Native restoration experiment”.

Do not resume the earlier autonomous optimization loop, promote the rejected
checkpoint experiment, raise budgets or create per-increment reports. This
handoff was explicitly requested by the owner; keep subsequent durable findings
in the existing performance document or owning README.

## What the checkpoint experiment established

The prototype restored saved numeric results and exact actual-read traces,
recompiled existing programs, rebuilt dependency indexes and adopted the
candidate through a private one-use preparation. It preserved ordinary edits,
dependent recalculation, retained immutable snapshots, undo/redo and atomic
saving. App adoption existed only in the `restore-bench` build.

For one million formula cells, arranged as 100k rows by 10 columns, three
alternating fresh Node processes per variant measured:

| Median measurement | Full rebuild | Checkpoint restore |
| --- | ---: | ---: |
| Opening | 41.220 s | 27.256 s |
| Load peak RSS | 2.905 GB | 3.116 GB |
| Full-workflow peak RSS | 3.565 GB | 3.706 GB |
| First engine edit, not browser frame latency | 16.772 ms | 29.965 ms |
| Native serialization plus checkpoint capture and write | 27.630 s | 30.881 s |

Node v23.11.0 used the unchanged 4,345,298,944-byte heap limit. The **1.51×**
opening improvement failed the required **2×** gate. Load and full-workflow
memory passed the allowance of at most a 10% increase.

Both variants captured checkpoints when saving, so the save row does not compare
checkpoint saving with native-only saving. Capture alone cost a median of
9.787 s after rebuild and 13.161 s after restore. The initial sidecar added
6.085 MB compressed beside the 4.900 MB native file.

All six edited native outputs were byte-identical. An independent strict reopen
reported zero disagreements. The typical 100k control correctly fell back to
recomputation, around 2.7 seconds, with identical edited output. An unrelated
test job was observed during the last control pair; those samples were retained.

`verify:change`, repository checks, affected builds, independent reviews and a
compiled-browser workflow smoke passed. The challenge CLI could not initialize;
an independent narrow review substituted, without a CLI-pass claim. Full
browser timing and existing interaction/autosave performance gates remained
**incomplete** after the decisive benefit failure. Staff approved stopping.

The prototype's ordinary release build still exceeds the unchanged
total-JavaScript ceiling: 3,704,187 B against 3,700,000 B; baseline was
3,703,438 B. No ceiling or production loading policy changed.

## Current physical representation

- Cell stores already use persistent column directories, 64-row blocks,
  occupancy masks and packed payloads. Do not assume everything is an unpacked
  object per cell.
- Programs share exact structures and eligible executable templates, with
  separate coordinate and literal parameters. Eligible scalar formulas can
  reuse parsing for matching token layouts; other syntax uses the ordinary
  parser and dependency walk.
- **References are not normalized relative R1C1 programs.** They retain explicit
  coordinates and anchor flags. For example, `C2=A2*B2` and `C3=A3*B3` share a
  structure, but are not stored as one region using `=RC[-2]*RC[-1]`.
- There are no relative formula-region descriptors or whole-column batch
  evaluation.
- Dependencies have packed forward traces plus a separate reverse read index
  built from object-based balanced-tree entries.
- The remaining 27 seconds includes decoding, program construction and
  metadata/index construction. It must not be described as metadata time alone.

The working hypothesis is that less per-cell bookkeeping and fewer intermediate
representations could help. The current measurements do not establish which
physical redesign should come first, or that TypeScript itself is the limit.

## Next concrete work

1. **Account for construction cost.** Use the existing million-formula fixture
   and harness. Separate authored/result decoding, programs, evaluation stamps,
   dependency traces, reverse indexes and sealing. Measure retained memory,
   temporary allocations and time, including typed-array memory. Distinguish
   sampled estimates from exact counts, and do not add overlapping nested
   phase timings. Keep instrumentation isolated from production and run timing
   samples without concurrent builds or test suites.
2. **Design the physical layout with measured numbers.** Produce one table of
   current bytes per formula, proposed layout, construction path and plausible
   savings. Assess specialized pages, relative formula regions, compact
   dependency records/indexes and direct construction into final storage.
   Explain edits, copying affected pages, retained versions, undo and irregular
   formulas. Preserve supported coordinate domains; do not silently narrow
   coordinates to 32 bits.
3. **Apply feasibility before implementation.** Optimizing an eight-second phase
   cannot halve a 41-second opening. A proposal must cover enough combined work
   to make 2× plausible. Follow the repository workflow: staff review and owner
   approval for architectural changes before one bounded prototype. Do not
   start another autonomous tuning loop.

The immediate deliverable is a measured answer to **which allocations and
construction steps must disappear, and what replaces them**.

## Correctness constraints

Preserve immutable published versions, one atomic publisher, exact undo,
cancellation and committed edits surviving save failure. Build complete
candidates privately, publish once and preserve old versions when editing.
Do not introduce an arbitrary state-replacement API.

Native results contain semantic replay inputs, including clocks/seeds, spill
claims and retained manual Pivot snapshots. They cannot all be discarded as
redundant caches. App native opening uses recomputation; strict result agreement
is a separate contract. Do not describe every app autosave as performing a full
strict recalculation.

Keep complex formulas and realistic workflows supported. A specialized physical
layout needs a coherent representation for irregular cases; those cases must
not become new product exclusions or relaxed performance gates.

## Useful starting points

Read [the runtime README](../packages/workbook-runtime/README.md) for the existing
storage and ownership model. Relevant implementation files are:

- `packages/workbook-runtime/src/internal/formula-program-compiler.ts`
- `packages/workbook-runtime/src/internal/scalar-program-template.ts`
- `packages/workbook-runtime/src/internal/stored-formula-program.ts`
- `packages/workbook-runtime/src/internal/cell-store-root.ts`
- `packages/workbook-runtime/src/internal/read-index.ts`
- `packages/workbook-runtime/src/features/calculation.ts`

The prototype branch contains these maintained harnesses:

- `apps/msheet/tests/perf-tools/scalar-checkpoint-node.bench.ts`
- `apps/msheet/tests/webview/scalar-checkpoint-performance.bench.ts`

Inputs and raw logs remain under `.tmp` in the isolated checkout, including
`checkpoint-all-formula-1m`, `checkpoint-typical-100k` and the
`checkpoint-node-*.log` files. Compare the shipping full rebuild with checkpoint
restoration only where useful to isolate construction costs; the checkpoint
approach itself has already been rejected.
