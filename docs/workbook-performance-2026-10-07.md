# Workbook performance pass — 2026-10-07

The user resumed the deferred performance work after correctness on `rust`.
This pass uses the six leads supplied against `6d97ee3d680c53b09ef293b7fb3173c396308942`
and retains the original acceptance targets, fixture dimensions and correctness
assertions. The accompanying [evidence](workbook-performance-2026-10-07.json)
records the measured source files and compiled artifacts.

## Retained implementation

- Ordinary clear carries validated rectangles and visits stored content. It reserves
  selected-area resources even for blank cells; final validation still visits selected
  blanks when rules require it. Protection, merges, spills and tables retain their
  complete-target path, and generated Pivot regions remain blocked. Metadata and
  inferred number formats survive clear; history retains immutable before/after stores.
- Merge availability inspects implicit target geometry and stored catalogs without
  constructing covered-coordinate mutation plans. Execution retains the original
  planner. Equivalence tests include existing merges, blockers and format-only cells.
- Calculation keeps deletions and replacement values in one private editor, finalizing
  only after spill stabilization. Unchanged results retain persistent roots. Literal
  effects and formula invalidation share a scan, and effect replay avoids duplicated
  owned change arrays. Direct initial literal mapping is restricted to dispatcher-proven
  empty authored bases and complete removals; first edits on format-only sheets retain
  sparse projections. Cell-input parsing caches separate policy from raw input.
- The dependency index prunes column bounds as well as row bounds. Transposed and mixed
  tests assert the same dirty sets. A 1,024-formula horizontal chain now visits 18,455
  index nodes instead of 1,049,600; the vertical fixture remains at 14,860 visits.
- Session content reads and canvas content scopes survive selection-only changes.
  Selection/editing decoration remains separate, and the existing foreground cache is
  enabled with content-aware keys. Tests cover content, editing, formula display, scale,
  fonts and layout invalidation. Shared cell values reuse multiline filtering results.
  The browser yields between a costly cold row-height scan and publication, using a
  host-supplied clock; cancellation and atomic row-height history remain covered.
- Only complete published runtime documents receive weak provenance. Autosave serializes
  those snapshots without reconstructing a workbook; arbitrary owned documents still
  undergo strict semantic validation. Native envelope encoding stays independent of
  spreadsheet semantics, and the worker remains a serializer. Formula packs are captured
  once for arbitrary-document validation. Unpublished measurement candidates, clones
  and merely frozen documents cannot take the shortcut. Save failure still leaves an
  edit committed and permits retry.

The profiles behind the extra literal/ownership changes identified repeated frozen
presence/effect records and tree construction, rather than a reason to restore the
reverted generic descriptor or last-row cache experiments. Temporary instrumentation
was removed from production source.

## Measurement method

Bun.WebView loads the production build with ephemeral storage. Samples run sequentially,
without repository builds or suites alongside them, on macOS 26.2 (25C56), arm64,
Bun 1.3.12 (700fc117), Node 24.13.1 and Vite 8.0.7. Timing is environment-dependent;
these samples establish the existing gates on this machine, not a universal latency
promise. Earlier samples with a high-CPU unrelated process were retained as contaminated
observations, rather than changing thresholds or removing workload.

The bulk fixture remains 9,989 rows × 13 fields, 9,936,616 text characters and 107,384
stored cells, with 129,857 selected positions. Exact values, clear and history are checked.
The pointer probe now supplies `isPrimary: true`; the omitted flag made earlier synthetic
pointer events non-primary and the application correctly ignored them. Keyboard and pointer
handling are now both asserted. `paintMs` measures input-to-observed-frame latency, not
isolated GPU paint. Persistence `workerMs` includes transfer/queue time, not isolated
worker CPU. Native decoding and IndexedDB restoration remain strict.

## Final acceptance results

All original bulk-edit, autosave and bundle gates pass. These are three sequential
samples from the final production build, not minima selected across attempts.

| Measurement | Sample 1 | Sample 2 | Sample 3 | Original target |
| --- | ---: | ---: | ---: | ---: |
| Paste | 943 ms | 933 ms | 965 ms | <1,000 ms |
| Clear | 300 ms | 299 ms | 305 ms | <500 ms |
| Undo clear | 178 ms | 197 ms | 179 ms | <500 ms |
| Redo clear | 42 ms | 42 ms | 43 ms | <500 ms |
| Paste main-thread gap | 140 ms | 141 ms | 142 ms | <200 ms |
| Interaction latency | 83.84 ms | 86.84 ms | 76.78 ms | <200 ms |
| Interaction handler | 1 ms | 2 ms | 2 ms | <16 ms |
| Input-to-observed-frame | 73 ms | 76 ms | 65 ms | <100 ms |
| Autosave | 709 ms | 800 ms | 738 ms | <1,500 ms |
| Autosave main-thread gap | 68 ms | 72 ms | 65 ms | <75 ms |

Each bulk sample executes 129,877 assertions, including actual keyboard and primary
pointer handling, exact values, clearing and undo/redo. Each autosave sample passes
seven assertions including strict native decoding and restoration from IndexedDB.
Initial rerun measurements were paste 1,359 ms, clear 1,191 ms and autosave 2,193 ms.
The baseline's omitted primary-pointer flag makes its interaction comparison invalid.

An earlier final-build sample missed paste at 1,071 ms; its complete log and metrics
are retained in the evidence. The final three passing samples followed completed
browser suites and ran without large tool outputs alongside them. Paste and autosave
main-thread gap have limited headroom: the passing samples do not establish a
worst-case guarantee under arbitrary desktop load. No fixture, assertion or limit
was reduced to obtain these passes.

| Bundle measurement | Final | Original ceiling |
| --- | ---: | ---: |
| Total JavaScript | 3,602,377 bytes | 4,300,000 bytes |
| Total JavaScript gzip | 934,133 bytes | 1,107,950 bytes |
| Largest JavaScript | 1,465,799 bytes | 1,650,000 bytes |
| Largest JavaScript gzip | 387,597 bytes | 400,000 bytes |
| Largest CSS | 58,121 bytes | 75,000 bytes |

Sizes use the repository budget checker's gzip method; Vite's rounded build output
uses different gzip settings. The existing Vite large-chunk warning remains.

## Correctness and release validation

The final runtime suite passes 824 files / 3,938 tests. Full affected session,
renderer, app and native-format suites pass (1,841 / 398 / 1,006 / 77 tests), plus
the final host-clock row-height checks. The root build and repository checks pass,
including package boundaries, omitted arguments, 871 reviewed parity mappings and
legacy retirement. Parity hashes changed only for reviewed helper/export changes;
existing semantic assertions and replacement ownership coverage were retained.

All 198 current compiled release cases in 12 files pass on the final build, along
with two navigation smoke cases. The release count includes current toolbar cases
beyond the historically recorded 194. Browser helpers were updated for existing
icon labels, current font/wrap controls, overflow and nested menus; exact saved
values, metadata, validation, geometry, focus and history assertions remain. The
localized temporal text probe now captures the first paint, since foreground
caching correctly removes repeated text painting after selection changes.

The final original 10,000-formula diagnostics pass their numerical guards. Chain
mean is 173.64 ms (170.86–176.86 ms); fanout mean is 474.34 ms with a 1,134.24 ms
outlier and ±35.04% relative margin. An earlier ten-sample fanout mean was 407.40 ms.
This does not establish fanout improvement or legacy 22/12 ms parity. No formula
threshold was invented. Unchanged projection-root tests establish structural sharing;
broader retained-memory attribution remains open, with no fresh heap-leak claim.

## Reproduction

Run `npm run build` and `npm run check`, then the compiled tests sequentially:

```sh
bun test apps/msheet/tests/webview/bulk-edit-performance.test.ts
bun test apps/msheet/tests/webview/persistence-performance.test.ts
npm run check:bundle-size
npm run test:webview:release
npm run bench:formula:large -- --run
```

Repeat timing tests in fresh Bun processes on an otherwise idle machine. Retained-memory
observations use `bun packages/workbook-runtime/benchmarks/retained-memory.ts`, which
starts a fresh process per population and preserves formula/history checks. Formula
and memory diagnostics have no newly invented acceptance targets.

Historical XLSX conversion/import, many-Pivot, startup and broader retained-memory
attribution leads remain in the deferred backlog. Passing these original gates does
not claim legacy formula latency or performance of every unmeasured workbook shape.
