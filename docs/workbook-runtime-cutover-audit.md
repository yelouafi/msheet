# Production cutover audit

The required outcome remains the complete execution-model replacement described
in `workbook-runtime-rewrite.md`, including consumer migration and retirement of
the legacy implementation. This audit records concrete remaining work; passing
individual feature tests does not close those gates.

## Confirmed blockers

| Requirement | Current evidence | Remaining work |
| --- | --- | --- |
| Production entry point | The default production build still initializes the legacy store. The explicit `workbook-runtime` build mode compiles and mounts the replacement without a development query; its built assets pass the release lifecycle suite. | Switch the default production entry point after consumer parity and the remaining release gates pass. |
| Defined-name scope capture | The replacement manager is connected and tested through session, DOM and Bun.WebView. `name.rename` preserves formula and validation-list captures with explicit qualification, including lexical bindings. Charts and hyperlinks retain explicit scope even without a workbook name. Formula captures without a workbook label now use `[0]!Name`, including cross-sheet moves; native reload, exact history and XLSX round trips are tested. | Include these semantics in the full requirement-to-evidence matrix and production release coverage. |
| Legacy retirement | The parser-based inventory in `workbook-legacy-retirement.md` classifies direct imports and manifests. App/session/native/XLSX dependencies remain; interaction and replacement runtime use development dependencies. Generic workbook-IO now has no engine dependency and requires an explicit adapter document type. | Verify and migrate the remaining production/session consumers and preserve legacy file migration before removing the old implementation; direct-import inventory does not prove bundle reachability or parity. |
| Production file/persistence flow | The dedicated replacement production build passes startup, native import/download, XLSX download/import, worker calculation/autosave, IndexedDB reload, save failure/retry, legacy golden-save migration with recovery-record preservation, and corrupt-save preservation. | Expand release coverage to the remaining supported semantics and recovery variants, then verify these flows after the default entry-point cutover. |
| Asynchronous Pivot lifecycle | The standalone executor/worker transport carries allocation limits and usage. The replacement runtime now accepts a trusted `pivotComputationExecutor`, retained after load/import. Commands compose shared resumable plans through Pivot authoring, slicers, structural edits, retained sheet copies, batches, automatic refresh and final candidate settling. Non-Pivot commands keep their original queue turn. Runtime tests verify delayed creation, stale completion, cancellation on history restore, rollback and exact history; source/definition ownership and bounded completion have focused tests. Runtime/session disposal now cancels pending work and rejects queued mutations while retaining readable snapshots. A real Bun.WebView worker test verifies replacement-session automatic refresh, bounded requests and exact undo/redo (no fallback). The replacement workspace selects a per-session worker pool; persistence disposes the previous pool only after a successful replacement, and the pool cancels queued/active/fallback jobs and terminates idle workers. A mounted-app browser test verifies real worker replies and fresh workers after replacement. A session pending-command read model exposes Cancel calculation; tests prove cancellation preserves history, unblocks queued edits, ignores delayed replies and leaves the app usable. | Explicit refresh now re-prepares against current report owners and reuses matching validated computation inputs. Complete other authored-command interleavings, session commit attribution and scale verification, including persistence costs. |
| Clipboard interoperability | Actual macOS/WebKit rich clipboard transfer now passes between replacement pages and in both directions with the legacy app, including context-menu paste. Compatibility limits and evidence are recorded in `workbook-clipboard-interoperability.md`. | Complete ordinary external-text paste with the Mac unlocked; retain explicit limits for newer semantics the legacy format cannot represent. |
| Scale/performance | Correctness-checked benchmarks cover dense storage, a 10,000-formula incremental/full comparison, and 10,000-cell dense/tall/wide/sparse public-runtime workloads with structural moves, row insertion, sparse reads, export/reload and 100 retained undo/redo versions. Dimensions, timings and memory are recorded in the benchmark README and raw JSON. | Repeated formula-heavy structural workloads now pass at 1,000, 10,000 and 50,000 formulas (three samples each). Add table/Pivot/chart workloads and resolve production-browser responsiveness before closing the gate. |
| Full parity evidence | `workbook-runtime-requirements.md` now maps all thirteen gates and captures a 58-file/871-declaration legacy baseline. The async case review found and fixed unrelated-edit refresh rejection. The complete case-level parity review is still open. | Map existing behavior and tests to the replacement and resolve missing or indirect evidence. |
| Formula-pack hydration | The runtime queues trusted `setFormulaFunctionPacks` installation, rebuilding formulas and settling derived owners before one publication. Each immutable state retains its own host environment, including exact history. Session installation captures host definitions before queueing and follows the same submission order as edits and undo. Tests cover original hydration declarations, localized persisted canonical formulas, stale/canceled work, limits, volatile inputs, spills, host-input capture, observer commands, session history and active formula assistance. Native loading deliberately requires packs matching retained results. The replacement mount continues to preload its full preset before session creation. | Include these runtime/session lifecycle checks in the final consumer audit; hosts changing functions on an existing session must use its method. |

The Pivot worker opts into immutable dataset inputs. Runtime-owned field/record
captures key a weak cache of deeply frozen domain copies, including spreadsheet
error instances. Executors that do not opt in still receive detached mutable
copies. Tests prove unchanged captures share identity, changed fields/records
do not, and each reuse retains command allocation accounting. A real browser
test now refreshes two Pivots sharing a source, verifies dataset omission on the
second request, and verifies a source edit uses a new dataset. Cancellation,
worker replacement and exact undo/redo still pass. This closes redundant dataset transfer within the exercised shared-source refresh.
Explicit refresh additionally retains a command-local cache of validated computations
for owner-checked re-preparation; other authored async commands remain strict-base.

## Completed cell-shift path

The replacement supports atomic `range.shiftCells`, session selection commands,
lane-aware validation and selection receipts, all four UI directions, exact
history, persisted formula histories and owner/reference projection. Runtime,
session, DOM and Bun.WebView tests exercise these layers. This closes the
cell-shift implementation path; it does not establish the other cutover gates.

## Next sequence

The canonical formula dialect follow-up removes repeated host-locale lookup from
explicit-separator tokenization and makes runtime calculation, name and validation
readers independent of the host locale. Three sequential 10,000-formula samples
reduce median overlapping-move time from 1343 ms to 998 ms, with full benchmark
assertions enabled. Row insertion still takes about 1330 ms synchronously. This
does not close browser responsiveness; measurements and limits are recorded in
the runtime benchmark README.

Canonical reference translation also had a host-locale dependency: a copied
`SUM(A1,1.5)` could retain `A1` after relocation on a comma-decimal host. The
shared translator now explicitly reads canonical text, and replacement-runtime
sheet/name rename and deletion callers supply that dialect. Regression coverage
checks copied values and references, owner rewrites, permanent deletion errors,
exact history and JSON reconstruction under a simulated German host locale.

Formula calculation has a resumable plan with checkpoints in program compilation
and top-level cell evaluation. Sparse dependency indexing, range scans and
explicit-stack dependency traversal also yield without replaying references or
edge-budget charges; abandoning a plan stops that work. Dependency observation
finalization and reverse-read-index updates also yield, including after every
formula has evaluated and before the candidate is published. Calculation-state preparation, direct dispatcher
branches, axis edits, ordinary writes and range moves now propagate those
checkpoints. Axis preparation also delegates resumable cell relocation,
hyperlink scanning and cell-formula reference rewriting across worksheets.
Cancellation is covered before any formula evaluation, followed by retry, exact
history and reload checks. Copy/paste/fill, sorting, table resizing, sheet copy/deletion, name
renaming, outline edits and Pivot result installation now also delegate through
those plans. The remaining direct inline calculation entry is document
reconstruction; synchronous wrappers remain available for focused internal tests.
A trusted host scheduler receives no workbook data or publication
authority. The replacement workspace installs one per opened session; inline
consumers and document reconstruction still drain the same plan synchronously.

Runtime tests cover one final publication, exact history, cancellation during a
never-settling host pause, late completion, scheduler failure and stale rejection
after an independent authored edit. Persistence tests verify scheduler recreation
and cancellation when replacing a session. Bun.WebView processes timer tasks
during recalculation, row insertion, range moves, bulk formula writes, copying,
fill and sorting over 4,000 formulas, without partial publication and with exact
undo/redo. Scheduled command tests also cover sheet lifecycle and name changes,
late batch-validation failure, and cancellation after Pivot computation but
before installation of its 400 dependent formula results.

The host requests task boundaries after approximately 8 ms between checkpoints;
this is not a maximum blocking-time guarantee. Synchronous preprocessing,
dependency-input projection and array sorting, individual expensive formula evaluation, ownership
copying and structural preprocessing still require bounded execution. The full
responsiveness and production release gates remain open. Timer-gap instrumentation
now includes the initial and final execution segments, excluding undo/redo. A
single 4,000-formula browser run before dependency checkpoints measured maximum
gaps of 69–124 ms across commands; a run afterward measured 71–134 ms. These
samples do not establish an improvement or a latency bound. Raw results are in
`packages/workbook-runtime/benchmarks/scheduling-gaps-2026-09-08.json`; set
`MSHEET_REPORT_SCHEDULING=1` when running the scheduled-calculation webview test
to print execution duration and maximum task gaps. Segment measurements then
identified 60–126 ms after the last checkpoint. With dependency-finalization
checkpoints, a subsequent run measured final segments of 12–35 ms, with overall
maximum task gaps of 23–104 ms. These are single diagnostic samples; structural
preprocessing and storage sealing remain synchronous, and latency is unbounded.
The raw file retains both runs and defines the measured segments. After adding
structural scan checkpoints, another sample measured a 59 ms maximum task gap
for row insertion (previous sample: 104 ms). Other commands still reached 114 ms.
Cell-store finalization now has a resumable path used by calculation and the
structural cell stages. It revokes editor writes when requested, including before
the first resume, and abandons without changing retained source stores. A further
sample measured final segments of 8–11 ms, but maximum task gaps elsewhere still
reached 129 ms. Numeric-tree batching within a row or the final row index, change
reconciliation, metadata/table preparation and input projection remain synchronous;
this does not close the responsiveness gate. These timing samples are diagnostic
and do not establish a controlled performance comparison.

Run `npm --workspace @msheet/app run test:webview:runtime-release` to build the
replacement with production optimization into `.tmp/workbook-runtime-dist` and
run its standalone Bun.WebView release suite. The test server serves only the
compiled index and assets; no Vite development/source-module route is available.
Four tests with 35 assertions pass, including native/Pivot worker assets loaded
from the bundle. Native download and reload preserve exact documents. Independent
XLSX import and legacy migration comparisons preserve authored data and calculated
values while excluding newly captured clock/random evaluation inputs; subsequent
native persistence is checked exactly. Both normal and replacement builds and
boundary checks pass. The default production build remains legacy, and legacy
source/manifests remain for compatibility and the default application. The
replacement app and worker bundles now exclude rendered legacy workbook modules.

A native export benchmark now verifies the Pivot sum and exact document round
trips for 1,000 and 10,000 source rows. Three post-warmup 10,000-row samples take
582–618 ms synchronously, compared with 20–23 ms for JSON/UTF-8 encoding alone.
The measured difference includes full reload validation and ownership work, not
only Pivot aggregation. Details and raw measurements are in
`packages/msheet-format/benchmarks/`. Persistence responsiveness remains open.

The replacement workspace now sends autosave documents to a dedicated native
export worker using the app's full formula preset and default limits. The worker
retains complete adapter validation and byte limits; arbitrary import/export
adapter behavior is unchanged. Persistence coalesces superseded exports and
serializes backend writes, exposes failures for retry, and finishes captured saves
after workspace disposal. Each export worker terminates on success, rejection,
transport failure or timeout. Tests cover these outcomes and real mounted-app
worker cleanup. A 10,000-row browser sample round-trips exactly while processing
134 timer ticks during an 827 ms export; dispatch/structured cloning costs 37 ms.
This is development-browser evidence, not a production responsiveness guarantee.
Snapshot capture, transfer costs, repeated larger workloads and worker reuse
remain to be addressed. The complete app suite passes 713 tests; build and
boundary checks pass.

The current repository-wide run completed successfully: all builds and package
tests passed, including 2,348 runtime, 1,429 session, 76 interaction and 681 app
tests. The corrected 10,000-formula benchmark also completed with its assertions
enabled; its limited workload and measurements are recorded in the benchmark
README. The production release browser suite and remaining scale workloads have
not been established by these checks.

1. Complete the replacement asynchronous Pivot lifecycle and full parity audit; migrate remaining production imports and user-facing features.
2. Complete the required performance and interoperability evidence, then test
   the production entry point and persistence migration before switching it.
3. Retire legacy consumers and implementation, and rerun all completion gates
   against the resulting production application.

## Named-range manager foundations

`WorkbookSnapshot.definedNameValue` evaluates an exact stored identity on a
retained version, so a worksheet-local name cannot hide the workbook name in the
manager. Results are owned scalar data or collection/function classifications;
calculation resources are bounded and no publication occurs. The session's
`getWorkbookNamedRangeManagerReadModel` supplies scopes, references, comments,
values, table ownership and editing availability, with an explicit unavailable
value flag for exhausted read resources.

The latest runtime suite passes 2,387 tests, formula-language passes 133 tests,
and the latest session and app runs pass 1,445 and 691 tests respectively.
Core (88), legacy workbook (1,123), native format (69) and workbook-XLSX (116)
tests also pass. The full repository build and boundary checks pass. These foundations
are connected to the replacement dialog. Atomic `name.rename` now rewrites matching references by resolved scope,
including retained formula bindings, hyperlinks, validation lists and chart
sources. Caller-dependent name formulas retain separate historical programs;
the namespace at the edit is stored with the transform and validated on load.

The command preserves global references through local or lexical name captures
using the configured workbook qualifier or the standard current-workbook index
`[0]!Name`. Charts and hyperlinks retain explicit name scope. The manager's
mutation and browser flows are connected and verified.

The manager now has `WorkbookSession.dispatchNamedRangeCommand` for creation,
updates, exact-identity navigation, table renaming and atomic bulk deletion.
Mutations capture the submitted workbook revision; stale queued edits fail
without overwriting newer work. A dedicated `name.setComment` command preserves
caller-bound formula history during metadata edits and composes atomically with
rename. The replacement dialog now shares the existing presentation with the legacy
manager, uses explicit display-language strings, disables duplicate submissions,
and rejects stale open drafts using their captured revision. Session owns
restoring picker selections after worksheet deletion or grid shrinkage.

DOM coverage includes legacy behavior, replacement creation/rename/deletion,
French labels, range picking, stale drafts and subsequent edits after deletion.
Bun.WebView verifies creation, rename, scoped names, navigation, deletion, exact
history and reload. The rendered dialog was inspected at 1200×850.

Formula name renames now use the captured destination namespace as well as the
source namespace. They qualify renamed global references shadowed by local
names, preserve existing global uses when a local rename introduces that spelling,
and avoid capturing LAMBDA/LET bindings. Harmless overlap is allowed. These
transforms persist and replay through name history. Formula captures without a workbook label use the current-workbook prefix;
failed preparation publishes nothing.

Validation lists that need qualification now capture their original source in
the existing rule formula bindings before rename. Tests cover both a renamed
global source and a local rename that would capture an existing global source,
including exact undo/redo, reload, later sheet/name renames and row insertion.
Preparation replays validation bindings even when all covered cells are blank,
so explicit current-workbook qualification is exercised before later input.

Ordinary conditional-format bindings also replay during rename preparation,
including rules over empty cells. Regression tests reproduced latent captures and now verify correct qualification
with and without a workbook label. Reload tests preserve both conditional-format
results and caller-dependent defined-name values.

Dormant Pivot measure rules now preflight name-renaming history as well. Tests
cover removing a measure, renaming its formula dependency, exact history,
reload, row insertion, cell insertion and restoring the measure with unchanged
formatting. A separate placement-only reader validates and updates rule anchors
without requiring a formula registry; this fixes reload and structural edits
after a valid Pivot formula name rename.

Named chart sources can now retain an explicit workbook or worksheet scope.
Omitted scope preserves the existing worksheet-first lookup. Renames preserve
the original identity, including a global source shadowed by a new local name,
without requiring formula qualification. Readers, source lifecycle checks,
sheet copying, the chart editor catalog and highlights honor the stored scope.
Native reload and exact history retain it; deleting the target detaches the
source rather than falling back to a different name. Shared domain normalization
and legacy chart reads also preserve the optional scope during coexistence.

Runtime XLSX export resolves a single-area named chart source to its actual
current cell range and reports that the defined-name binding is not preserved.
The round-trip test distinguishes a global value of 4 from a local value of 9.
This is an explicit adapter approximation, not lossless named-chart export.

Named hyperlinks also retain explicit scope through rename, copying and native
reload. Navigation and metadata-only edits preserve the target; deleting a
scoped target leaves an unavailable link rather than falling back to another
name. Legacy authoring and activation honor the same optional scope. Runtime
and legacy XLSX export report the loss when converting scoped named hyperlinks
to current ranges; unresolved scoped destinations are omitted with a warning.

The byte-level native round trip also exposed optional literal caches being
added on reload for annotation-only cells. Reconstruction now leaves those blank
cells sparse while rebuilding nonempty literal values required by later formulas.
Formula/spill results remain independently verified. A regression omits a
nonempty literal cache, then verifies restored values, a newly authored dependent
formula and subsequent recalculation; native annotation round trips stay exact.

Legacy native versions 0 and 1 have explicit scoped-reference migration coverage:
legacy-authored charts and hyperlinks retain their workbook target despite a
same-named local definition, survive subsequent global/local renames, and
re-export exactly through native v2. Malformed scope objects reject on import.
This verifies the adapter path; production-route migration remains a separate
cutover requirement.

Defined-name rewriting no longer copies/scans the whole token array for every
reference. It locates tokens by ordered source position and restricts searches
to the AST name span. A wide-formula regression covers repeated qualifier/name
spellings, escaped qualifiers, lexical bindings, strings and source whitespace.
The correctness-checked benchmark in `packages/formula-language/benchmarks/`
records 10,000-reference name rewrites improving from 1,668 ms to 91 ms locally,
and qualifier rewrites from 345 ms to 7 ms. This removes a quadratic lookup path;
it does not close the broader performance gate or the unqualified global-name
capture gap.


### Current-workbook name scope

The shared tokenizer and name resolver understand `[0]!Name` as an explicit
workbook-scoped name. The standalone `[0]` remains a structured column reference;
external workbook indexes are not resolved as the current workbook. Rename and
cross-sheet move preparation use this qualifier when a global reference would
otherwise bind to a local name or lexical variable without a usable workbook label.
This needs no document-schema change. Native formula histories replay the same
syntax after reload; XLSX export/import preserves the expression and its value.
The grammar follows [Microsoft's workbook-index definition](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0)
and [current-workbook index zero clarification](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/a469e5f5-a102-49bd-9642-8a8e8aaf1623).

Verification: 88 core, 209 formula, 134 formula-language, 2,444 runtime and 117
workbook-XLSX tests pass through their workspace scripts. Relevant package builds
and repository checks pass. This closes the missing-workbook-label capture gap;
production default cutover, full parity evidence and legacy retirement remain open.


### Formula structural scale

The correctness-checked public benchmark `bench:formula-structure` now covers
three fresh-process samples each at 1,000, 10,000 and 50,000 formulas, including
movement, row insertion, incremental edits, exact reload and exact history. It
found a real default-limit rejection at 10,000 formulas. Move preparation now
reserves expansion per address token after bounding input scans, rather than
multiplying every input character by worst-case qualification size. Limits stay
unchanged; input and expansion exhaustion still have regression coverage.

All nine samples pass. At 50,000 formulas, moves take 7.28–7.32 seconds and row
insertion 8.50–8.72 seconds on the local synchronous runtime. These durations
leave browser responsiveness open. Raw results and measurement limits are in
`packages/workbook-runtime/benchmarks/README.md`. All 2,446 runtime tests,
runtime builds and repository checks pass after this change.


### Explicit refresh re-preparation

An unrelated gridline edit previously made an outstanding `pivot.refresh` fail
as stale. The private coordinator can now request fresh preparation from the
trusted dispatcher; publication still requires the exact new base. Explicit
refresh allows this only while its report identities, source bindings and target
result revisions remain applicable. It preserves current placement and other
edits, rejects a competing refresh of the same report, and does not resurrect
removed reports.

A bounded, command-local cache retains only validated computations. Input records,
fields, normalized definition and locale must match; refreshed source metadata
is always attached anew. Changed inputs recompute. Comparisons and reused work
charge the same cumulative command budget across attempts. Placement, dependent
formulas, filters, validation and publication are prepared again on current data.

Runtime regressions cover unrelated edits, changed source values, independent and
competing refreshes, moves/renames/deletion, cancellation, exact history/reload and
resource exhaustion. The four-test Bun.WebView worker suite passes with 25
assertions, including a real-worker refresh that preserves an intervening edit
without a second computation. This does not relax the session's serial command
queue or enable re-preparation for other authored async commands; those remaining
requirements are explicit in `workbook-runtime-requirements.md`.

Validation after this audit: runtime 2,457 tests, session 1,448, app 713 and
legacy workbook 1,120 pass. Runtime/session builds, the app production build,
repository boundary checks and whitespace checks pass. The real-worker suite
passes four tests with 25 assertions. These checks validate the current changes;
they do not complete the remaining case mapping or production cutover.


### Session attribution for background refresh (2026-09-08)

The public runtime now exposes `submit(command)` with an opaque identity and a
result promise. Command commits preserve that identity through latest-base
re-preparation; existing `execute` behavior is unchanged. Session publication
uses the identity to retrieve the originating captured intent instead of one
global executing command. Pending intent entries are removed on settlement.

The session queue now releases after dispatching explicit raw or semantic Pivot
refresh. Ordinary edits can commit while its worker is held. History follows
publication order, and undo can cancel the pending refresh. Regression coverage
also holds a separate automatic-refresh editor calculation while the explicit
refresh publishes, verifying that the unrelated draft is not completed. That
authored calculation still rejects its stale base; broader authored-command
re-preparation remains open. This does not close the async or cutover gate.

Validation: all 2,460 runtime tests (421 files), 1,452 session tests (166 files),
and 713 app tests (82 files) pass. Runtime including parity, session, and app
TypeScript/production builds pass, as do `npm run check` and `git diff --check`.
The real-worker WebView file passes all four tests and 25 assertions; the
intervening-edit refresh scenario uses the session and retains exactly two
worker requests/responses. The app build retains its existing chunk-size warning.


### Cell edits across calculation-only publication (2026-09-08)

The previously recorded overlapping editor limitation is now resolved when the
intervening publication changes only calculated state. A suspended `cells.write`
checks authored root identity, worksheet identity, and identity counters before
re-preparing against the latest version. This compares shared roots with bounded
charges; it does not traverse cell storage or diff a workbook. Authored changes,
including geometry, names, settings, or rules, still reject safely.

The initial plan checks the supplied expected revision. A retry transfers that
expectation only after proving the authored roots unchanged, and prepares current
generated regions, formulas, validation, and Pivot placement again. Every attempt
shares one budget and timestamp. Matching validated worker calculations can be
reused, with their full logical resource charges retained. No stale candidate is
published. This currently applies to standalone cell writes; batches and other
authored command families still require their own concurrency migration.

New runtime coverage verifies exact latest-base history and JSON reload, stale
initial revision rejection, intervening worksheet/settings/cell changes, and
cumulative resource exhaustion. The session overlap regression now requires the
foreground draft to remain during refresh and close only after its own successful
commit. A real-worker regression checks the same interleaving, value 30 in the
source and generated result, two history entries, exact undo/redo, and four worker
executions total (two creations, explicit refresh, cell edit).

Validation: 2,467 runtime tests (422 files), 1,452 session tests (166 files),
713 app tests (82 files), and five real-worker browser tests (27 assertions) pass.
The final runtime/parity build passes after fixing a test value-narrowing error;
session and app builds pass. Boundary checks and diff checks pass. The worker
reuse fixture now gives sibling reports distinct captions so it continues to
exercise dataset reuse even though identical complete calculations are cached.


### Shared authored-command re-preparation (2026-09-08)

`prepare-authored-command-background.ts` replaces the cell-write-only helper. All
commands with suspended Pivot work now use the same calculation-only retry rule,
resource budget, timestamp and validated computation cache. Initial synchronous
commands still finish without background work. Runtime regression cases cover
report creation, definition edits, slicer selection, sheet duplication and a
batch with refresh followed by a revision-checked edit. Each successful case
checks latest-base publication, retained command identity, exact undo/redo,
reload, and no repeated worker calculation.

Batch members after the first suspension may not yet have passed validation.
Their revision expectations must match the original base before being transferred
to the latest revision; an originally future expectation cannot become valid by
waiting. Batched explicit refresh also checks the original target result revision
to prevent a second refresh after another command has already refreshed it.
Both rejection paths have regression coverage and publish nothing.

This closes the calculation-only overlap restriction for the exercised command
families, not the complete async gate. Intervening authored changes still reject
conservatively, and session foreground command order remains serialized except
for explicit refresh. Full legacy interleaving parity remains open.

Validation: full runtime (2,474 tests), session (1,452 tests), and app (713 tests)
suites pass, as do all five worker browser tests (27 assertions). An additional
malformed later batch member regression passes in the final focused 23-test
async suite; invalid input remains a normal rejection during retry. Final
runtime/parity, session, app builds and boundary/diff checks pass. No production
cutover or legacy retirement is claimed by these checks.


### Profiled shared-core performance improvement (2026-09-08)

A full-workload Bun CPU profile identified ownership copying and repeated native
number-formatter construction as major costs. `ownData` now bypasses traversal
allocation for scalars/already-owned roots and assigns captured values into fresh
null-prototype records before freezing. Descriptor inspection, alias/cycle checks,
array handling and caller isolation remain intact. Numeric separators cache
explicit locale keys before formatter construction, with a 64-key cap; default
and untyped locale inputs still use native resolution.

Sequential three-sample comparisons at 10,000 formulas reduce median initial
write by 27.5%, move by 5.2%, insertion by 8.4%, and reload by 13.1%. All nine
final 1,000/10,000/50,000-formula samples pass values, formula rewriting, retained
snapshots, JSON reload and exact history checks. Raw before/ownership-only/final
samples are retained in `benchmarks/core-performance-2026-09-08.json`. The profile
includes untimed benchmark assertions and does not isolate structural commands.

At 50,000 formulas, moves remain 6.71–6.86 seconds and insertion 7.70–7.86 seconds.
These improvements do not close browser responsiveness, memory isolation, or
table/Pivot/chart scale requirements.

Validation: the repository's full `npm test` command passes, including all
package builds, boundary checks, and 9,569 tests across 36 package suites. The
five real-worker browser tests pass with 27 assertions. Final diff checks pass.
The new core cases include special-key/descriptor ownership, sparse array
isolation, scalar rejection, explicit-locale reuse, cache eviction, numbering
systems, overrides, omitted-locale resolution and invalid null/locale behavior.


### Combined table/Pivot/chart scale (2026-09-08)

`benchmarks/table-pivot-chart.ts` adds repeated integrated scale coverage through
25,000 records / 100,004 occupied source cells, with calculated table columns,
manual Pivot refresh, ordinary and Pivot charts, sorting, row insertion, JSON
reload and exact four-step history. Every table value/formula/chart point and
Pivot aggregate is checked. All nine default samples and a separate 4,000-bucket
report sample pass under default limits. Raw data and timing/memory caveats are
retained in the benchmark directory.

The first run found a document-shape mismatch after insertion: structural table
projection added `showTotals: undefined` when the field was absent. It now retains
omission. Focused public-runtime regressions verify row/column insertion, exact
JSON reload and history; an unaffected table also retains its original identity.

The measurements do not close production performance: full chart projection at
25,000 records takes a median 1.27 seconds, refresh 2.75 seconds, sorting 3.56
seconds and row insertion 5.39 seconds. Retained-memory isolation and outliers in
edit/history latency remain to be investigated.

Validation: runtime tests (2,477), session tests (1,452), and workbook-XLSX adapter
tests (117) pass, along with the runtime/parity build, boundary checks and diff
checks. The Bun benchmark executes all ten recorded workloads successfully. A
standalone TypeScript check of the host benchmark is not configured: the repo has
no Node host type declarations for its `node:assert`/`node:child_process` imports;
the headless package build remains separate from these Bun benchmark scripts.


### Chart-read allocation reduction (2026-09-08)

Chart matrix planning now coalesces adjacent selected axes into exact rectangles
instead of creating a one-cell reference for every source cell. Tests check the
exact selected-cell multiset for gapped, reordered and repeated axes; existing
chart tests continue to verify visibility, retained snapshots and resource limits.
No bounding rectangle is used across gaps.

Matrix/vector visibility with no exclusion requests now shares owned input after
validating alignment, source positions and complete coordinates. Raw inputs remain
owned and isolated, and low-budget reads still reject. Three-process comparisons
reduce median 10,000-row chart reads from 491.90 to 307.44 ms. The integrated
25,000-record table/Pivot/chart workload passes all assertions after the change;
its table-chart read takes 829.50 ms in one sample. Raw samples and methodology
are retained in the benchmark directory. Production responsiveness remains open.

Validation: 2,483 runtime, 1,452 session, 486 renderer and 713 app tests pass
(5,134 total), along with runtime/parity, renderer and app builds. The new fixed
chart-read benchmark passes its standalone TypeScript check and Bun execution.
Ordinary-chart browser tests (two) and the PivotChart browser test (one) pass;
they use separate server lifecycles because the shared harness closes its server
between files. The ordinary-chart screenshot was inspected. Boundary and diff
checks pass. These checks preserve the current migration scope; no cutover or
complete responsiveness claim is made.

### Case-level annotation parity evidence

The notes/hyperlinks legacy suites now have six reviewed mappings in
`workbook-runtime-parity-evidence.json`, backed by public command sequences in
`annotation-legacy-parity.test.ts`. Each successful mutation checks detached JSON
loading and exact history. A fingerprint checker, included in `npm run check`,
invalidates stale mappings and reports the remaining 865 baseline declarations.
Its `--require-complete` mode fails until every obligation is mapped; this is
still an open cutover gate. Full runtime validation passes 2,489 tests, runtime
and parity builds pass, and checker fault tests pass. No production cutover or
legacy retirement is implied by these six mappings.

### Retained manual definition data and concurrent definition edits

Case-level review of the legacy async suite reproduced four failures: manual
report definition edits read live data instead of the published capture (both
synchronous and executor paths), and pending definition edits rejected independent
report edits and manual source-cell edits. Definition-only calculation now retains
each manual report's own source snapshot/revision. It does not implicitly refresh
that data, including in batches. Explicit refresh still consumes current data.
Operation-local retained-result identities protect final settling and source
revision stamping; later replacement of the result invalidates those identities.

Direct asynchronous definition commands validate report definition, source binding,
retained capture, result revision and locale before preparing against a newer
version. They preserve unrelated edits, rename/move changes and exact publication
history, but reject competing definition/refresh/deletion/locale changes. Placement
is checked on the current candidate. The session exposes the same behavior for raw
and semantic definition commands without holding up foreground cell edits.

`async-pivot-definition-parity.test.ts` has 15 passing cases covering these paths,
per-report caches for shared sources, batch retention versus explicit refresh,
new placement collisions, and atomic definition/result publication. The seeded
lifecycle model now distinguishes manual definition calculation from refresh; its
three seeds still check mixed commands, formula values, reload and exact history.
Four legacy async declarations are now mapped in the checked evidence file,
bringing reviewed mappings to 10/871 (861 still open).

Final verification: 2,504 runtime tests, 1,454 session tests and 713 app tests pass.
Runtime/parity, session and production app builds pass, as do repository checks
and whitespace validation. All six real-browser Pivot worker tests pass, including
a held semantic definition edit with a foreground source-cell edit, retained result,
JSON loading and exact history; only creation and definition computation reach the
worker. Other authored async command families, full parity, production responsiveness,
default cutover and legacy retirement remain open.

### Slicer cache and asynchronous ownership parity

Manual slicer selections, connection changes and removals now recalculate the
published per-report data rather than silently refreshing current worksheet data.
The same path handles removing a slicer's host sheet. Shared definition-calculation
preparation centralizes capture retention and exact-result hints through final
settling and source revision stamping. Automatic reports still follow live data.
A direct legacy-runtime probe corroborated the changed-source selection/removal
behavior before the corresponding replacement assertions were updated.

Pending selection commands re-prepare after unrelated edits only when the initiating
slicer semantics and every connected report's definition/capture/revision remain
current. Deletion, reconnection and competing definitions reject without partial
publication. Both raw and semantic list selections can run in the session background;
actual publication order remains the history order. Partial-computation cancellation
and host failure recovery are tested; legacy per-report error-display parity is
still open because host failures currently reject the command promise.

Four more async baseline declarations have checked mappings (14/871 total, 857 open).
Validation passes 2,514 runtime tests, 1,456 session tests, 713 app tests and all seven
real-worker browser checks. Runtime/parity, session and production app builds pass.
The worker check verifies the public semantic selection command during a source
edit, retained output, reload and exact undo/redo with no repeated computation.
Remaining async families, full parity, responsiveness, production cutover and legacy
retirement are still open.

### Individual command cancellation

Public submission tickets now cancel their own queued or pending command without
canceling other work. The coordinator tracks live submission identities, revokes
publication before host cancellation, follows replacement computations, and retires
cancellation authority before notifying publication observers. A cleared relay
prevents the settled cancellation callback from retaining the coordinator.

Nine cases cover queued commands, independent pending work, late unsafe delivery,
reentrant initial/re-preparation cancellation, replacement tasks, publication
observers, disposal and public Pivot reload/history. The partial slicer batch now
uses its own ticket; its existing legacy evidence mapping also cites the independent
concurrent Pivot test. No new per-report cancellation UI is claimed.

Validation passes the full runtime suite (2,521 tests before two final reentrant
cases were added), all 19 final cancellation/slicer tests, 1,456 session tests and
713 app tests. Runtime/parity, session and app builds pass; the evidence checker
still reports 14 reviewed baseline cases and 857 open. Other async parity, scale,
production cutover and retirement requirements remain open.

### Threaded-comment parity evidence

All three legacy threaded-comment declarations now have reviewed replacement
mappings. Explicit normalization uses the independent core utility and preserves
canonical identities/timestamps, reply parentage, resolved state and mentions.
Public annotation tests reject missing participants, reversed parent order,
invalid mention bounds and impossible dates without publication. JSON document
loading, row insertion/deletion, single publication and exact undo/redo preserve
the thread with its owning cell.

The legacy test titled “native persistence” only uses a JSON round-trip helper;
this mapping proves that format-neutral boundary, not native adapter transport.
Strict document loading remains separate from normalization and does not prune
imported participants. The evidence checker now reports 21/871 reviewed cases;
850 cases and the wider consumer/cutover gates remain open.

### History-boundary parity evidence

Eleven declarations from the legacy snapshot-restore and history-checkpoint
suites now have reviewed mappings to seven public-runtime tests. Raw cell/range
restoration is deliberately absent: caller-supplied snapshot shapes cannot grant
history authority. Forged and foreign handles preserve the published version,
formula results and subscriber-driven persistence; exact undo/redo does not
reevaluate formulas. Loading owns nested cells and sheet order, resumes sparse
sheet identities and rejects invalid documents before exposing a runtime.

The same review covers one-commit formatting/border/conditional-format clearing
with validation retained, and validation transfer from an empty source range
across sheets with destination grid growth and captured-coordinate ownership.
Mappings explicitly record API changes and the scope of each legacy fixture.
The evidence checker reports 32/871 reviewed declarations, with 839 still open.

### Sheet-key and dependency parity evidence

Nine legacy sheet-key declarations now have reviewed mappings. The shared core
key utility retains its last-separator and malformed-key behavior. Separate
public-runtime tests verify actual propagation for worksheet names containing
`!`: repeated source edits, range dependencies, qualified chains, renaming into
and out of such a name, shrinking spills and edits after JSON reload. This
coverage does not require the replacement runtime to retain the old dependency
key representation. The evidence checker reports 41/871 reviewed declarations;
830 remain open.

### Repeated-qualified range parity correction

Review of legacy partial-lane rewriting exposed a real mismatch: the replacement
coordinate rewriter rejected mixed-sheet endpoint pairs, preventing otherwise
valid structural edits. It now preserves the whole mixed-sheet expression and
continues rewriting neighboring valid references. It still rejects unproven
dynamic reference ranges. Case-variant repeated qualifiers on the same sheet
continue to form a single range, preserving reversed endpoint direction.

Formula-language tests verify that neither mixed-sheet endpoint reaches the
coordinate mapper. Public runtime regressions cover row insertion and fixed-grid
cell insertion, one publication, exact history and JSON reload. Three legacy
declarations now have reviewed evidence, including all three mixed-sheet parameter
values. The separate legacy structural invalidation and partial-lane predicates were
reviewed next, as recorded below. Reviewed coverage is 44/871; 827 cases remain open.

### Surviving cell-formula shift safety

The remaining four repeated-qualified-range declarations exposed six unsafe
command outcomes: two fixed-grid insertions invalidated boundary references,
and four deletions accepted formula rectangles that only partly occupied the
shift lane. Preparation of surviving cell formulas now rejects those cases
before publication. Pre-existing errors and mixed-sheet expressions do not count
as new reference loss, and deleting the affected formula owner remains allowed.

Thirteen focused cases cover the legacy parameter values, rejection atomicity,
allowed exact/unaffected references, history and deletion of the owner itself.
The checks use the shared reference traversal, including qualifier spelling and
case handling. This review covers cell formulas; independent names, dormant table
formulas and rule binding owners still require their respective parity review.
The evidence checker reports 48/871 reviewed declarations, with 823 still open.

### Stored table-formula shift safety

Cell-shift table projection now checks stored calculated-column, custom-total and
formula-override references before rewriting them. This includes hidden totals
that have no current cell instance. Boundary invalidation and partial delete
ranges reject atomically; an exact hidden reference is rewritten and evaluates
correctly when totals are shown after JSON reload. Removing the column that owns
an unsafe dormant formula remains allowed. Formula-name and rule-binding owner
review remains open; this does not establish whole-workbook preflight parity.

### Absolute formula-name shift safety

Unused caller-independent formula names now receive the same boundary-loss and
partial-delete reference checks before cell-shift rewriting. Two public-command
regressions reproduced previously committed unsafe edits; both now reject with
the original snapshot and no publication. A safe absolute reference retains its
value on first use after exact undo/redo and JSON reload. Names with per-caller
bindings continue to use their historical reference instances; validating only
their display formula would be incorrect. Relative/bound names, rectangular
name targets and rule-binding owner safety still need review. This change does
not close the complete parity or production-cutover gates.

### Rectangular name-target shift safety

Rectangular names now reject insertion overflow even when only part of their
target intersects the shifted lane, and reject affected partial-lane deletion.
Six public-command regressions across both axes reproduced unsafe commits before
the fix. Contained deletion can shrink or remove the target, with exact history
and a persistent `#REF!` marker after whole-target removal and JSON reload.
Partial insertion without overflow retains the existing bounding-coverage
semantics. Relative/bound formula names and rule-binding owner safety remain
separate open reviews.

### Constant rule-formula shift safety

Conditional-format and validation formula slots now preflight surviving bindings
whose formula text is provably constant across their covered cells. The check
resolves prior binding history before validating references, so dormant rules
receive the same boundary-loss and partial-delete checks as stored cell formulas.
Public regressions cover both rule types before and after binding history, and
allow deletion of the complete rule owner. A billion-cell constant rule is checked
within a small read/allocation budget. The existing coverage oracle now uses a
reference-free predicate to isolate geometry from reference-loss rejection.
The text-constancy proof is shared with move preflight. Variable formula programs
still require exact instance safety review; this is not whole-rule parity.

### Sheet-rename reference review

The conditional-format rename baseline now has a reviewed public-command mapping:
quoted source-sheet names rewrite exactly, with exact undo/redo. The table test
also verifies stored calculated formulas, hidden custom totals, existing cell
formulas and values, JSON reload, rename history, and formulas in newly resized
rows. Its explicit `table.setColumnFormula` and `table.resizeRows` commands do not
prove the legacy ordinary-edit behavior that inferred a calculated column and
expanded a table on adjacent typing. The replacement session's `commitEdit`
currently submits a plain `cells.write`; Tab navigation has a separate resize
path. Ordinary-edit inference/expansion remains a consumer-parity gap, so that
legacy declaration was left open at that point (49/871 reviewed). The ordinary-edit
path below now closes this particular gap.

### Ordinary table editing

The session editor now submits `cells.edit`, an atomic ordinary-edit command.
Raw `cells.write` retains explicit write/override semantics. The command parses
the input first, checks adjacent table growth, and infers a canonical calculated
column from the edited row. Matching templates preserve other row overrides;
new templates reset them; fully overridden columns release their template.
Growth fills calculated followers and retains the triggering literal edit as an
override. Placement collisions decline implicit growth while preserving the
ordinary input. Protected cells retain their existing permission checks, and
protected-sheet edits do not infer writes to locked peers.

Runtime/session tests cover relative and localized formulas, new columns and
rows, exact history and reload, gap/diagonal/empty edits, merge collisions,
stale drafts, protection, final validation rollback, and cancellation during
scheduled inference. A mounted Bun.WebView test enters formulas, observes
propagation and row growth, undoes/redoes, reloads, and grows another row. The
two sheet-rename baseline cases now both have reviewed mappings (50/871).
This restores ordinary editor commits; bulk paste, fill and replace operations
still need their own table-inference/expansion parity review. Production default
cutover and the remaining execution-model gates remain open.

### Grouped text-paste table behavior

Text paste now submits `cells.editMany`; ordinary `cells.edit` delegates to the
same grouped preparation. The complete canonical input set determines one final
template per edited column, using the last formula in paste order and retaining
pasted literals as overrides. All growth candidates use the original table
footprints, then extend only through contiguous populated rows/columns. Diagonal
targets alone do not create growth. Both-axis growth can admit a corner formula
after its row and column have independently qualified.

Three session regressions reproduced the missing behavior before the fix.
Tests cover mixed formulas/literals, multi-row and multi-column growth, exact
history, row gaps, both-axis growth, final validation after template inference,
and atomic rejection when preparation exceeds its budget. The mounted browser
flow also pastes two new rows and observes the final inferred template in both
existing and new rows. Rich clipboard paste, fill and replace still require
their own review; this does not establish whole-input-path parity.

### Table-aware Find and Replace

Replace One and Replace All now use grouped ordinary edits, preserving calculated
templates and adjacent growth. Regression tests cover one matched formula
updating its column and future rows, replacement of every formula by literals
releasing the template, and an adjacent replacement growing the table with exact
history. These three cases failed before the routing change.

A further cross-sheet regression showed that a later captured formula write
could restore an old structured reference after an earlier header rename. The
session now stages ordinary replacements before existing table-header writes,
so header reference rewriting applies to final replacement text. Case-sensitive
matches, replacement text containing the search text, values and exact history
are covered. The browser flow replaces table formulas and then types a new row
to verify the updated template. Rich clipboard and fill behavior remain open;
the broader production-cutover gates are unchanged.

### Table-aware fill and autofill

Fill and autofill now settle table growth and calculated-column inference after
canonical cell transfer. Growth restores the transferred authored records before
inference, retaining literal overrides and formatting without parsing display
text again. Only successful series targets participate; unchanged authored fill
targets still participate in inference. Formula precedence follows fill order,
independent of which destination cells were previously occupied.

Three runtime regressions failed before this change: a copied formula did not
establish a template or grow the table, a literal fill retained a stale template,
and a stopped series did not expand the table through its actual destinations.
Additional tests cover autofill formatting, existing identical formulas,
precedence, cancellation, final-batch validation rejection, and exact session
history. The shared range-table settlement currently serves fill/autofill only;
rich clipboard transfer still requires its own feature and binding review.
Production cutover and the remaining parity gates are still open.

### Table-aware rich range copy and paste

`range.copy` and captured `range.paste` now settle table growth and column
inference from final canonical records. Multi-region paste defers that settlement
until all regions and shared rule bindings are installed, so an earlier pasted
literal remains an override when a later region introduces a column formula.
Its preparation now yields through the common scheduler, including final table
inference, and cancellation publishes none of the provisional regions.

Two session regressions failed before this change. Runtime coverage also checks
copied text/formatting, translated formulas, combined conditional-format bindings,
and scheduled multi-region cancellation/retry. The mounted browser copies two
table rows through clipboard events, pastes them below the table, then types a
further row and observes the calculated follower. Runtime/session suites, builds,
repository checks and the browser flow pass. This does not establish cut/move or
Paste Special table parity; multi-region header/reference interactions also need
separate review. Production-cutover gates remain open.

### Atomic multi-region header settlement

Multi-region paste now stages all canonical cell/grid/metadata writes before one
header-normalization and structured-reference rewrite. A regression reproduced
an earlier header rename followed by a captured formula restoring the old column
name. Both region orders now preserve the final formula, calculated value,
combined conditional-format bindings, and exact undo/redo; header swaps are also
covered. The final authored settlement uses the original cell/grid baseline so
dependency deltas and named-range grid growth remain coherent.

Ownership checks use the union of destination rectangles against the original
spill footprint. Two separate pasted regions can replace a complete spill in
either order; a gap in coverage rejects the entire command without publication.
This is necessary when cell settlement is deferred, rather than depending on
intermediate recalculation to erase a spill before the next region is checked.
Cut/move, Paste Special table behavior, and broader cutover gates remain open.

### Table-aware Paste Special content modes

Paste Special values/formulas now run table settlement using the cell
participant's actual affected coordinates after skip-blanks, tiling, transpose,
and arithmetic have been resolved. Canonical records remain intact through
expansion. Identical pasted formulas can establish a calculated template;
arithmetic/value replacement of every formula releases the old template.
Formatting, validation, and column-width modes retain their separate paths.

Three regressions failed before the change: missing formula inference, stale
templates after value replacement, and missing adjacent growth. Tests also cover
skipped blank row gaps, arithmetic results, unchanged formula inputs, retained
destination formatting, format-only noninterference, validation rollback, and a
session paste using captured values after its source has changed, with exact
history. Cut/move table behavior and the broader cutover gates remain open.

### Table-aware cut/move destinations

Legacy `moveRangeBundle` writes its destination through `writeRangeFill`, so
ordinary table destination growth and calculated-column inference apply after
reference movement. The replacement move now settles those same destination
cells after its workbook-wide reference rewrite. Only coordinates inside the
actual destination footprint participate; automatic rewrites elsewhere do not
become user column edits. Source cuts intersecting tables remain rejected, as in
the legacy guard.

Two regressions failed before the fix: moving a value/formula row below a table
did not expand/infer, and moving literals over an entire calculated column left
a stale template. Coverage includes external reference movement, exact history,
single publication, table-source rejection, and session cut-clipboard completion
versus rejection. A transferred rejecting validation rule preserves source,
clipboard, history, and table state together. Broader parity evidence and
production-cutover gates remain open.

### Reviewed table-expansion parity cases

Six original `SpreadsheetEngine.test.ts` declarations now have manually reviewed
replacement assertion mappings: whitespace-only input, grouped two-axis growth
with calculated followers and filters, row/column gaps, filter reapplication,
input below totals, and total alignment during column growth. The new tests
retain the original fixtures and check every relevant output assertion. Evidence
fingerprints cover their local helpers and the totals materializer where its
representation differs.

The modular runtime fixture explicitly loads the full formula preset to match
legacy built-in function availability. Generated totals use the qualified
`SalesData[Amount]` reference rather than implicit `[Amount]`; the two affected
mappings record this formula-text difference explicitly as an API migration.
The reviewed count is 56/871, leaving 815 declarations unreviewed. These cases do
not close the whole table gate or authorize production cutover.

### Calculated-column lifecycle and content clearing

Porting the complete legacy calculated-column lifecycle reproduced a stale
calculated definition after `cells.clearContent` cleared every body cell. Clear
now settles table column edits after preserving the requested formatting, using
all cleared coordinates; partial clears remain blank overrides and full clears
release the definition. This also applies through Clear All, while inference
never creates table growth from a clear operation.

The mapped lifecycle retains every original assertion for structured/relative
formulas, initial values, adjacent growth, a blank override, worksheet-row
insertion moving that override, replacement of the matching formula, and final
definition removal. It adds exact history for the final clear. Separate tests
cover both formatting policies, lack of revived formulas on later growth, and
validation rollback. The reviewed evidence count is 57/871; 814 declarations and
the remaining cutover gates are still open.

### Adjacent growth and structural totals parity

Two further original declarations now have complete reviewed assertion mappings:
adjacent input/paste growth through an automatically named column, manual override
and outside corner; and body-row insertion/deletion with totals and active
filters. The latter verifies aggregate values 40/80/40, all filtered-row maps,
total locations and blank inserted cells. Its worksheet splice translation and
qualified generated total formula are documented explicitly. The reviewed count
is 59/871, with 812 declarations still open.

The next inspected legacy cases expose an implementation gap: the replacement
command surface has no table or ordinary-range Remove Duplicates operation.
Legacy removal preserves outside cells while compacting selected rows, carrying
formulas/metadata and updating table totals/filters. This requires implementation
and focused parity evidence before cutover; current table editing coverage does
not satisfy it.

## Completed Remove Duplicates authoring path

Range and table duplicate removal are connected through atomic runtime commands,
revision-checked session descriptors and the replacement workspace dialog.
Receipts carry actual row counts and compacted ranges into atomic session
selection/history handling. Formula translation, table overrides and filtered
totals, batch validation, cancellation and browser persistence have focused
coverage. Two legacy fixtures now have reviewed parity mappings; 810 other
baseline obligations remain unmapped. Default production entry and legacy
retirement remain unchanged and open.

## Targeted table-column controls

Replacement table controls now expose revision-checked column insertion and
deletion. The workbook command includes boundary insertions in the target table,
projects the full worksheet edit, retains calculated columns/filters/totals and
rejects deleting the last column. Runtime, session, DOM and Bun.WebView checks
cover the connected path. Four additional sorting/column fixtures have reviewed
legacy mappings (67/871 reviewed; 804 open). Default production cutover remains
unproven.

## Table resize filter cleanup

Column shrink now removes the table filter definition when its last criterion
and sort leave the table, matching legacy resize behavior. A surviving sort is
retained even when its criteria become empty. Public runtime tests verify restored
row visibility and exact undo/redo. Separate resize-batch cases reject overlap
and out-of-grid geometry without publishing the earlier column narrowing.

The two legacy declarations now have reviewed mappings: 69/871 reviewed, 802 open.
All 2,695 runtime tests, runtime build and repository checks passed at that stage.
The targeted body-row insertion gap identified there is addressed below.
Production cutover and legacy retirement remain open.

## Targeted table-body row editing

`table.spliceRows` now inserts or deletes whole worksheet rows using body-relative
indices, with explicit expansion of the target table at both insertion boundaries.
Headers and totals are excluded from deletions. Deletion counts clamp to the
remaining body; empty bodies retain their header or total row and can grow again.
Headerless tables without totals must retain one row. Definition protection still
applies when worksheet structural permissions allow row edits.

Session descriptors capture revision and body position, reject stale/queued or
editing-state submissions, and supply enabled row controls to React. Tab at the
last body cell now uses the same command; edit-and-Tab batches remain atomic.
The table popup scrolls within shorter browser windows.

Coverage includes calculated followers, filtered rows, totals, outside formulas,
headerless leading insertion, empty-body regrowth, exact history, JSON loading,
session revisions, DOM controls and browser deletion/undo/persisted reload. The
two previously mapped row-edit fixtures now use the targeted command and retain
all original assertions; reviewed coverage remains 69/871 (802 open). Validation
passed 2,701 runtime tests, 1,490 session tests, the focused UI/parity tests,
Bun.WebView, runtime and replacement-app builds, and repository checks.

## Table persistence and structural formula evidence

Five more legacy declarations now have reviewed mappings (74/871 reviewed,
797 open). The table metadata case checks detached committed snapshots, filtering,
rename/undo, stable column definitions and JSON reload. An app integration test
also reopens the actual native persistence owner after each saved phase and
verifies exact restoration after undo, including the absence of persisted session
history. Persistence remains host-owned.

The formula fixtures preserve all original assertions for a leading row insert,
French-input canonical formulas across row insertion/deletion, and quoting a
renamed sheet in dependent formulas. French vocabulary is configured through
`functionLanguage` separately from locale and decimal separators. These cases
required no production fixes. All 2,706 runtime tests, the native host integration
test, runtime/app builds and repository checks pass.

## Literal editor safety and dependent-name evidence

Explicit literal text now receives editor quoting when it resembles a formula,
number, date, boolean or leading apostrophe. Auto-parsed editor writes consume
one leading quote as syntax while retaining the actual string value. Snapshot
editor reads also protect older/native literal records, including records without
optional source metadata, without mutating the saved document. Core, session,
DOM and Bun.WebView checks cover editor commit and persisted reload.

Three more legacy declarations have reviewed mappings: named-range changes in
chart/formula sources, imported table templates/totals and conditional formats,
and frozen formula-like text with formatting. Public chart reads separate authored
source metadata from resolved samples; the mapping checks both from one version.
Coverage is 77/871 reviewed, 794 open. All 2,724 runtime tests, 1,491 session tests,
focused DOM tests, browser checks, builds and repository checks pass.

The final legacy row-insert conditional-format declaration is now mapped.
Bound rules expose current formulas while retaining their per-cell programs
through unrelated edits. Structural, lifecycle, move, sort and copy follow-ups
and their verification are recorded in `workbook-runtime-rewrite.md`.

## Validation formula-anchor parity

Four original validation declarations now have reviewed mappings: partial
clearing, structural/name/sheet rewrites, formula-defined names, and deletion of
the anchor row. The rewrite case reproduced stale condition text and anchors;
structural projection and owner-aware lifecycle rewriting now update operand
labels and their slot keys together while preserving program history.

Session regressions verify custom and numeric message edits over nonuniform
programs, exact undo/redo, and coincident deleted-reference operands that remain
distinct through editing, reload and another structural edit. New coverage uses
the current displayed template, while surviving cells retain their programs.
The full runtime/session suites pass (2,736 and 1,511 tests), as do runtime/parity
type checks, repository checks and the replacement production build.
Reviewed parity is 82/871, leaving 789 declarations and the other cutover gates open.
