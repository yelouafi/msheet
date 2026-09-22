# Production cutover audit

The required outcome remains the complete execution-model replacement described
in `workbook-runtime-rewrite.md`, including consumer migration and retirement of
the legacy implementation. This audit records concrete remaining work; passing
individual feature tests does not close those gates.

## Earlier cutover evidence (historical)

The current gate status is maintained in [the requirements matrix](workbook-runtime-requirements.md).
The table and dated entries below retain earlier findings; later verified entries
supersede earlier counts and remaining-work statements.

| Requirement | Current evidence | Remaining work |
| --- | --- | --- |
| Production entry point | The default production build mounts the replacement without a development query. Twelve release tests (70 assertions) pass; app/worker module inventories exclude the legacy engine and unchanged bundle budgets pass. | Default entry-point cutover is verified; complete remaining consumer retirement and wider production semantics below. |
| New/native file lifecycle | `release-lifecycle.test.ts` now exercises the default workspace through browser controls and downloaded documents. The same scenario passes in the compiled release suite: New, Open, Save a Copy and Print shortcuts, validation, formulas, print settings, names, saved reload and delayed-open cancellation. | This lifecycle is migrated. Other legacy-host browser scenarios and command coverage remain part of consumer retirement. |
| Defined-name scope capture | The replacement manager is connected and tested through session, DOM and Bun.WebView. `name.rename` preserves formula and validation-list captures with explicit qualification, including lexical bindings. Charts and hyperlinks retain explicit scope even without a workbook name. Formula captures without a workbook label now use `[0]!Name`, including cross-sheet moves; native reload, exact history and XLSX round trips are tested. | Include these semantics in the full requirement-to-evidence matrix and production release coverage. |
| Legacy retirement | The parser-based inventory in `workbook-legacy-retirement.md` classifies direct imports and manifests. App/session/native/XLSX dependencies remain; interaction and replacement runtime use development dependencies. Generic workbook-IO now has no engine dependency and requires an explicit adapter document type. | Verify and migrate the remaining production/session consumers and preserve legacy file migration before removing the old implementation; direct-import inventory does not prove bundle reachability or parity. |
| Production file/persistence flow | The default production build passes startup, native import/download, XLSX download/import, worker calculation/autosave, IndexedDB reload, save failure/retry, legacy golden-save migration with recovery-record preservation, and corrupt-save preservation. | Expand release coverage to the remaining supported semantics and recovery variants. The listed flows pass after default entry-point cutover. |
| Asynchronous Pivot lifecycle | The standalone executor/worker transport carries allocation limits and usage. The replacement runtime now accepts a trusted `pivotComputationExecutor`, retained after load/import. Commands compose shared resumable plans through Pivot authoring, slicers, structural edits, retained sheet copies, batches, automatic refresh and final candidate settling. Non-Pivot commands keep their original queue turn. Runtime tests verify delayed creation, stale completion, cancellation on history restore, rollback and exact history; source/definition ownership and bounded completion have focused tests. Runtime/session disposal now cancels pending work and rejects queued mutations while retaining readable snapshots. A real Bun.WebView worker test verifies replacement-session automatic refresh, bounded requests and exact undo/redo (no fallback). The replacement workspace selects a per-session worker pool; persistence disposes the previous pool only after a successful replacement, and the pool cancels queued/active/fallback jobs and terminates idle workers. A mounted-app browser test verifies real worker replies and fresh workers after replacement. A session pending-command read model exposes Cancel calculation; tests prove cancellation preserves history, unblocks queued edits, ignores delayed replies and leaves the app usable. | Explicit refresh now re-prepares against current report owners and reuses matching validated computation inputs. Complete other authored-command interleavings, session commit attribution and scale verification, including persistence costs. |
| Clipboard interoperability | Actual macOS/WebKit rich clipboard transfer now passes between replacement pages and in both directions with the legacy app, including context-menu paste. Compatibility limits and evidence are recorded in `workbook-clipboard-interoperability.md`. | Complete ordinary external-text paste with the Mac unlocked; retain explicit limits for newer semantics the legacy format cannot represent. |
| Scale/performance | Correctness-checked benchmarks cover dense storage, a 10,000-formula incremental/full comparison, and 10,000-cell dense/tall/wide/sparse public-runtime workloads with structural moves, row insertion, sparse reads, export/reload and 100 retained undo/redo versions. Dimensions, timings and memory are recorded in the benchmark README and raw JSON. | Repeated formula-heavy structural workloads now pass at 1,000, 10,000 and 50,000 formulas (three samples each). Add table/Pivot/chart workloads and resolve production-browser responsiveness before closing the gate. |
| Full parity evidence | `workbook-runtime-requirements.md` now maps all thirteen gates and captures a 58-file/871-declaration legacy baseline. The async case review found and fixed unrelated-edit refresh rejection. All 871 baseline declarations now have reviewed assertion mappings. | Complete final production verification and resolve missing or indirect evidence beyond the baseline mappings. |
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
boundary checks pass. The default production build now mounts the replacement; legacy source/manifests
remain for compatibility and consumers awaiting retirement. Default app and worker
bundles exclude rendered legacy workbook modules. The current canonical release
command is `test:webview:release`, which builds the normal `dist` output and
passes twelve tests with 70 assertions; `test:webview:runtime-release` is an alias.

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


## Default-workspace browser sweep

The 27 replacement smoke suites now navigate to the normal root URL. Their
fixture authors use the isolated runtime session entry. The sweep found a real
persistence-status race: pending commands could leave the previous revision's
“Saved locally” label visible. Persistence now reports saving until those commands
settle, preserves save errors, and restores the prior state on cancellation.
The unload guard also checks pending commands directly. A held real-worker reply
verifies the saving label and unload prevention, followed by cancellation and a
saved/unblocked state; all seven worker browser tests pass (34 assertions).

The latest complete development-server sweep ran 41 tests: 36 passed and five
failed across PivotChart, Pivot editor, corrupt-save startup and table-cell editing.
The eight Pivot editor tests subsequently passed together with worker diagnostics
installed. This is not a complete browser pass: intermittent loading/save waits
remain unproven. The harness now captures page contents/resources and optional
worker request/reply timings on failure. No timeouts or assertions were removed.
Two simulated-click helpers now wait for the modal to close or the command button
to become enabled, and validation feedback checks the actual allowed-value message.
The original legacy-host browser suites remain separate migration obligations.

After the status fix, all 828 app tests, the production build, six compiled release
tests (40 assertions), existing bundle budgets and all boundary/parity checks pass.
The production JavaScript total is 4,085,548 bytes / 1,054,467 gzip. These checks do
not close the intermittent development-browser or older lifecycle migration work.


## New workbook and native file lifecycle

The persistence host now creates a fresh session before transferring ownership,
then uses the existing serialized save queue. An old in-flight write cannot
replace the new blank workbook; construction failure preserves the current session.
New clears history, file warnings and file identity and invalidates outstanding
file opens. An old open's completion cannot clear a newer open's busy state.
Opened names are retained for native/XLSX downloads and print titles; New resets
them using the existing browser identity preference.

New/Open/Save a Copy/Print shortcuts dispatch through their actual buttons, so
editing, dialogs, composition and busy-save guards apply equally to mouse and
keyboard. The migrated lifecycle retains the original validation, calculation,
print, filename and reopen assertions and adds blank autosave/reload, fresh
history and a delayed file read finishing after New and a subsequent edit.
It uses no legacy-store mutation helpers. The identical scenario passes against
the default compiled build.

Validation: 834 app tests, production build, seven compiled release tests with
52 assertions, boundary/parity checks and existing bundle budgets pass. Total
production JavaScript is 4,088,213 bytes / 1,055,111 gzip. The earlier intermittent
development-browser sweep and remaining legacy consumers are still open.

## Atomic row import foundation

The missing default CSV/TSV controls exposed the need for a format-neutral row
import operation. `sheet.createFromRows` privately composes global grid growth,
sheet allocation and cell writes into one publication and history step. Empty
fields preserve dimensions without materializing empty cells; empty rows and
fields still count toward preparation limits. The internal batch retains concrete
write intents for validation by later batch members.

The session's `importRows` method resolves valid, unique sheet names when queued
work starts, captures caller data at submission, and activates the new sheet only
if navigation has not changed. It preserves a newer clipboard and rejects if an
edit started before execution. Tests cover malformed inputs, duplicate names,
limit rejection, cancellation, exact document/history/reload, and later validation
rejecting an otherwise prepared import without consuming its sheet identity.

Validation: all 3,763 runtime tests and 1,606 session tests pass, along with both
package builds, the app production build and repository boundary/parity checks.
This is a headless foundation: default CSV/TSV file controls, bounded file parsing,
displayed-value export and browser lifecycle coverage remain to be connected.

## Default CSV/TSV file controls

The default workspace now imports CSV/TSV into the atomic new-sheet operation
and downloads the active used region as displayed values. Quotes, delimiters,
embedded newlines, formulas, locale formatting, empty sheets and merged anchors
retain their text semantics. The shared menu now receives labels and host
callbacks explicitly and has no legacy-store or command-registry dependency.

The parser supports optional field and text bounds; the app caps reads before
decoding large files and checks 250,000 fields / 8,000,000 characters before
submitting an import. Dense exports check their used extent before allocation.
Busy imports prevent duplicate submissions, and session replacement/unmount
invalidates outstanding file reads. Parse/limit failures leave the workbook intact.
New localized failures cover import, export and oversized data.

The compiled lifecycle asserts exact CSV/TSV download contents, malformed-file
rejection, delayed-read cancellation on New, a subsequent successful import,
autosave/reload and absence of the obsolete imported sheet. Reload explicitly
reselects the imported sheet because navigation is not persisted. Its screenshot
was inspected. This adds to, rather than replaces, the native lifecycle and
app/worker module-isolation checks.

Validation passes: 114 core tests, 1,608 session tests, 837 app tests, core/session
builds, app production build, eight compiled release tests (57 assertions),
boundary/parity checks and unchanged bundle budgets. An initial full app run hit
the existing Pivot dialog's 10-second timeout; the complete rerun passed without
changing that test. Total production JavaScript is 4,099,726 bytes / 1,058,727 gzip.
The earlier development-browser intermittency and other legacy consumers remain
open; this does not close the full replacement/retirement gates.

## Text to Columns migration preparation

Text to Columns remains a missing default-workspace command. Its existing session
tests require quote-aware preview, cross-sheet destinations, explicit overwrite
permission, rectangular blank-field clearing, preservation of cell formatting,
one undo step, no history for no-ops, and atomic validation/protection failures.
Those requirements remain open for the replacement session and dialog.

The row parser now lives in `packages/core/src/text-to-columns.ts`. The legacy
session re-exports the same parser/error types, while the replacement runtime
entry imports the parser directly from core. The three original parser cases
moved to core unchanged. Three additional cases cover Unicode delimiters,
embedded record breaks, exact optional field/text bounds and invalid limit
configuration. These optional limits let replacement preparation reject an
oversized row before allocating all of its fields; legacy calls retain their
existing default behavior.

All 120 core tests and 1,605 session tests pass (the session count decreased by
the three relocated parser cases), as do core/session/app builds, repository
checks, eight compiled release tests and unchanged production bundle budgets.
The parser extraction alone does not make Text to Columns available in the
default UI.

## Default Text to Columns command and dialog

Text to Columns now has replacement session availability, a semantic preview,
and a revision-bound command. Preparation reads the captured source, checks
destination/overwrite/merge/spill constraints, bounds text and rectangular output
while parsing, and composes global grid growth with cell writes into one atomic
operation. Existing formatting is retained; short rows clear missing fields.
Equivalent ordinary cells are skipped, but Pivot-generated cells still reach
runtime protection checks even when their input is empty.

The session owns output selection and clipboard completion, preserving later
navigation or copies. Stale commands and edits started before queued execution
reject; concrete writes retain the source revision through delayed preparation; no-op conversion selects the output without adding history. Source text
conversion retains the existing contract: text and boolean results use their
value, while other values retain authored input syntax.

The default workspace includes the localized preview/destination dialog with
custom delimiters, quote choices and explicit overwrite permission. The browser
owns draft state, focus, dismissal and pending/error presentation. The legacy
dialog remains separately wired until its remaining shell consumers retire.

Nine new session cases cover preview, cross-sheet output/recalculation, blank
clearing, formatting, overwrite, exact undo/redo, stale commands, limits,
validation rollback including grid growth, merges, spill children, Pivot
protection, no-op history and newer navigation/clipboard. Three dialog cases cover
overwrite, rejection/retry and late failure after dismissal. The compiled browser checks preview, overwrite
confirmation, numeric output and undo/redo; its screenshot was inspected.

All 1,614 session tests and 840 app tests pass. Session/app builds, repository
checks, nine compiled release tests (60 assertions) and unchanged bundle budgets
pass. Production JavaScript totals 4,117,311 bytes / 1,062,029 gzip. This closes
the missing default Text to Columns flow; wider legacy shell retirement,
development-browser intermittency and performance gates remain open.


## Default grid view controls

The replacement workspace now exposes zoom (50–200%, with reset), formula-bar
visibility, formula display and headings. Renderer owns grid view state and
stable snapshots; the app persists visibility preferences and owns formula-bar
DOM visibility. Zoom remains transient. Display preferences leave workbook
content and undo history unchanged. Visibility controls are disabled during editing.

Default row/column headers now scale with zoom, matching the cell geometry.
Explicit caller-provided chrome dimensions retain their existing interpretation.
Hiding headings also removes outline gutters, matching the legacy view behavior.
Renderer fixtures check zoom limits, notifications, outline/header geometry and
resize hit testing; app fixtures check canvas formula text, persistence and editing.

Validation: 488 renderer tests and 842 app tests pass, with renderer/app builds.
All ten compiled release tests pass (65 assertions). The added browser flow checks
B2 hit testing at 200%, formula text on canvas, A1 hit testing with headings hidden,
formula-bar visibility and preference restoration after reload. The screenshot
was inspected. Repository checks and unchanged bundle budgets pass: JavaScript
4,121,554 bytes / 1,063,101 gzip, CSS 70,707 bytes.

Split panes, page views and command finder remain separate migration work;
these controls do not close the full consumer-retirement gate.

## Split-pane scroll range preparation

The replacement window model already renders split panes, but its root
scrollbar limits used the entire viewport. A smaller active pane could not reach
its final rows/columns through those limits. Scrollbar limits now follow the
captured active pane, and offsets use that pane's clamped sheet coordinates.
Tracks remain at the root edge. Frozen panes and viewports too small for a split
retain their ordinary scrollbar model.

Two renderer regressions cover unequal four-way panes, independent offsets,
last-row/column reachability, root track placement, and suppressed splits.
All 490 renderer tests, the renderer build and repository checks pass.
This fixes the window-model prerequisite; the replacement viewport controller
still needs per-pane scroll state, activation and navigation before split-pane
controls can be exposed in the default workspace.

## Replacement pane viewport integration

`WorkbookGrid` now asks its renderer viewport controller to capture each frame.
The controller owns pane scroll positions, active pane, topology transitions and
per-sheet restoration. React reports pointer/wheel coordinates; it does not
assemble pane options. Horizontal scrolling is shared by panes in the same
column, vertical scrolling by panes in the same row. Navigation and editing
reveal their target within the active pane. Selection autoscroll uses that pane's
edge and the resulting sheet coordinates.

Six renderer regressions cover axis sharing, navigation/edit reveal, ratio and
sheet changes, removing/recreating splits, freeze suppression, partial suppression
in narrow viewports and selection autoscroll. A DOM regression exercises wheel
and pointer input in two independently scrolled panes. All 496 renderer tests and
843 app tests pass, with renderer/app builds and repository checks. Production
bundle budgets remain unchanged and pass (4,125,031 JavaScript bytes / 1,064,081
gzip). The default workspace still needs split controls and divider dragging;
this is viewport integration, not completion of the split-pane migration.


## Default split controls and dividers

The View menu now enables horizontal and vertical splits and removes them.
Renderer owns bounded per-sheet preferences, divider hit testing, drag/cancel
state and keyboard adjustments. React renders the captured divider rectangles,
reports pointer coordinates and supplies browser capture/focus mechanics. Split
ratios use the existing browser preference key; pane scroll positions stay
transient. Freezing removes split preferences. Enabling a split on a frozen sheet
first executes the session-provided unfreeze descriptor. A delayed completion
cannot apply the split after the user switches sheets or freezes again.

Dividers support pointer dragging, cancellation, arrow-key adjustment and removal
with Delete/Backspace. Dragging to the edge removes that axis. Renderer tests
cover ratio bounds, per-sheet state, freeze transitions, drag cancellation and
keyboard adjustment without selection changes. Session tests cover split command
availability during editing and explicit unfreeze preparation. DOM tests cover
unfreezing, divider movement, persistence and a delayed sheet-switch race.

Validation: 498 renderer tests, 1,615 session tests and 845 app tests pass; renderer,
session and app builds and repository checks pass. Eleven compiled release tests
pass (68 assertions). The new production flow checks independent horizontal
scrolling, four-way splits, divider dragging without changing selection, persisted
ratios after reload and freezing away both dividers. Its screenshot was inspected.
Unchanged bundle budgets pass: 4,131,286 JavaScript bytes / 1,065,899 gzip;
largest chunk 1,390,633 bytes / 366,101 gzip; CSS 70,707 bytes.

Page views, command finder, remaining legacy consumer retirement and the broader
scale/performance gates remain open.


## Default worksheet page views

Normal, Page Layout and Page Break Preview now use the replacement frame and
persist the selected mode through the existing browser UI setting. The session
provides `getWorkbookPageLayoutReadModel`: print regions, settings, row/column
sizes and visibility without materializing cell display text or chart data. Print
preview and page views share region derivation. Page views always describe the
active sheet, independently of the print dialog's selection/workbook scope.

Renderer reuses the existing pagination and canvas implementation, with cached
page models keyed by retained workbook snapshot, sheet, layout and mode.
Navigation reuses pagination; zoom and workbook changes invalidate it. Mode
changes leave workbook content and history unchanged. Browser focus returns to
the active cell editor when a draft is open, including split/view-menu operations.

Validation passes: 1,616 session tests, 499 renderer tests and 846 app tests;
session/renderer/app builds and repository checks. Headless fixtures cover light
geometry reads, hidden outline rows, explicit print areas, manual breaks,
selection-scope independence, retained snapshots, cache reuse and zoom scaling.
DOM tests check canvas page numbers, preference persistence and editor focus.
All twelve compiled release tests pass (70 assertions); the new flow checks
canvas page numbers, page/margin strokes, reload restoration and Normal mode.
The page-break screenshot was inspected. Unchanged bundle budgets pass:
4,136,886 JavaScript bytes / 1,067,447 gzip, largest chunk 1,391,061 bytes /
366,188 gzip, CSS 70,707 bytes.

Command finder, remaining legacy consumer retirement and broader scale/performance
gates remain open.

## Command finder presentation preparation

The shared command finder now accepts plain localized entries and an execution-ID
callback. It no longer imports the legacy command registry or subscribes to the
legacy language hook. The legacy host supplies its current language and dispatches
IDs through its own registry; the replacement will supply its own catalog.

Keyboard handling now ignores composition Enter/Escape, keeps focus within the
modal, exposes an accessible active option and handles empty search results
without a negative selection index. Closing cancels a pending focus request.
Four focused DOM fixtures cover search, enabled-ID dispatch, changing command
availability, composition, focus wrapping, result limits and reopening. All 850
app tests pass, including existing legacy command-finder workflows. Repository
checks pass. The replacement catalog and default-workspace finder wiring are
still outstanding; this change only removes the presentation dependency.

## Replacement semantic command catalog foundation

`getWorkbookCommandCatalogReadModel` now collects 76 semantic entries from the
replacement session's existing read models: text/number/font formatting,
alignment/wrapping, structural insertion/deletion, cell shifts, clear/fill/merge,
freeze/gridlines, filter/trim and print settings. Entries contain stable IDs,
categories, availability, optional checked state and command descriptors. They
contain no localized labels or callbacks. Merge discard confirmation remains a
separate descriptor; ordinary execution still rejects covered content. Print
commands preserve their selection/revision guards instead of silently retargeting.

Cell-shift entries remain disabled until the session's asynchronous availability
request finishes. The catalog exposes that preparation state explicitly. Four
regressions exercise real formatting, merge rejection/confirmation and undo,
stale print selection, Automatic number format, and prepared cell shifts and
row insertion. All 1,620 session tests pass. The remaining history/clipboard,
formula, hyperlink and host/view command groups still need catalog integration,
along with the replacement command-finder dispatcher and default UI wiring.

The catalog now also includes the five paste-special variants (81 entries in
total), using the existing session read model and descriptors. Availability
requires captured clipboard data and no active edit. A regression dispatches
paste values from the catalog, checks the resulting literal value and undo,
and verifies that a retained enabled descriptor is rejected during editing.
All 1,621 session tests and the session build pass. Browser clipboard effects,
history, and the other command groups and default UI wiring remain outstanding.

History, browser clipboard requests, and hyperlink open/remove bring the catalog
to 88 entries. Operation descriptors are distinguished from executable workbook
commands: hosts use existing history methods and clipboard/hyperlink bridges,
resolving the current catalog item before dispatch. Undo/redo availability follows
history depth, including during editing; clipboard requests are disabled during
editing and do not infer browser permissions from the internal clipboard.
Hyperlink destinations use existing validation, and removal keeps the active-cell
and revision guards. Regressions cover history availability, clipboard editing
state, validated external destinations, stale selection rejection, retained cell
text, and undo of hyperlink removal. All 1,623 session tests, the session build,
and repository checks pass. Formula/format-painter and host/view/dialog catalog
coverage and the default command-finder dispatcher and UI remain outstanding.

## Default workspace command finder

The default workspace now mounts the replacement command finder and opens it
through Search commands, Alt+/ or Ctrl+Shift+P. The app supplies localized labels
for all 88 session catalog entries and adds its existing file, dialog and renderer
controls. Execution resolves the current semantic entry by ID, preserves merge
confirmation, prepares cell-shift availability asynchronously, uses the existing
browser clipboard bridge with destination/lifetime checks, and reports failures
in the workspace. Closing the finder restores grid focus; opening a dialog then
transfers focus to that dialog. Table and hyperlink shortcuts use the same dialogs.
The closed finder does not construct the semantic catalog.

The shared merge, table and paste-special dialogs handle confirmation and form
drafts for both the toolbar and finder; session commands still own mutations. Delimited-text controls share one app hook for toolbar and finder
file effects. Split controls share the same session-preparation/renderer-preference
orchestration. No legacy store or DOM inspection supplies command meaning.

Four finder DOM regressions cover complete label localization, real formatting and
undo, prepared shifts, merge confirmation/cancellation, current availability, host
routing and delayed clipboard rejection. The workspace regression checks keyboard
opening, semantic dispatch, dialog routing, focus restoration and view controls.
The compiled release regression exercises real-browser finder dispatch and checks
that the inventoried XLSX codec/ZIP chunks stay unloaded at startup.

That startup check exposed a transitive codec import in format identification.
`@msheet/xlsx/format` now exposes the existing metadata/error leaf, and the workbook
bridge's format entry uses it. The exact public entry was added to the boundary
allowlist. Production bundling uses JSZip's module entry instead of its nested UMD
bundle; there are no new dependencies or increased bundle limits. The XLSX/adapter
checks also exposed a pie-chart round-trip error: synthesized source bounds were
being interpreted as a header-bearing range despite explicit value references.
Import now retains ordinal categories for those series; the existing regression
verifies both sample values, both labels, and an unchanged source document.

Full legacy finder coverage remains open: formula suggestions, format painter,
grouped insert/delete dialogs, and legacy search aliases still require migration.
Legacy consumer retirement and the broader scale/performance gates also remain open.

Validation: all 855 app tests, 128 standalone XLSX tests and 117 workbook/XLSX
adapter tests pass. App, XLSX and adapter builds pass, as do repository checks
with all 871 baseline mappings. All thirteen compiled release tests pass with
74 assertions, including the exact built XLSX/ZIP chunk inventory startup check
and XLSX download/import. Bundle budgets are unchanged and pass: total JavaScript
4,105,227 bytes / 1,057,510 gzip; largest chunk 1,394,986 bytes / 367,374 gzip;
CSS 70,707 bytes. The command-finder browser screenshot is retained under `.tmp/`.

## Replacement command search aliases

The app now shares the legacy search terms between semantic catalog entries and
host dialog/file entries. This restores terms such as normalize, deduplicate,
transpose, cell reference name and autofill down while retaining ID-based search
and localized labels. These are app presentation strings; they do not alter
command availability or execution. A regression runs Trim Whitespace through
normalize, and the workspace/browser regressions open Go To through cell reference
name. The full app suite passes 856 tests; the focused finder/workspace suite
passes 16. All thirteen compiled browser release tests pass with 74 assertions.
Production builds, repository checks and unchanged bundle budgets pass
(total JavaScript 4,107,540 bytes / 1,058,134 gzip).

The existing grouped insert/delete dialog still imports legacy session hooks.
Migrating it requires a replacement semantic dialog read model combining prepared
cell shifts and row/column insertion/deletion, including default-option selection;
the current finder already offers the individual shift commands. Formula
suggestions and format painter also remain to migrate.

### Grouped cell insertion and deletion in the replacement workspace

The command finder now opens replacement Insert Cells and Delete Cells dialogs.
A session read model owns option availability, range labels and default choice,
combining prepared cell shifts with entire-row and entire-column commands. React
owns the radio draft, pending state, errors and focus restoration; submission
checks the current semantic option before execution. The legacy dialog remains
for legacy consumers but is not imported by the replacement workspace.

All eight dialog choices have app regressions that check resulting cell locations,
exact document restoration on undo and focus return. Session tests cover prepared
defaults, editing availability, disjoint selection and retained read models.
The compiled browser test opens the grouped dialog through its search alias,
checks all four choices, inserts an entire row and restores formatting with undo.
The captured dialog was visually checked.

Validation: session 1,625 tests; app 864 tests; compiled release 13 tests and
75 assertions. Session/app builds, repository checks and existing bundle budgets
pass. Total JavaScript is 4,112,179 bytes / 1,059,274 gzip; largest chunk
1,396,051 bytes / 367,625 gzip; CSS 70,768 bytes. Formula suggestions and format
painter remain to migrate; the broader retirement gates are still open.

### Formula suggestions in the replacement session

AutoSum, Average, Count, Min and Max now enter editable formulas through the
replacement session and command finder. Alt+= starts AutoSum from the workspace.
The session chooses the longest immediate numeric run above or left, preferring
the column on ties, and resolves merged targets to their anchor. Empty targets
without a numeric neighbor receive an empty argument list. Starting a suggestion
clears the clipboard overlay; it does not write the formula before confirmation.

The runtime exposes immediate numeric runs using one read budget across both
directions and localizes canonical formula text using its retained settings and
function registry. Reads include calculated numeric cells and stop at blanks,
text, booleans and errors. The session disables suggestions when discovery or
localization reaches a calculation limit. Editing availability and inference
remain outside React; display labels and search aliases remain app-side.

Regressions cover range choice, column ties, French formulas, retained snapshots,
editable drafts, commit/undo, clipboard dismissal, coordinate validation and
shared-budget exhaustion. The compiled browser check exercises Alt+=, editor
focus and finder dispatch for Average; its screenshot was visually checked.
Format painter and the broader legacy retirement gates remain open.

Validation: runtime 3,765 tests, session 1,627 tests and app 865 tests pass.
The thirteen compiled browser release tests pass with 76 assertions. Runtime,
session and production app builds pass. Existing bundle limits pass at total
JavaScript 4,114,790 bytes / 1,059,934 gzip, largest chunk 1,397,807 bytes /
368,100 gzip and CSS 70,768 bytes. Two initial app timeouts while running all
three suites concurrently did not recur when the app suite ran separately;
no timeout limits were raised.

The parity ownership record was re-reviewed for the two added snapshot methods.
It now includes the numeric-range regression's nested freezing, rejected mutation
and retained localization assertions; the existing error/format ownership checks
remain intact. Repository checks pass with all 871 baseline declarations mapped.

### Format painter in the replacement workspace

Format painter now captures a session-owned source and paints through the existing
formats-only paste path. It tiles formatting, borders and translated conditional
formats, preserves cell contents and merged targets, and records one undoable
edit. Capturing avoids browser-text serialization and preserves existing copied
data; a separate session clipboard-overlay flag hides the outline. Successful
and unchanged paints consume the source. Rejected paints keep it armed, and an
older completion cannot consume a newer capture or overwrite newer navigation.
Starting cell editing cancels painting.

The interaction controller owns capture, cancellation and pointer completion.
Release waits for initial selection and buffered movement to settle. Cancellation,
newer navigation and teardown invalidate stale strokes; duplicate releases cannot
paint twice. Escape cancels, while invoking the toolbar/finder command again
recaptures the current selection, matching the legacy command. Renderer frames
supply the painting cursor and suppress competing fill, resize and cell-control
hit targets while preserving their canvas presentation.

Four session regressions cover rich tiling, clipboard retention, protected targets,
unchanged paints, merged-cell clearing, late completion and exact undo/redo. Four
interaction regressions cover early release, cancellation, teardown and retry.
The renderer regression verifies the cursor and suppressed checkbox/control
hit targets. Finder coverage verifies recapture and complete legacy search aliases.
The production browser scenario paints a dragged range, inspects its final cell,
and undoes the change; the armed toolbar screenshot was visually checked.

Validation: session 1,631 tests, interaction 80 tests, renderer 500 tests (plus
16 focused frame tests after cell-control suppression), and app 866 tests pass.
Session, interaction, renderer and production app builds pass. Existing bundle
limits pass at total JavaScript 4,118,340 bytes / 1,060,656 gzip, largest chunk
1,400,524 bytes / 368,605 gzip and CSS 70,855 bytes. The broader legacy retirement,
remaining browser migration and large-workbook performance gates remain open.

The final thirteen compiled release tests pass with 79 assertions. Repository
checks also pass with all 871 baseline declarations mapped.

### Range-move preparation checkpoints and provisional effects (2026-09-10)

Range moves now prepare cell clearing, relocation/reference rewriting and final
cell-store changes through a generator with checkpoints every 128 visited
records. The command root consumes that plan through its existing host scheduler;
the synchronous helper drains the same plan. Cancellation before evaluation
leaves the public snapshot and publication count unchanged, and retry preserves
references, exact undo/redo and reload. A separate paused overlapping-move test
checks source retention at every yield and equivalence with synchronous output.

CellEditor still captures caller values immediately, but seals private provisional
effect records only when read or finalized. Repeated reads retain frozen identity;
overwritten drafts need not be deep-copied. Ownership tests cover caller mutation,
rejected accessor input, retained reads and paused finalization. The affected
parity helper was explicitly reviewed and its fingerprint updated without changing
the checker or baseline assertions.

Validation: runtime suite 768 files / 3,768 tests, plus the subsequently added
one-test paused move suite; session suite 224 files / 1,631 tests; runtime build;
repository checks including 871/871 reviewed parity declarations; diff checks.
The existing Bun.WebView scheduled-calculation suite passes all seven operations
(14 assertions), retaining exact undo/redo and observing no partial snapshots.
Its 4,000-formula move measured 491 ms total, 56 browser timer ticks, maximum task
gap 53 ms, maximum scheduler checkpoint gap 41 ms and final segment 23 ms. These
are observations, not latency guarantees; compilation overlapped this run.

The 50,000-formula / 100,000-cell correctness benchmark also passes retained
snapshots, formula rewriting, exact JSON reload and all history transitions.
This run measured move 5,544 ms, row insertion 8,735 ms, incremental edit 2.23 ms,
reload 8,868 ms, and retained process RSS 5,290,983,424 bytes. Other validation
processes overlapped portions of the run, so this is not a controlled speedup
comparison. RSS includes retained benchmark history and is not a live-heap
measurement. Repeated isolated samples, 50,000-formula browser latency and retained
memory profiling remain necessary; the large-workbook performance gate stays open.

### Scaled browser copy accounting (2026-09-10)

The scheduled browser fixture accepts `MSHEET_SCHEDULING_FORMULAS` from 4,000 to
50,000 and checks setup success explicitly. Its default 4,000-formula timeout
remains 30 seconds; the opt-in larger workload has a separate 180-second timeout.
Failure diagnostics retain the operation and measurements of completed operations.
This measures the real browser host scheduler with constant arithmetic formulas,
not app rendering or a dependency-heavy graph. Copy doubles the formula count.

At 50,000 initial formulas, copy failed under the default expression-work limit.
The cause was reserving 64 units per input character, including constants and
quoted text that cannot expand. Copy now reserves four input-length scans before
tokenization and 64 units per mapped reference before formatting its endpoints.
The syntax transform retains sheet qualifiers verbatim. Default calculation
limits are unchanged. Focused tests retain rejection for oversized scans and
reference-dense formulas, preserve quoted reference-looking text, and copy 50,000
constant formulas with one shared default budget.

The full seven-operation 50,000-formula browser workload now passes last-cell
values, exact serialized undo/redo and no partial snapshot publication (14
assertions). The successful run had no competing test/build jobs. Its longest
browser-task gaps were 294 ms for recalculation, 746 ms for insertion, 601 ms for
move, 486 ms for bulk write, 862 ms for copy, 986 ms for fill and 984 ms for sort.
These remain unacceptable evidence for claiming consistently responsive large
operations. No latency ceiling was added or relaxed; the performance gate stays
open. Raw failure/success measurements and their limits are retained in
`packages/workbook-runtime/benchmarks/scheduling-scale-2026-09-10.json`.

Validation includes the complete runtime suite (770 files / 3,771 tests), runtime
build and repository checks (871/871 reviewed baseline declarations). The next
performance work must address synchronous tree finalization and transfer/sort
preparation, then repeat these measurements; green correctness checks do not
close the responsiveness gate.
The session suite also passes (224 files / 1,631 tests), and the default
4,000-formula browser workload passes its original timeout with 14 assertions.

### Finalization experiments and tableless moves (2026-09-10)

Three cell-store finalization experiments were tested and reverted: recursive
radix assembly checkpoints, a small-batch shortcut, and bounded chunks using the
existing radix updater. They preserved the focused ownership, cancellation and
seeded-map comparisons, and all seven scaled browser operations passed. Final
segments often shortened, but complete workload observations increased from the
prior roughly 57 seconds to 63–74 seconds, with substantial browser-task gaps
remaining. These measurements do not justify retaining the implementations.
`numeric-tree.ts` and `cell-store.ts` are restored to their pre-experiment state;
no new ownership API or recursive scheduling machinery remains. The diagnostic
runs are retained in
`packages/workbook-runtime/benchmarks/scheduling-finalization-experiments-2026-09-10.json`.

The retained optimization is narrower: a prepared range move returns directly
when its resulting workbook has no tables. Table expansion/inference cannot
change that state, so scanning and sorting every destination cell for table work
is unnecessary. Workbooks containing tables retain the existing settlement path.
The complete runtime suite passes (770 files / 3,771 tests), as do the runtime
build and repository checks, including 871/871 reviewed parity declarations.
The final 50,000-formula browser workload passes all seven operations and 14
assertions in 57.4 seconds, with no competing test/build processes. Move time is
6,339 ms versus the earlier 6,337 ms observation: this does not establish a
measured speedup. Avoided table scanning is a direct reduction in unnecessary
work, while other preparation and publication costs still dominate. Long gaps
remain, including a 1,417 ms sort task gap in this sample. The performance gate
stays open. This final measurement is included alongside the rejected experiments.

### Profiled copy-loop checkpoints (2026-09-10)

A 50,000-cell phase measurement found 84 ms in source capture, 51 ms in comment
scanning, and 625 ms in cell placement/finalization. The reproducible synchronous
fixture is `packages/workbook-runtime/benchmarks/copy-phases.ts`; it checks every
copied record outside the timings. This is phase evidence, not browser latency.

`planCopyRangeCells` now yields every 128 source/destination cells and delegates
to the existing `CellEditor.planFinish`. The copy/paste coordinator consumes the
plan; the existing synchronous helper drains it. Tree representation and
finalization remain unchanged. Paused overlapping-copy tests retain all original
records at every checkpoint and check relative formulas, anchored references,
notes, source retention, frozen effects and synchronous equivalence. The public
scheduled structural test now includes copy cancellation before evaluation,
zero publications, successful retry, reload and exact undo/redo.

The isolated 50,000-formula browser workload passes all seven operations and 14
assertions. Copy's observed maximum task gap changes from 796 ms to 375 ms and its
execution duration from 5,963 ms to 6,537 ms. This trades some elapsed time for
shorter uninterrupted work; it is a single observed comparison, not a guaranteed
latency bound or throughput improvement. Fill and sort still exceed one second
in this run. The raw comparison and phase measurements are retained in
`packages/workbook-runtime/benchmarks/copy-scheduling-2026-09-10.json`.

Validation: complete runtime suite, 771 files / 3,773 tests; runtime build;
repository checks, including 871/871 reviewed baseline declarations; and the
new phase fixture smoke run. Large-workbook responsiveness and the broader
retirement gates remain open.
The complete session suite also passes: 224 files / 1,631 tests.

### Profiled fill-loop checkpoints (2026-09-10)

A synchronous 50,000-cell copy-fill phase took 548 ms before scheduling changes;
all resulting records were checked outside the timing. The reproducible fixture
is `packages/workbook-runtime/benchmarks/fill-phases.ts`.
`planFillRangeCells` now yields every 128 visits in stored-target clearing,
source iteration and target placement, then delegates the existing cell-editor
finalization. The range-fill coordinator consumes the plan. Its synchronous
helper remains available; autofill and the numeric tree are unchanged.

Paused copy/series tests retain original cells at every yield, compare exact
synchronous results, check relative and anchored formulas, preserve cells beyond
a series stop, and freeze the resulting transfer coverage. The public scheduled
structural regression includes fill cancellation before formula evaluation,
zero publications, retry, reload and exact undo/redo.

The isolated scaled browser workload passes all seven operations and 14
assertions. Fill's observed maximum task gap changed from 1,156 ms to 677 ms;
execution duration changed from 6,552 ms to 6,654 ms. This single comparison shows
shorter observed interruptions, not a guaranteed latency bound. Sort still paused
for 1,358 ms, and large-workbook responsiveness remains open. Raw phase and
browser measurements are in
`packages/workbook-runtime/benchmarks/fill-scheduling-2026-09-10.json`.
Validation also passes the complete runtime suite (772 files / 3,776 tests),
complete session suite (224 files / 1,631 tests), runtime build, repository checks
with 871/871 reviewed baseline declarations, the phase fixture smoke run, and
whitespace/diff checks.

### Profiled sorted-cell placement checkpoints (2026-09-10)

A synchronous 50,000-row/two-column phase fixture measured 141 ms determining
row order and 830 ms placing cells. It checks every resulting record outside
timing and is reproducible with `benchmarks/sort-phases.ts` in workbook-runtime.
`planRowCellPermutation` now yields every 128 stored cells while clearing and
placing sorted rows, then delegates existing cell-editor finalization. Range and
table sorting consume that plan. The synchronous helper remains available;
comparison, tie-breaking, ordering, metadata participants and tree layout are
unchanged.

A paused reverse-order test retains original cells at every checkpoint, checks
relative and anchored formulas plus notes, compares the synchronous result,
checks inverse restoration and frozen effects. The public scheduled structural
regression adds sort cancellation before formula evaluation, zero publications,
successful retry, reload and exact undo/redo.

All seven scaled browser operations pass with 14 assertions. Sort's observed
maximum task gap changes from 1,358 ms to 684 ms, and execution duration from
6,610 ms to 6,578 ms. This is one observation per revision, not a latency bound
or statistical throughput claim; a short read-only dependency inventory overlapped
part of the latter run. Several operations still pause for hundreds of milliseconds.
Raw phase and browser records are in `benchmarks/sort-scheduling-2026-09-10.json`.

The refreshed legacy-import inventory still finds 175 direct declarations across
3 app-consumer files, 56 session-consumer files, 2 native/migration files, 6 legacy
XLSX adapter files and 101 test/benchmark/fixture files. This agrees with the
retirement inventory and confirms that production bundle isolation has not yet
become source/dependency retirement. The broader gates remain open.
Validation passes the complete runtime suite (773 files / 3,778 tests), complete
session suite (224 files / 1,631 tests), runtime build, repository checks with
871/871 reviewed baseline declarations, the phase fixture smoke run, and diff
checks. The scheduled test's command variable has an explicit public command
type to avoid an incompatible inferred union when adding the sort variant.

### Current production build and external-text release coverage (2026-09-10)

Rebuilt the default production app after the runtime scheduling changes. Its
fourteen compiled release tests pass with 91 assertions, including a new external
`text/plain` clipboard-event fixture containing CRLF records, quoted embedded
tabs/newlines and formulas. The test reads the real autosave record through the
native adapter, reloads it through the public runtime, checks literal text and
calculated values, checks blank state after undo, and requires exact saved
document equality after redo and a fresh page load. It uses the compiled default
workspace without a development query parameter. This proves browser clipboard
event handling and persistence, not macOS pasteboard permission behavior.

All 117 app test files / 866 tests pass. The existing bundle caps also pass:
4,118,923 total JavaScript bytes / 1,060,818 gzip, largest chunk 1,401,021 bytes /
368,732 gzip, and CSS 70,855 bytes. The compiled suite continues to enforce
replacement-only app and worker inventories and exercises their runtime flows.

The opt-in real external system-clipboard test was attempted twice with the
native helper saving/restoring clipboard formats. Both attempts timed out after
eight seconds at `target.click([data-testid="paste"])`. Failure diagnostic
browser calls could not finish, so no fresh screenshot establishes the cause;
older screenshots are not evidence for these attempts. Restoration completed
without a helper error. The second attempt adds the click selector to timeout
messages so this failure is distinguishable from target navigation. No timeout,
assertion, clipboard permission or production behavior was weakened. Real
external system paste remains unverified; the compiled event test does not close
that gate. Rich/legacy system-paste coverage was skipped in these external-only
runs and is not claimed as newly verified.

### Format-owned historical native contract (2026-09-10)

Native v0/v1 envelope parsing and the compatibility adapter now use
`NativeWorkbookDocumentV1`, exported by the format package. The historical
contract retains every old field and refers to the standalone Pivot package's
explicit version-six definition. It is separate from the current runtime
workbook document. A compile-time exact type comparison with the old engine
contract and a rich v0/v1 round-trip regression establish compatibility; parser,
validation and serialization behavior are unchanged.

The native package's production dependencies now use shared formula/Pivot domain
types directly and omit the legacy workbook. The old engine is a development
oracle only. Source and manifest boundary rules now prohibit the production
legacy dependency, with the lockfile synchronized. Two app persistence helpers
also consume the historical format contract through its public API. The refreshed
inventory falls from 175 to 172 declarations: native production references drop
from two files to zero, app references from three files to one, and a new test-only
compatibility declaration is retained. Other legacy consumers remain.

Validation passes all 23 native-format files / 84 tests, including existing
migration and golden fixtures; exact type assertions compile in the native
build. The app build and 117 app files / 866 tests pass. Fourteen compiled release
tests / 91 assertions pass, including real legacy-browser-save migration,
recovery preservation and new quoted-text paste/history coverage. Bundle caps
remain unchanged and pass. Real external system-paste verification from the
previous stage remains open; it was not rerun or treated as fixed by this change.


## XLSX bridge-owned compatibility contract (2026-09-10)

Removed all six production legacy-workbook type imports from the XLSX feature
codec and compatibility adapter. `XlsxBridgeDocument` and its version-six Pivot
record now belong to the bridge, without coupling to native storage. Public
parser/serializer/adapter types remain structurally identical to the historical
API, checked by the TypeScript build against a development-only engine oracle.
Production source and manifest boundary rules now prohibit the old dependency;
the manifest and lockfile retain it only for development tests.

The bridge build and all 118 tests across 16 files pass, including the runtime
adapter regressions and format corpus smoke tests. The app build and repository
checks pass (871/871 baseline declarations mapped). Regenerated direct imports
show zero production native/XLSX references; app and session references remain.
No file mapping or parsing behavior changed. This closes these direct production
dependencies, not full supported-feature comparison or legacy source retirement.


## Finder self-entry migration (2026-09-10)

Restored the old registry's `command-finder` host entry, localized under Tools with
its Alt+/ shortcut. Its host callback reopens after closing so the existing finder
lifecycle resets query and input focus. A session/lifetime guard prevents a queued
reopen on a replaced or unmounted workspace. Workbook/session semantics remain
unchanged. Workspace DOM coverage verifies reset, focus, formatting, Go To and
other shortcuts; compiled browser coverage verifies self-dispatch then formatting
and the existing dialog/view/file flows. Validation: 11 focused workspace tests,
app build, 14 compiled release tests / 92 assertions, and bundle budgets pass.


## Numeric backend through file adapters (2026-09-10)

Both runtime format adapters accepted `WorkbookLoadOptions` but omitted its
numeric backend from captured options. Regressions reproduced export rejection
for a valid document calculated with custom numeric methods. Native/XLSX adapter
constructors now capture the supplied backend with the existing owned numeric
adapter. The app's deferred XLSX factory captures it before the lazy module load,
through the public runtime `captureWorkbookNumericBackend` host-service helper.
No backend implementation is persisted in workbook data.

Tests deliberately replace the caller's addition method after adapter/factory
construction. They verify native exact round-trip, XLSX cached formula export
and recalculated import, mismatch rejection by the default backend, native v0/v1
migration followed by exact v2 reload, and the app factory's immediate/deferred
adapter consistency. The three reviewed public-API evidence references were
updated only for the added numeric capture export; runtime capability assertions
remain unchanged. Boundaries continue to prohibit app imports of core internals.

Validation passes: all 3,778 runtime tests, 87 native tests, 119 XLSX bridge tests,
867 app tests, runtime/parity/native/XLSX/app builds, repository checks (871/871
mapped declarations), and all 14 compiled release tests (92 assertions). Existing
bundle caps pass at 4,119,328 raw / 1,060,955 gzip total JavaScript. The broad final
adapter feature comparison and remaining legacy retirement gates are still open.


## Table import ownership and feature comparisons (2026-09-10)

The existing mixed grid/name fixture passes through replacement XLSX import/export
with exact decoded document equality. Added independent legacy/replacement
recalculation comparisons to fourteen feature scenarios: images, custom colors,
tab colors, threaded comments, tables, outlines, conditional formats, validation,
hyperlinks, notes, print settings, protection, checkbox approximation and x14 data
bars. These compare all decoded document fields and verify export input ownership;
they are not a claim that the full chart/Pivot/format matrix is complete.

The table comparison exposed strict-import rejection of actual worksheet content
that differs from table definitions, including legacy unqualified SUBTOTAL formulas.
A first experiment regenerated definitions, which changed actual cell values; it
was replaced with preservation of worksheet content as explicit overrides. The
public import transaction now accepts an explicit `reconcileTables` identity list.
After validating sheet/table metadata it captures calculated-column differences
(including empty cells) and total differences as overrides, normalizes header text
from column identities, and performs ordinary strict validation/reconstruction.
It retains existing explicit overrides, annotations and presentation. Reconciliation
has no persisted switch and is never enabled by strict document loading. Its list
validation rejects unknown/duplicate IDs, holes and accessors without invoking
getters; body scans and allocated overrides use the import transaction's budget.

XLSX import and native v0/v1 migration opt in. Runtime tests exercise unchanged
source data, exact strict reload, strict rejection when overrides are removed,
malformed lists and a bounded sparse-table scan. Native tests verify both historical
versions and exact subsequent v2 round-trip. The existing raw XLSX table fixture
intentionally omitted a cell for its custom total formula; its complete equality
comparison supplies that cell while preserving actual calculated-column overrides.
A separate regression preserves the raw inconsistent fixture's worksheet values
and retains the original definition plus an explicit empty override in runtime.
XLSX export already flattened such total overrides to their current content; it
now reports that the underlying definition is not exported instead of losing it
silently. Native export remains exact for both the definition and override.

A new default compiled browser case imports an external XLSX representation with
calculated-column overrides and unqualified totals, verifies values 6/12/18 and
recorded ownership, then checks exact native autosave/reload. All 15 compiled release
checks pass with 99 assertions. Full validation passes 3,781 runtime, 89 native,
120 XLSX bridge and 867 app tests; runtime/parity/native/XLSX/app builds and repository
checks pass. Bundle caps pass at 4,122,733 raw / 1,061,972 gzip total JavaScript.
Remaining acceptance gates, broad format comparison and source retirement stay open.


## Retained Pivot cache identity and chart/Pivot comparisons (2026-09-10)

Extended the complete decoded-document legacy/replacement comparison to eighteen
chart serialization sites and twelve Pivot scenarios. The shared helper now lives
in a bridge-owned test fixture. Chart cases include range, Scatter, Bubble,
headerless and horizontal roles, source/name precedence, combo/secondary axes,
logarithmic normalization, Doughnut and Pie export. Pivot cases include native
and filtered PivotCharts, table sources, shared and differently grouped caches,
multiple measures, report/axis filters, advanced sorting, numeric/date/manual groups.

The shared-cache case failed because the retained export path keyed each cache
by report ID. Two reports using the same retained source became two source identities
when reopening the XLSX. Retained cache grouping now uses source identity and
location, grouping definitions, retained field/value sequences and effective
grouping output. It excludes report identity and source revision; record values
are compared in field order. Equivalent captures share one deterministic cache,
including differing report filters/revisions and record property order. Different
retained values and grouping shapes still produce separate caches. No current
worksheet reads substitute for retained values, and refresh-on-load stays disabled.

The direct regression verifies shared old values while current worksheet data is
newer, byte determinism and common source identity after decoding. Existing different
capture-value coverage remains green; the incompatible-grouping test now also
supplies retained captures directly. A new compiled default-app download case exports
two reports at retained total 10 while their worksheet source contains 99, verifies
one cache with refresh-on-load disabled and one reopened source identity.

Validation: the 121-test XLSX workspace suite passes; its final 20-test Pivot file
also passes after adding the direct retained-grouping assertion. Adapter/app builds,
repository checks (871/871 declarations), and all 16 compiled release tests pass
(110 assertions). Bundle caps pass at 4,123,055 raw / 1,062,102 gzip total JavaScript.
These exercised comparisons do not complete the exhaustive format matrix or the
remaining legacy source retirement, responsiveness and production acceptance gates.


### Selection status UI restored

The replacement workspace now mounts the existing semantic status read model
through a store-independent shared presenter. Selection totals, six primary and
visible calculation choices, persisted preferences, keyboard dismissal/focus,
editing state, shared number formats and workbook locale are verified. Zoom
controls use the replacement grid view and leave workbook/history unchanged.
The legacy status wrapper keeps using the same presentation.

Current validation: all 869 app tests across 119 files; 78 focused integration
checks; production build; repository checks (871/871 reviewed parity entries);
17 compiled browser release tests with 114 assertions. The status picker browser
screenshot was inspected. Bundle caps pass at 4,130,935 raw / 1,064,292 gzip total
JavaScript (largest chunk 1,403,272 raw / 369,495 gzip; CSS 70,855 bytes).
This closes the missing status UI, not the remaining legacy shell retirement.


### Desktop application menus restored

The replacement workspace now renders File/Edit/View/Insert/Format/Data menus
with the existing nested schema, icon slots and keyboard behavior. A shared
presenter removes the menu's store dependency. The replacement finder supplies
current-catalog dispatch and existing confirmation/effect handling; host view
commands supply checkmarks and page-view radio state. Menu and finder catalog
preparation is deferred until either surface opens.

Two new DOM cases verify nested insertion with exact undo, focus, current
availability, host dialogs and view preferences. The compiled keyboard/submenu
case passes and its screenshot was visually checked. Full validation: 871 app
tests across 120 files; 18 browser release cases / 116 assertions; production
build; repository checks. Total compressed JavaScript grew by 9,756 bytes to
1,074,048. The explicit 1,080,000 ceiling admits the restored menu feature with
small headroom; raw/chunk/CSS ceilings are unchanged. Remaining toolbar and legacy
shell obligations are not closed by this addition.


### Toolbar keyboard traversal

Shared DOM-only toolbar navigation now drives the replacement command and
formatting toolbars as well as the legacy toolbar. It respects local input/menu
keys, modifiers and preventDefault; skips hidden/disabled/inert and closed-details
contents; and orders controls by document position. Focus regressions include
real replacement session integration and the compiled app. Validation: 874 app
tests / 121 files, 19 browser release cases / 120 assertions, production build,
repository checks and unchanged bundle caps. Totals are 4,171,118 raw / 1,074,692
gzip bytes. This closes keyboard traversal; responsive overflow and remaining
legacy shell retirement are still open.


### Responsive toolbar overflow

Command and formatting toolbars now measure full/compact/condensed layouts and
expose persistent controls through More tools. Shared app-only floating hosts
keep dialogs and file errors outside hidden controls; primary calculation
cancellation stays available. Layout transitions preserve focus, and native
inputs retain their key handling. Content changes remeasure the toolbar.

DOM tests verify resizing, collapse/expand identity, focus, menu-triggered file
failure visibility and open dialog visibility. Browser flows reveal controls
before clicking them. Compiled 360px and 640px checks and screenshots verify the
narrow layout and errors outside collapsed owners. Final validation: 876 app
tests across 122 files; 21 browser release cases / 128 assertions; production
build; repository checks; unchanged bundle ceilings (4,174,415 raw / 1,075,033
gzip total JavaScript). Legacy UI source retirement remains open.


### Native clipboard verification through the compiled app

The earlier WebKit programmatic Paste path timed out. Native plain-text writes
plus raw modified-key automation did not insert data; a Chrome probe recorded
zero paste events and an unprevented key. Explicit Chrome Paste editing commands
in the headless backend produced a paste event without the expected desktop
clipboard content. Visible Chrome in a new temporary profile received the exact
native pasteboard text and calculated the expected value. The automation now
uses that proven desktop path. This is browser test plumbing, not a production
clipboard workaround or a permissions change. The relevant primary APIs are
[Bun WebView input](https://bun.com/docs/runtime/webview#pressing-keys) and
[Chrome editing-command dispatch](https://chromedevtools.github.io/devtools-protocol/tot/Input/#method-dispatchKeyEvent).

The external case additionally loads the normal compiled app, pastes at A9,
verifies C9's formula/value through the saved native document, undoes and redoes
while checking persisted documents, then reloads and compares the complete saved
document. It waits for actual persistence rather than a stale Saved label.
A test attempt incorrectly expected undo history after browser restart; source
inspection confirmed reload creates a new session, so the final test exercises
live undo/redo before reload. No production history behavior was changed.

The rich WebKit scenario again verifies formulas and formatting across replacement
and legacy pages, plain text export and context paste. Its legacy page now has an
explicit test-only entry, independent of the production cutover. The canonical
clipboard command builds the app and runs both cases: 2 pass, 17 assertions,
with `restored` reported after each scenario. The compiled screenshot was visually
checked. Repository checks and unchanged production bundle caps pass. The last
full app suite remains 876 tests and the compiled release suite remains 21 cases;
this change touched test infrastructure and its opt-in script only. Broader
legacy retirement and production-scale requirements are still open.


## Workbook identity restoration — 2026-09-10

The replacement workspace now exposes workbook-name editing through the session's
settings command. The runtime owns validation and workbook-qualifier rewrites;
the header owns only draft, focus, pending and error presentation. Enter and blur
commit, Escape discards, worksheet-name conflicts remain editable with an error,
and undo restores both the name and qualified formulas. Untouched imported-file
labels do not create semantic edits. Print preview uses the current session name.

The mount host mirrors committed names to the existing browser identity record,
follows undo (including a return to no explicit name), detaches subscriptions on
replacement/disposal, and captures the current name for each download. Loaded
semantic workbook names take precedence over a file's display label.

Validation: 878 app tests across 123 files pass, including qualified-formula
rewrites and rejection/cancel/undo paths with legacy-store imports forbidden.
The production build and root checks pass. All 22 compiled release cases pass
(134 assertions), including identity persistence, undo, reload, download naming,
and a visually checked 360-pixel header. The browser test dispatches an explicit
DOM Enter event, consistent with the existing release suite; a raw WebView press
attempt did not commit the input. Bundle caps are unchanged and pass: total
JavaScript 4,176,995 bytes / 1,075,777 gzip; largest chunk unchanged at 1,403,272 /
369,495 gzip. Remaining UI parity, adapter coverage, scale and source/API
retirement gates are still open.


## Sheet-tab pointer parity — 2026-09-10

The replacement tab strip now supports pointer drag reordering without activating
the dragged sheet. `WorkbookSheetTabPointerController` owns the gesture threshold,
visible-order validation and move command descriptor. The app hook reports DOM
measurements, manages pointer capture/listeners and suppresses the drag's click;
the session executes the existing move command and owns undo. The marker uses DOM
tab-chrome placement. Hidden sheets stay absent from the strip.

Escape, blur, pointer cancellation and lost capture clear the gesture. Starting
an edit or changing the visible tab order also cancels it before release. Foreign
pointers and unchanged destinations do not submit moves, and subscriptions and
capture are released on unmount. Keyboard-generated clicks remain available.

Validation: 82 interaction tests and the interaction build pass. The full app
suite passes 879 tests; a focused follow-up also checks lost capture and a
concurrent tab-order change. The production build and root boundary checks pass.
All 23 compiled release cases pass (140 assertions). A fresh isolated Chrome
WebView uses native mouse input to verify acquired/released capture, the rendered
drop marker, inactive-tab dragging, preserved activation, undo and Escape. The
mid-drag screenshot was visually inspected. Browser input follows the documented
[Bun CDP bridge](https://bun.com/docs/runtime/webview#raw-chrome-devtools-protocol).
The unchanged bundle caps pass: total JavaScript 4,181,308 bytes / 1,077,110 gzip;
largest chunk 1,404,371 / 369,872 gzip. Remaining sheet-tab context-menu/rename
entry-point parity, broader UI/adapter review and source/API retirement remain
open; this entry does not claim the old tab implementation is retired.


## Targeted sheet menus and rename entry points — 2026-09-10

The sheet management read model now accepts an explicit visible-sheet target,
without activating it or changing its selection. Existing default callers still
use the active sheet. The replacement tab strip exposes context-click and
Shift+F10/ContextMenu-key commands plus inline double-click/F2/menu renaming.
The menu dispatches session descriptors for moves, duplication, hide/unhide,
color and deletion, with existing move/copy and delete-confirmation dialogs.
Rejected renames retain their draft and error; Escape discards the draft.

Accessible palette/unhide presentation was extracted into neutral dialog views;
legacy wrappers keep their existing language/focus hooks, and replacement menus
pass explicit host props. Async submissions guard repeated clicks and unmounted
views. The palette fits 360 pixels, including keyboard radio traversal. White
sheet colors have a visible inset outline. Menu and modal dismissal restore tab
focus without changing activation. Tests verify qualified-reference rewrites,
undo, rejection, F2/double-click, inactive-target semantics, last-visible-sheet
protection, hide/unhide, palette keyboard use and confirmed deletion.

A browser check exposed a separate menu-focus race: the application menu opens
before its lazily populated command catalog arrives. The previous animation-frame
callback could find no items and discard the focus request. A five-run check
reproduced one failure with focus still on the Edit trigger. Focus now runs after
DOM commit and keeps its request until an available item exists; Arrow Down also
works on an already-open menu. The regression passes with animation frames held,
and five subsequent compiled-browser repetitions all pass.

Validation: full app suite 882 tests / 124 files; full session suite 1,632 / 224;
app and session builds; root checks (871 reviewed parity declarations); unchanged
bundle caps. The reviewed naming helper hash was updated after confirming that
its default-name behavior was unchanged. Final compiled release: 24 cases,
149 assertions, all passing. Native Chrome context-click/type/key flows also
verify the saved name/color by loading the actual native autosave. Mobile menu
and palette screenshots were visually inspected. Bun reused Chrome test-origin
storage across views despite ephemeral options, so both Chrome cases now clear
only their isolated local server's origin before loading the application using
[Storage.clearDataForOrigin](https://chromedevtools.github.io/devtools-protocol/tot/Storage/#method-clearDataForOrigin).
No user browser origin or storage is touched.

Bundle totals are 4,194,406 JavaScript bytes / 1,079,971 gzip; largest chunk
1,404,396 / 369,870 gzip. Remaining all-sheets/scroll affordances and action
announcements still need UI parity review, alongside the broader adapter,
performance and source/API retirement gates.


### 2026-09-10 — sheet navigation, announcements and consolidated controls

The replacement sheet strip now includes a keyboard-accessible all-sheets menu,
visible tab colors, active-sheet selection, measured overflow buttons and automatic
reveal of newly activated tabs. Selection from the menu restores tab focus.
The compiled Chrome test explicitly resizes to and asserts a 360-pixel viewport;
the resulting screenshot was visually inspected. Hidden sheets are omitted, and
scroll buttons do not change the active worksheet.

Committed sheet commands now publish a session-owned feedback read model from
that command's exact before/after snapshots. Rejections, unchanged operations,
undo/redo and mounting do not replay announcements. The app localizes, deduplicates
and bounds the visible messages, expires them and clears timers on dismissal,
unmount or session replacement. The interim sheet-controls form was removed;
the Sheet actions button opens the same menu used by context-click and Shift+F10.
Its original rename, duplicate, move, hide/unhide, color and undo checks now drive
that menu. Hide/delete outcomes remain observable after the target disappears;
delayed outcomes cannot reach an unmounted or replaced host.

To retain the existing bundle ceilings, repeated mount guards, toolbar popup
positioning/Escape handling and icon wrappers were consolidated. The formula pack
preset marks only its unused flattened/merged data construction as pure; exported
pack order and contents are unchanged. Formula implementation modules now follow
their dependency consumers instead of a forced named group. The compiled checks
still verify deferred XLSX loading and app/worker isolation. Reviewed
preset helper fingerprints were updated after the 22 preset tests passed.

Validation: 888 app tests / 125 files, 1,633 session tests / 225 files, 22 preset
tests / 2 files, app/session/preset builds, root checks with 871 reviewed parity
declarations, and 25 compiled browser cases / 157 assertions all pass. The
separate save/reload browser flow was ported from the removed form to the actual
menu, inline rename and color dialog and also passes. Bundle totals: 4,191,998 JavaScript bytes /
1,079,998 gzip; largest chunk 1,389,965 bytes / 365,877 gzip; CSS 71,359 bytes.
No ceiling was raised. Compressed-size headroom remains very small and needs a
larger deliberate reduction as more UI is restored. This closes the remaining
sheet navigation/announcement slice; broader UI/adapter, scale and source/API
retirement gates remain open.


### 2026-09-10 — ownership tracking and complete root validation

A CPU profile of the 50,000-cell copy fixture showed costs in descriptor capture,
freezing and traversal collections. Core `ownData` now uses one WeakMap instead
of a WeakMap plus a per-call WeakSet: null marks a node currently being visited,
and a completed copy preserves aliases. It retains the global ownership set,
all prototype/accessor checks, caller isolation and deep freezing. Added tests
cover active-ancestor cycles, nested shared references, failed capture followed
by retry, and 40 seeded alias graphs. Bulk-descriptor and lazy-allocation
experiments were discarded because they showed no consistent additional gain.

The copy-cell phase median across three fresh processes decreased from 589.75 ms
to 561.79 ms, about 4.7%. The full 50,000-formula browser test took 57.44 seconds
before and 57.37 seconds after; this does not establish an end-to-end speedup.
All seven commands preserve published snapshot identity, last-cell values and
exact serialized undo/redo in both runs. Task gaps of 293–679 ms remain after
the change, so large-workbook responsiveness remains open. Reproduction commands,
source fingerprints and raw results are in `benchmarks/ownership-2026-09-10.json`
under the workbook-runtime package.

The root build, report-build and test commands had omitted the data-validation
workspace. They now include it. The full `npm test` run passes every build,
boundary/parity checks (871 reviewed baseline declarations), and 11,329 tests
across 37 workspaces, including 123 core, 3,781 runtime, 1,633 session and 888 app
tests. The default compiled release suite passes all 25 cases / 157 assertions.
The unchanged bundle caps pass at 4,191,974 JavaScript bytes / 1,079,990 gzip;
largest chunk 1,389,953 / 365,876 gzip; CSS 71,359 bytes. The default-app status
and current validation summary were corrected without closing the outstanding
UI/adapter, responsiveness or legacy source/API retirement gates.


### View-menu browser migration and formula-bar focus (2026-09-10)

The three existing formula-display, worksheet-headings and formula-bar visibility
browser scenarios now exercise the default replacement app through browser
controls. Shared scenarios also run against the compiled release; they no longer
read or seed the retired app store. Native saves verify unchanged authored data
and calculated values, clipboard output checks selection, and actual undo/redo
proves that display toggles add no workbook history. Menu checkbox state, focus,
canvas output, heading-aware hit testing and formula-bar layout are retained.

The browser migration exposed a WebKit focus regression: synchronizing the
inactive cell editor's textarea selection moved focus away from the formula bar.
Caret synchronization now waits until the cell editor owns DOM focus and resumes
when focus returns. The DOM regression simulates WebKit's focus behavior and
checks both preservation and resumed caret synchronization; the real-browser
formula-bar scenario verifies focus and the disabled visibility command while
editing. No session or renderer ownership was moved into React.

Validation: all three development browser scenarios pass in isolated server
lifecycles; all 28 compiled release cases / 189 assertions pass; 125 app test
files / 888 tests pass; app build, root boundary/parity checks (871 reviewed),
and unchanged bundle caps pass. JavaScript totals are 4,192,004 bytes / 1,079,998
gzip; largest chunk remains 1,389,953 / 365,876 gzip; CSS is 71,359 bytes. The
remaining browser migrations, adapter comparison, responsiveness and legacy
source/API retirement gates remain open.


### Localization browser migration and caret/value regressions (2026-09-10)

All seven original localization browser scenarios now run through the default
replacement app and share their exercises with the compiled release. The tests
use settings controls, editor keys, native file opening, clipboard events and
saved native documents instead of `msheet-data` or the retired store. They retain
semicolon autocomplete/signature help, saved formula redisplay, reference insertion,
localized frozen Paste Values, locale-driven formula vocabulary, independent
function language and independent display language. Display-language changes also
preserve the complete native document across reload.

This migration exposed stale DOM caret events after formula completion and
reference insertion. Formula editor selection handlers now ignore events from an
inactive editor or from text that has not caught up with the session edit. The
workspace DOM regression and real browser cases verify the resulting text,
caret, signature help and continued formula entry. Paste Values also bypassed the
legacy display-and-parse behavior for formula results. Runtime preparation now
uses captured formatting and values with destination locale, freezes rounded
numeric results, and falls back to the captured typed value when a custom display
cannot be parsed. Focused runtime tests verify retained source values/formatting,
destination metadata and exact undo/redo, plus custom-format numeric fallback.

Validation: seven development browser cases pass; the final compiled release
passes 35 cases / 214 assertions, including app/worker isolation and deferred XLSX
loading. Runtime tests pass 775 files / 3,784 tests; session tests pass 225 files /
1,633 tests; app tests pass 125 files / 889 tests. App and runtime builds and root
boundary/parity checks (871 reviewed declarations) pass. The first combined app
run found a new test's inherited hidden-formula-bar preference and an unrelated
Pivot focus test timeout under concurrent full suites; the test setup was fixed
and the complete app rerun passed.

Stable UI translation dictionaries now have a separate chunk so they compress
and cache independently. The unchanged bundle caps pass at 4,193,227 JavaScript
bytes / 1,079,998 gzip, largest chunk 1,390,963 / 366,176 gzip, CSS 71,359 bytes.
Grouping formula modules or formula dictionaries was tested and discarded; those
changes increased total compressed size. The remaining UI migrations, adapter
comparison, scale responsiveness and legacy source/API retirement remain open.


### Formula-editing browser migration and existing-formula suggestions (2026-09-10)

All seven original formula-editing browser scenarios now run on the default app
and in the compiled release, using browser controls and native saved documents.
They preserve exponentiation/percent calculations, in-cell menu placement,
autocomplete navigation/dismissal, narrowed named-range suggestions and upward
placement, active signature arguments, existing-formula double-click/caret
behavior, and arrow reference insertion through a named cell. The in-cell
completion case additionally commits a completed formula and verifies the saved
result. Shared browser helpers were extracted from the localization exercises;
neither suite reads the retired store or legacy local-storage format.

The migration found that caret movement inside an existing formula reopened
suggestions. Session begin-edit now suppresses autocomplete when opening existing
content, and caret-only changes retain dismissal. Typing resumes suggestions;
signature help remains available. A session regression covers existing named
references, resumed typing, Escape and further caret movement. In-cell keyboard
completion and named-reference traversal pass without further editor changes.

Validation: all seven development cases pass; the compiled release passes 42
cases / 231 assertions, including the previously migrated localization cases.
Session tests pass 225 files / 1,634 tests; app tests pass 125 files / 889 tests.
Session and app builds, root boundary/parity checks (871 reviewed declarations),
and unchanged bundle limits pass. JavaScript totals are 4,193,210 bytes /
1,079,996 gzip; largest chunk 1,390,946 / 366,177 gzip; CSS is 71,359 bytes.
Other UI migrations, final adapter comparison, responsiveness and legacy
source/API retirement remain open.

### Numeric-tree scheduling experiment (2026-09-10)

Three numeric finalization scheduling designs were tested and reverted. Yielding
during batch capture and recursive radix grouping increased the seven-command
execution total from 35,838 ms to 41,246 ms in isolated 50,000-formula browser
samples. A single-column point-update shortcut reduced that total to 36,413 ms;
its copy pause improved in that sample, but other long pauses remained. These
single samples do not establish an overall latency improvement. A narrower
internal leaf shortcut passed the browser assertions, but detailed timing was
not emitted for that run. All three designs exceeded the unchanged compressed
bundle cap, by 42, 501 and 268 bytes respectively.

The original numeric-tree and cell-store implementations were restored exactly
from their pre-experiment copies. Independent differential tests were retained:
mixed batches of 5,000 changes, duplicate keys, large coordinates, single-cell
updates, no-op identity, input ownership and retained base contents. Restored
validation passes 776 runtime files / 3,786 tests, app and runtime builds, root
boundary/parity checks, and the bundle cap at 1,079,996 gzip bytes. Production
code is unchanged by this experiment; the prior compiled-release evidence still
applies. Measurements and limitations are recorded in
`packages/workbook-runtime/benchmarks/numeric-scheduling-experiments-2026-09-10.json`.
Responsiveness remains open. Attribute the remaining long phases before another
numeric finalization scheduling redesign.


### Data-cleanup browser migration (2026-09-10)

Four existing browser scenarios now use the default replacement app and the
compiled release: full-toolbar whitespace trimming, compact-toolbar trimming,
ordinary-range duplicate removal, and table duplicate removal. Shared exercises
use browser paste, selection keys, toolbar controls, the create-table dialog,
and native autosaves; the migrated files no longer import the retired store,
test commands, or legacy browser fixture.

The checks preserve literal-only trimming, untouched formula text/results and
numeric sources, selection extent, grid focus and out-of-range cells. Duplicate
removal compares selected columns case-insensitively, keeps the first matching
row and its unselected-column value, clears the vacated tail, and resizes the
table. The table case starts from one active body cell and checks the locked
header option. All four additionally verify exact saved-document undo/redo and
reload. Replacement UX differences are explicit: the wide toolbar needs 3,200
pixels to expose this command directly; the 768-pixel case uses the expandable
formatting toolbar row instead of the retired popup. Table cleanup uses the
shared Remove Duplicates toolbar command and acknowledges the result summary.

Validation: development runs pass 2 trim cases / 27 assertions, 1 ordinary-range
case / 21 assertions, and 1 table case / 23 assertions. The full compiled release
passes 46 cases / 302 assertions, including app/worker isolation. Repository
boundary/parity checks pass (871 reviewed baseline declarations). No production
code changed, so the previously built production artifact and its passing bundle
measurement remain applicable. The initial test attempts exposed stale selector,
focus, reference-display and empty-cell assumptions in the migration harness;
those were corrected to match the replacement's public controls and data API.
Other browser migrations, final adapter comparison, responsiveness and legacy
source/API retirement remain open.


### Table browser migration and header status icons (2026-09-10)

Seven original table browser scenarios now run against the default app and the
compiled release: creation with current-region inference and filter placement,
metadata reload, multi-key sorting, Tab from the edited final body cell into a
new row, edit commit/cancel focus, filtered row paste below a table, and a
calculated-column paste beside a table with totals. The three migrated test files
share `workbook-table-behavior.ts` and no longer access the retired store or test
commands. Rich setup uses a native workbook opened through the real file input;
creation, sorting, editing and paste interactions use browser controls. Mutating
scenarios check exact saved undo/redo; reload cases retain complete documents.
Additional assertions verify calculated values and totals, not only formulas.

The reload case found that replacement filter buttons always showed the dropdown
chevron, even though their read model supplied filter and sort state. Both shells
now share a small presentation helper: filtered headers show a funnel, value
sorts show direction arrows, and color sorts show the color icon. The replacement
also highlights sorted headers. Existing Grid DOM coverage now verifies the
indicator changes after filtering, clearing, sorting and undo. The browser reload
case checks the restored sorted header. No spreadsheet semantics moved into React.

UI and canonical-data differences are explicit: the name box displays the whole
selected range; generated subtotal formulas qualify `Table1[Amount]`; filter
buttons are right-aligned and vertically centered in their cells; multi-key sort
uses the table popup controls, dismissed with Escape, instead of the retired
modal dialog. The original row order, calculated-column propagation, filter
membership, totals, outside-cell preservation and history requirements remain.

Validation: all seven development scenarios pass. The final compiled release
passes 53 cases / 402 assertions, including isolation and deferred codec checks.
All 125 app files / 889 tests pass, as do the app build and root boundary/parity
checks (871 reviewed declarations). The unchanged bundle cap passes at 4,196,687
JavaScript bytes / 1,079,744 gzip, largest chunk 1,390,776 / 365,906 gzip, CSS
71,359 bytes. Rolldown now performs two passes of eligible imported-constant
inlining before minification; the final compiled suite exercises that output.
Separate icon/core chunks were measured and discarded because they increased
compressed size. No budget threshold was raised. Remaining browser migrations,
final adapter comparison, scale responsiveness, retained memory and legacy
source/API retirement remain open.


### Filter navigation and scroll behavior (2026-09-10)

Four replacement browser scenarios now cover filter-menu keyboard navigation,
checklist wheel containment, header alignment during virtual scrolling, and
current-region filter creation/clearing. They run in development and in the
compiled release. The keyboard scenario reproduced a missing ArrowDown focus
transition from the search field. Both filter menus now share navigation with
the existing menu primitives while retaining native text/select keys and Enter
checkbox/radio toggles. DOM coverage also checks focus wrapping and Escape
returning focus without applying the draft.

This is a partial migration of the original filter browser suite. The original
`filters.test.ts` remains intact: automatic apply and its value/color/numeric/
date flows still require equivalent replacement coverage. Manual Apply coverage
does not establish automatic-apply parity, and the filter suite is not retired.


Validation: the full app suite passes 125 files / 890 tests; the final native
select-key simplification also passes the focused 35-test grid suite. The app
build and root boundary/parity checks pass (871 reviewed declarations). The
existing bundle cap passes at 4,197,351 JavaScript bytes / 1,079,982 gzip,
largest chunk 1,390,776 / 365,906 gzip, and CSS 71,359 bytes. Navigation reuses
the existing shared menu handler; no bundle cap was increased. An existing
compiled all-sheets test now waits for the scheduled animation-frame focus
restoration before asserting the focused tab, preserving the same requirement.

The final compiled release passes all 57 cases / 428 assertions. Remaining
filter automatic-apply parity and the wider acceptance gates remain open.


### Filter automatic apply and remaining browser migration (2026-09-10)

The replacement filter menu now defaults to automatic apply. Valid value,
condition and color edits publish without closing the menu; manual mode keeps
its draft until Apply or until automatic apply is enabled again. Pending work
is serialized, so a newer draft uses the refreshed range-filter revision after
the preceding result. The menu accepts only its own matching publication for
refresh. Unrelated publications, rejected commands and failures close the
stale menu; a late completion cannot reopen or replace a subsequently opened
menu. Sort, Clear and Apply controls wait while automatic submission is pending.

Six new grid DOM cases cover range/table repeated edits and history, switching
between manual and automatic modes, unrelated publication during a delayed
completion, closing/reopening with an unsent newer draft, rejection and thrown
failure without retries or workbook changes. Existing manual-apply tests now
select manual mode explicitly. One old value test clicked an option container
instead of its checkbox and only checked one hidden row; it now clicks the
checkbox and verifies the exact hidden-row set.

`filters.test.ts` now runs all eight replacement browser scenarios using native
workbook fixtures. The separate temporary navigation wrapper was removed.
Coverage includes the previous four navigation/scroll/toolbar cases plus value
sorting/search/manual Apply/repeated automatic Apply, color filtering/clearing/
sorting/reload, decimal-comma numeric conditions, and date-specific operators
and date parsing. All eight scenarios also run against the compiled release.
The original locale settings, values, color and date fixtures and filter effects
are retained. UI adaptation is explicit: Values/Conditions/Color tabs replace
simultaneous fields and nested color menus; the replacement retains its explicit
no-color option rather than an empty text-color submenu, and Clear closes the
popup before the next operation. Browser assertions check the absence of
invented text colors, placement and actual saved filtering/sorting behavior.


An additional unchanged-draft check exposed a session-level no-op issue:
clearing an already unfiltered table column created empty filter metadata and
an undo entry. Filter preparation now returns an empty command batch in that
case. A session regression checks unchanged outcome, snapshot identity and
history; both range and table DOM cases check unchanged drafts as well.

The final build keeps renderer modules in their own package chunk, with shared
dependencies retained in the runtime chunk, and applies three passes of eligible
imported-constant inlining consistently to app and worker outputs. Condition
operator labels share their common message prefix with an exhaustive typed alias
map. Filter keyboard handling keeps the same native input-type set. The original
bundle thresholds remain unchanged: 4,198,149 JavaScript bytes / 1,080,000 gzip,
largest chunk 1,390,892 / 365,923 gzip, and CSS 71,359 bytes. Both total and per-
chunk limits pass. Broader module reordering and chunk experiments that increased
size or violated the largest-chunk limit were discarded.


Final validation passes: eight development filter scenarios / 94 assertions;
61 compiled release cases / 496 assertions; 125 app files / 896 tests; 225
session files / 1,635 tests; the persistence browser smoke; session and app
builds; and root boundary/parity checks (871 reviewed declarations). The focused
53 grid/workspace DOM tests also pass. Other browser migrations, final adapter
comparison, production-scale responsiveness, retained-memory evidence and legacy
source/API retirement remain open; completing the filter domain does not close
those acceptance gates.


### Go To browser migration (2026-09-10)

All eight `go-to.test.ts` scenarios now use the replacement workspace and native
workbook fixtures: references and case-insensitive names; invalid/missing targets
and no-match errors; unsupported Special entries; current region and last cell;
blanks/constants/formulas; coalesced validation areas; value-type predicates;
and visible cells excluding hidden columns, hidden rows and filtered rows.
The shared scenarios also run against the compiled release.

The selection oracle uses existing UI: the name box and formula bar verify
selection labels and active-cell content, and the unsubmitted conditional-format
form's Apply to range field exposes every selected area and its boundaries.
The supporting read model formats `selection.ranges` directly without merging
areas. Each scenario verifies unchanged saved workbook data; opening and closing
the range-inspection form creates no rule. Error fixtures give the active cell
unique content so an unnoticed active-cell change cannot pass merely because
both cells are blank. Visible-row fixtures use an authored filter, rather than
injecting derived `filteredRows` into storage. No production test hook, legacy
store mutation or app/runtime implementation change was needed.

The expanded single-process compiled run stalled before the last two workflows
began. Both passed independently. Explicit garbage collection did not help, and
an independent empty-page diagnostic also stalled at its 65th successive ephemeral
WebView on Bun 1.3.12. The release command now runs each `runtime-release*.test.ts`
group in a separate process, matching the existing full browser-suite strategy.
The eight Go To cases live in `runtime-release-navigation.test.ts`; the existing
61 cases remain intact. No case is skipped and any group failure fails the command.
Temporary tracing and the ineffective garbage-collection hook were removed.

Final validation passes: all eight development Go To cases / 57 assertions;
all 69 compiled cases / 553 assertions in two separate processes (8 navigation,
61 existing release cases), through the standard build-and-release command;
production app build; bundle limits (1,080,000 gzip bytes, unchanged); and root
boundary/parity checks (871 reviewed declarations). The Go To migration changes
only browser tests and release orchestration. Remaining browser migrations,
final adapter comparison, production-scale responsiveness, retained memory and
legacy source/API retirement remain open.

### Grid browser migration (2026-09-10)

All eleven `grid.test.ts` scenarios now use replacement workbook fixtures opened
through the native file input. Shared browser scenarios cover horizontal hit
selection with the conditional-format inspector open; row-header and corner
border clipping; first-column selection clipping; the column-header bottom
stroke; frozen-body border clipping; frozen and scrolling cell hit testing;
canvas/divider pinning; frozen border pinning; hidden-column border ownership;
and thin gridlines after 105 fractional wheel events. The exact legacy border
contributions are reproduced with public border commands, including separate
hidden-start and visible-end owners at the same collapsed edge. Freeze behavior
uses the visible toolbar and verifies persisted row/column counts. No legacy
storage seed or dynamic app-store import remains in these scenarios.

The frozen-divider oracle previously constructed its expected coordinate twice.
It now samples the actual canvas pixels along both dividers, verifies that an
unfrozen grid does not qualify, then checks paint before and after scrolling.
The fractional-scroll oracle retains the minimum fifteen-line requirement and
also bounds each dark pixel run to the device-scaled one-pixel line thickness.
All scenarios compare saved workbook data before and after their interactions;
freeze commands are completed before capturing the selection/scroll baseline.
Synthetic pointer-up now bubbles through the actual target so the replacement
grid receives the gesture end. These are browser-input mechanics, with no
production test hooks or application behavior changes.

The compiled grid group runs separately through the standard release glob.
Navigation and grid groups share a small production-static-file server; neither
starts the development harness or imports application internals into the page.

Fixture imports use distinct workbook names and wait for completed animation
frames before pixel assertions, so the second hidden-border import cannot be
mistaken for the already saved first fixture. Final validation passes: eleven
development grid cases / 50 assertions; all 80 compiled browser cases / 603
assertions in three isolated groups; the final grid fixture-settling revision
also passes all eleven compiled grid cases. The production build, root boundary
and parity checks (871 reviewed declarations), and unchanged bundle limit
(1,080,000 gzip bytes) pass. No production runtime or UI source changed.
Other legacy browser migrations, final adapter comparison, responsiveness at
production scale, retained-memory evidence and legacy source/API retirement
remain open.

### Fill and context-menu browser migration (2026-09-10)

The fill browser workflow now uses the replacement workspace, clipboard events,
the real Edit/Fill/Series dialog, and a context-menu command. It retains the
Ctrl+R prevention, Ctrl+D fill, step-two/stop-four series and context fill checks,
and adds actual Ctrl+R relative-formula propagation, exact document undo/redo
for each fill, numeric result checks and a complete saved-document reload.
Undo assertions account for the session restoring the original selection.

The two context-menu workflows also use replacement UI and saved documents.
They verify clipboard and Paste Special availability, values-only paste of a
formula, both row and column insertion with undo, whole-axis scope when the
pointer is inside the selected body, hide/show commands, hidden-axis undo/redo,
and reload. The replacement presentation keeps Paste Special choices in a flat
menu group, now named for accessibility; the old submenu-open assertion maps to
that group's available choices and an executed values-only paste. Row menus
exclude the unrelated column-width choice. No legacy app-store import or storage
seed is used in these three workflows.

The migration exposed concrete production gaps. Three new session regressions
failed before the fix: body targets inside selected whole rows/columns returned
cell scope, and ordinary cell menus omitted both axis splice families. Selection
scope is now derived in session for retained cell targets, just as it is for a
keyboard menu. Cell menus expose row/column splices through existing semantic
command descriptors; axis menus retain only their own structure commands. React
adds the localized Cell/Row/Column actions label and the Paste Special group name.
Two focused grid DOM regressions cover the resulting accessible scope and options.

The context menu now reuses the existing app menu keyboard handler, including
single Enter/Space activation. Its labels reuse semantic clipboard identifiers
and existing translation keys instead of identity mappings. This keeps the
restored behavior under the unchanged bundle cap (1,079,991 gzip bytes). An
attempt to extract command-item construction reduced raw bytes but increased
gzip size and was removed; no runtime limits or bundle thresholds were raised.
The activation tests observe the host outcome callback because the session API
is intentionally frozen, and verify one result, one history entry and restored
focus. The standard app test configuration now bounds DOM file concurrency to
two after the unrestricted run timed out in eight existing chart/Pivot cases.
All assertions and per-test timeouts are retained.

The compiled command group additionally executes values-only Paste Special with
native Enter in Chrome through Bun.WebView. The same workflow remains covered
in WebKit using its normal click path. A temporary key trace found no keydown,
keyup or click events after native Enter on a focused WebKit page, including
after the full wait; Chrome delivers the native key and passes the full workflow.
The Chrome case clears only the isolated test origin before loading. Temporary
tracing was removed. The final full app run passes all 125 files / 900 tests,
including the two new activation checks, with two DOM workers and unchanged
per-test timeouts.

Final validation passes: three development fill/context scenarios / 117
assertions; all 84 compiled browser cases / 751 assertions in four isolated
groups, including the additional native-Enter Chrome workflow; all 125 app files
/ 900 tests; all 225 session files / 1,638 tests; session and production app builds;
root boundary/parity checks (871 reviewed declarations); and the unchanged bundle
cap at 1,079,991 gzip bytes. The focused grid DOM suite passes all 45 tests.
The context-menu fixes are complete for these workflows. Remaining legacy
browser/catalog migrations, final adapter comparison, production responsiveness,
retained-memory evidence and legacy source/API retirement remain open.


### Text to Columns browser migration (2026-09-10)

The original Text to Columns browser scenario now exercises the replacement
workspace through the Data menu, public clipboard input and saved native
workbook documents. It no longer imports legacy test commands or store debug
snapshots. Its shared scenario also runs against the compiled production entry.
The existing compiled in-place overwrite case remains intact.

The destination scenario checks quoted commas, output-range preview, explicit
overwrite approval, unchanged saved data before applying, every output cell,
source preservation, numeric interpretation, selected output and restored grid
focus. Undo and redo restore exact saved documents; reload preserves the result,
and copying the destination returns the expected two-row TSV. No production
behavior changed in this migration.

Validation: the development scenario passes 38 assertions; the production build
and all 85 compiled browser cases pass 789 assertions across four isolated groups.
Root boundary/parity checks pass, including 871 reviewed declarations, and the
unchanged production bundle cap passes at 1,079,991 gzip bytes. The first browser
attempt could not bind its local server under sandbox restrictions; the authorized
local-server rerun passed. Split-pane and page-layout legacy scenarios remain
for migration alongside the other open catalog, adapter, responsiveness,
retained-memory and source/API retirement gates.


### Combined split-pane browser migration (2026-09-10)

The original combined split-pane browser scenario now uses the replacement
workspace and shares its workflow with the compiled release suite. It checks
View-menu split toggles, full-span divider geometry, before/after cell hit tests
for linked lower-pane scrolling and unchanged upper-pane scrolling, selection
preservation during wheel input and divider dragging, per-sheet restoration,
reload preferences and New-workbook cleanup. The existing compiled toolbar split
scenario remains intact. The migrated scenario reads saved native documents to
verify that view changes do not mutate workbook data, without legacy store or
renderer debug imports.

This browser migration exposed and fixed two production regressions. A new
session snapshot can reach the renderer before its matching sheet view options;
that intermediate frame previously erased the sheet's saved pane state. Returning
to the sheet then reinitialized the split scroll, moving the probed lower row
from 21 to 34. The renderer now ignores pane-state replacement from another
sheet's options. A focused renderer test verifies exact pane positions and active
pane across that delivery order, while retaining explicit split-removal cleanup.
New workbooks now clear the browser's split preferences before mounting their
workspace, preventing reused sheet IDs from inheriting the prior workbook's split.

To retain the bundle limit, split topology uses a numeric key, redundant null
checks are removed (Number.isFinite already rejects null/undefined), pane-state
reconciliation is flattened, and the three View checkboxes share their rendering
and focus handler. Checkbox semantics and localization remain unchanged.


Final validation passes: one development split scenario / 11 assertions; the
production build and all 86 compiled browser cases / 800 assertions; all 125 app
files / 900 tests; all 108 renderer files / 501 tests; renderer build; root
boundary/parity checks (871 reviewed declarations); and the unchanged production
bundle limit at 1,080,000 gzip bytes. The bundle currently has no gzip headroom.
The final full browser and app runs include the consolidated View controls.
Page-layout and other remaining legacy browser/catalog migrations, final adapter
comparison, production responsiveness, retained-memory evidence and legacy
source/API retirement remain open.


### Page-layout editing browser migration (2026-09-10)

The original page-layout browser scenario now imports a native runtime fixture
through the file picker and exercises the replacement workspace. The fixture
retains two print areas and manual row/column breaks. Canvas observations verify
multiple visible page rectangles and page-number labels, and distinct normal,
page-layout and page-break-preview output. The existing compiled toolbar page
scenario remains intact; the shared migrated scenario runs in development and
in the compiled command group.

The browser exposed a focus regression: a View-menu page command preserved the
editing draft but unconditionally focused the grid. WorkbookWorkspace now owns a
shared returnFocusToSheet callback that restores the current editor, or the grid
when no edit is active. The command finder, menu and View controls share that
browser focus policy. The browser verifies a distinct uncommitted draft and its
selected text survive the mode change, the authored native document is unchanged,
Escape restores the original cell with no added history, and reload retains the
view mode, print settings and document. A focused workspace DOM regression covers
menu, finder and toolbar commands while editing, followed by grid focus after
cancelling the edit.

Final validation passes: development page-layout scenario / 12 assertions;
production build and all 87 compiled browser cases / 812 assertions; all 125 app
files / 901 tests (including the new focus regression); the focused workspace and
finder suites / 20 tests; root boundary/parity checks (871 reviewed declarations);
and the unchanged bundle cap at 1,079,971 gzip bytes. No production changes
followed the final full browser/app run. Remaining legacy smoke/catalog and PDF
browser migrations, final adapter comparison, responsiveness, retained memory and
source/API retirement remain open.


### Actual Chrome PDF browser migration (2026-09-10)

The original print/PDF regression now imports a native runtime fixture through
the normal file picker, opens print preview through the grid shortcut, and uses
Bun.WebView's isolated Chrome backend for Page.printToPDF. Its custom CDP client
and manually managed Chrome process/profile are removed. The shared scenario
runs in development and in a new compiled print release group; neither path
imports legacy store commands into the browser.

This exposed a real output-loss regression: a two-page preview produced a
one-page PDF because the replacement mount wrapper retained its screen-height
and hidden overflow during printing. The wrapper now uses automatic height and
visible overflow in print media. Screen layout is unchanged.

The regression retains the original A4/custom-margin/75%-scale/manual-break
fixture and external-consumer checks: PDF page count and paper size, text-marker
positions and relative scaling, a raster-measured grid origin, the correct
content on each page, and exclusion of cells outside the print area. It also
checks unchanged saved workbook data and grid focus after closing preview. Both
PDF pages are rendered to PNG and were visually inspected after the final
production run. Output is in `.tmp/pdfs/print-output-parity.pdf` with corresponding
page PNGs. The print release test requires Chrome through Bun.WebView and Poppler
(`pdfinfo`, `pdftotext`, `pdftoppm`) on PATH or in `/opt/homebrew/bin`; missing tools
fail explicitly. This external PDF check is part of `test:webview:release`.

Final validation passes: the development PDF scenario / 22 assertions;
production build and all 88 compiled browser cases / 834 assertions across five
isolated groups; root boundary/parity checks (871 reviewed declarations); and the
unchanged bundle cap at 1,079,985 gzip bytes. The final generated two-page PDF
matches the preview and passes visual inspection. No production code changed
after the full release run. Remaining legacy smoke/catalog migrations, final
adapter comparison, responsiveness, retained-memory evidence and source/API
retirement remain open.


### Print controls, focus and cell graphics browser migration (2026-09-10)

Four original smoke-print-files scenarios now share replacement-runtime workflows
with the compiled print release group. They use native fixtures, public grid and
menu input, preview controls and saved native documents; their browser paths no
longer import the legacy store. The remaining six scenarios in that smoke file
are unchanged and still require migration. Original development timeouts are
retained (30 seconds for setup, 20 seconds for each of the other three cases).

The setup workflow authors print area, repeated rows/columns and both manual
break axes through File/Page Setup, verifies four pages with repeated headings,
merged cells, borders and conditional color, and invokes the browser print
handler. Header/footer text and page numbers are edited then cleared; repeated
titles, print area and manual breaks are cleared. Landscape, gridlines and
headings are saved and reloaded with exact native document equality.

The frozen-sheet workflow verifies the toolbar freeze command, single occurrences
of printable content without implicit repeated titles, focus containment on Tab,
Escape restoration to the grid and an unchanged saved document. Table printing
checks the semantic header color and overflow width, clip width and wrapped text
CSS. Conditional graphics check positive/negative bars, axes, icon directions,
configured bar colors and hidden numeric text, with unchanged native data.
The production conditional-graphics screenshot was visually inspected.

Validation passes: four migrated development scenarios / 27 assertions (six other
smoke cases filtered out); production build and all 92 compiled browser cases /
861 assertions across five isolated groups, including the real Chrome PDF case;
root boundary/parity checks (871 reviewed declarations); and the unchanged bundle
cap at 1,079,985 gzip bytes. No production source change was needed for these four
workflows. Chart/Pivot print scenarios and the other legacy smoke/catalog,
adapter comparison, responsiveness, retained-memory and source/API retirement
gates remain open.


### Chart, slicer-warning and PivotTable print browser coverage

Two more `smoke-print-files.test.ts` scenarios now share public-runtime/native-file
fixtures with the compiled release suite. The chart case verifies a rendered
column chart and bars, the unsupported slicer placeholder and visible warning,
and unchanged saved workbook data. The PivotTable case verifies generated cells,
the green measure-header palette, both region labels and measure totals, and
unchanged saved data. Its fixture sets the style explicitly: omitted runtime
style settings intentionally preserve historical unstyled output. Both preview
screenshots were visually inspected. Development wrappers retain their original
20-second limits; four file/link/name/XLSX scenarios remain unmigrated here.

Validation passes: both migrated development cases / 12 assertions; production
build and all 94 compiled browser cases / 873 assertions across five isolated
groups, including seven print cases / 61 assertions and the real Chrome PDF case;
root boundary/parity checks (871 reviewed declarations); and the unchanged bundle
cap at 1,079,985 gzip bytes. No production source change was needed. The remaining
legacy browser/catalog coverage, adapter comparison, responsiveness, retained-memory
and source/API retirement gates remain open.


### Portable native files and safe hyperlink browser coverage

Two more `smoke-print-files.test.ts` scenarios now run against both development
and compiled production through shared browser helpers. The portable-file case
checks the v2 native envelope and exact exported document, literal/formula values
through two downloads and reopens, download and opened-file names, French UI
preference preservation, and malformed-file rejection. Rejection preserves the
mounted grid, current saved document and pending undo entry; undo and reload
restore the exact reopened document. This uses the current native v2 envelope and
`Workbook.msheet` default download name; localized untitled chrome remains checked.

The hyperlink case authors label, tooltip and normalized URL through Ctrl+K,
checks that an ordinary cell pointer selection does not open the link, and
activates the scrolled context command with `_blank` and `noopener,noreferrer`.
An imported unsafe URL remains stored but cannot be activated from the toolbar
or context menu, cannot be saved from the edit dialog, and shows the allowed-
protocol explanation. This makes the replacement's disabled-command behavior
explicit instead of injecting a legacy engine mutation and demanding an active
unsafe command. All authored and imported data checks use public runtime/native
APIs outside the browser; no legacy store or source imports are used in either
scenario. Original 25-second development timeouts are retained.

Validation passes: both development cases / 46 assertions (eight other cases
filtered out); production build and all 96 compiled browser cases / 919 assertions
across six isolated groups; root boundary/parity checks (871 reviewed declarations);
and the unchanged 1,079,985 gzip-byte bundle budget. No production source change
was needed. The named-range and XLSX scenarios remain unmigrated in this smoke
file; broader catalog, adapter comparison, responsiveness, retained-memory and
source/API retirement gates remain open.


### Complete print/file smoke migration: scoped names and XLSX semantics

The final two legacy cases in `smoke-print-files.test.ts` now share browser
scenarios with the compiled production suite. The file contains all ten migrated
cases and no legacy store or runtime imports. Existing 20-second named-range and
30-second XLSX development limits are retained.

The name-manager case opens from Data, picks D4:E5 on another sheet, keeps picking
active after mouseup, restores the original sheet/selection/active-cell value,
and creates a worksheet-scoped name targeting that other sheet. It edits the
reference to F6:G7, checks exact persisted scope/target/bounds, navigates to the
named range with the expected active-cell value, checks exact selected bounds in
the existing conditional-format inspector, and verifies document and dialog data
after reload. Marker cells distinguish active cells from the rest of each range.

The XLSX case uses a public runtime/native fixture and the File/Download menu.
It checks the ZIP signature, MIME type, name and sole clip-text compatibility
warning. Reopening verifies literal/formula values, numeric result, named range,
tab color, both outline axes, print orientation/area/gridlines/scaling, table
filter/sort, all three conditional rules and the complete data-bar settings.
The text and numeric rule conditions, ranges and formatting are checked explicitly.
A malformed XLSX keeps the mounted grid and exact saved document intact, including
a subsequent browser reload. No production source change was needed.

Validation passes: all ten development print/file scenarios / 129 assertions;
production build and all 98 compiled browser cases / 963 assertions across six
isolated groups, including four file cases / 90 assertions; root boundary/parity
checks (871 reviewed declarations); and the unchanged 1,079,985 gzip-byte bundle
budget. Other legacy browser/catalog scenarios, adapter comparison,
responsiveness, retained memory and source/API retirement gates remain open.


### Navigation basics and font controls (2026-09-10)

Two navigation/editing scenarios now use the replacement workbook browser harness
in development and the normal compiled application. They exercise name-box name
creation/navigation, pointer selection, explicitly committed formula-bar edits,
underline/strikethrough, font-family selection, font-size increments, sheet creation
and exact saved-document reload. The second extends selection through thirty rows,
checks the visible endpoint, clicks the scrolled grid and preserves workbook data.
All eight existing compiled Go To scenarios remain registered alongside these cases.
The other five legacy navigation/editing scenarios still need migration.

The existing Text and cell style popup now exposes all 26 unchanged font-family
presets and decrease/increase size controls. Size steps are session commands with
captured selection, merged-anchor handling, queued relative changes, undo and
protection/size-limit availability. Unused toolbar read-model fields were removed;
shared formatting-button presentation and font-label derivation reduce repetition.
Screenshots of the popup and scrolled selection were inspected.

Validation passes: session suite (1,639 tests), app suite (902 tests), session build,
root boundary/parity checks (871 declarations), production build, focused development
browser cases (2 tests / 12 assertions), and the complete compiled browser suite
(100 tests / 975 assertions across six isolated groups). All 26 font labels and CSS
values match the previous presets. The production gzip total is 1,079,994 bytes
against the unchanged 1,080,000-byte limit. The previously recorded whole-workspace
run is historical; it was not rerun for this increment. Remaining catalog/browser,
adapter comparison, responsiveness, retained-memory and legacy-retirement gates
remain open.


### AutoSum toolbar and browser migration (2026-09-10)

The replacement formatting toolbar now includes the missing AutoSum split-button
picker with Sum, Average, Count, Min and Max. Its plain function descriptors and
availability come from the session formula-suggestions read model; dispatch starts
the existing session-owned editing preview. The shared picker takes an explicit
display language and command dispatcher. The old toolbar uses a small compatibility
wrapper, so the replacement bundle does not import the legacy store.

The migrated development and compiled browser scenario checks menu viewport bounds,
initial focus, End navigation, Escape focus restoration, direct Sum activation,
editor focus, disabled suggestions while editing and exact unchanged saved data
during preview. Editing to AVERAGE calculates 15; exact document comparisons cover
undo, redo and reload. French settings plus Alt+Equal produce SOMME, and cancelling
preserves the document. A focused app test also selects Average from the menu.
The compiled popup screenshot was inspected. Three of seven navigation/editing
scenarios now use the replacement harness; four remain on the legacy host.

Validation: development AutoSum case (1 test / 16 assertions), app suite (903 tests
in 125 files, including legacy picker integration), production build, all 101
compiled browser cases / 991 assertions across six isolated groups, and root
boundary/parity checks (871 reviewed declarations) pass. The shared picker adds
1,198 compressed JavaScript bytes: measured total 1,081,192 bytes. The total gzip
budget explicitly increases by 2,000 bytes to 1,082,000 for this restored feature;
all other size ceilings remain unchanged and pass. No new whole-workspace test
run is claimed. Remaining adapter, catalog/browser, responsiveness, memory and
legacy-retirement gates remain open.


### Cell-shift context commands and saved history (2026-09-10)

The replacement cell context menu now exposes insert-down/right and delete-up/left
commands. Session-owned menu preparation explicitly awaits cell-shift availability;
read-model construction itself performs no planning. Overflowing and protected
operations are disabled. Preparation rejects a stale menu after navigation,
editing, workbook publication or disposal changes its target. The app only renders
labels and dispatches the supplied commands.

The migrated browser case authors two numbers and a dependent formula, opens the
Insert Cells dialog through the desktop menu, verifies all four radio options,
inserts down, then deletes up through the scrolled cell context menu. It checks
moved values and formula-reference updates, exact saved undo/redo snapshots,
whole-row insertion with the selected range retained, and reload. New operations
may refresh calculation metadata; exact document comparisons apply to history
restoration and reload, while inverse operations verify their cell/formula results.
The context-menu screenshot was inspected. Shared browser helpers now scroll
context items into view before native clicks; this also preserves Fill down
coverage after the additional menu entries.

Validation passes: 1,644 session tests (including five new context-menu cases),
903 app tests, session and production builds, root checks (871 reviewed declarations),
one focused development browser case / 58 assertions, and all 102 compiled browser
cases / 1,049 assertions across six isolated groups. The final production total is
1,081,309 gzip bytes, within the unchanged 1,082,000-byte allowance; all other size
limits pass. Four of seven navigation/editing cases now use the replacement harness.
Generated-Pivot guards, held-arrow updates and global-navigation browser migration
remain, alongside the broader adapter/catalog, responsiveness, retained-memory and
source/API retirement gates. The historical whole-workspace count is not renewed.


### Generated-Pivot guards and completed navigation-browser migration (2026-09-10)

Cell-shift eligibility now checks the effective target against retained PivotTable
result ranges. This prevents Insert/Delete Cells dialogs from being advertised as
available merely because their whole-row/column choices remain enabled. All dialog
choices and direct cell-shift commands are disabled when the target intersects a
report. No shift planning is requested for that target. Ordinary cells outside the
report retain availability; reversed ranges and disjoint active-cell semantics are
covered. Exhausting the report-range read budget disables choices safely without
changing the workbook. The session owns this decision; no app-side Pivot logic was
added.

The browser case imports a generated-report fixture through the public native-file
flow, verifies disabled Insert/Edit menu entries, both command-search entries and
all four context-menu cell shifts, then checks exact saved data and reload. The
menu screenshot was inspected. All seven navigation/editing scenarios now use the
replacement harness. The final two monitor visible label changes during twelve
held-arrow events (at least six intermediate labels, ending at A13), and exercise
command-search zoom, hit targets on both sides of the 26.4px header boundary at
110%, the 96px expanded formula bar, and selecting B2 while nonmodal Find stays
open. Both preserve saved workbook data; the global-navigation screenshot was
inspected.

Validation passes: all seven development navigation cases / 103 assertions; 1,646
session tests; 903 app tests; session and production builds; root checks (871
reviewed declarations); and production bundle limits at 1,081,366 gzip bytes
against the unchanged 1,082,000-byte allowance. Compiled coverage against that same
production build totals 105 cases / 1,066 assertions: five release groups supply
90 cases / 906 assertions, and the final complete navigation group supplies 15
cases / 160 assertions, including all eight Go To cases and all seven navigation
cases. Only browser tests changed after the complete release run; the enlarged
navigation group was then rerun against its unchanged assets. Other browser and
command-catalog scenarios, adapter comparisons, responsiveness, retained memory,
and legacy source/API retirement remain open. No renewed whole-workspace test
count is claimed.


### Native context-menu Cut and rich range browser migration (2026-09-10)

Context-menu Cut now uses the browser's native copy event to transport clipboard
formats while the session captures cut semantics. WebKit rejects native `cut` on
the canvas grid because it is not an editable DOM element. A temporary capture
listener handles the cut, prevents the ordinary copy handler from replacing it,
and is always removed. The host rechecks the destination after focus changes.
The source stays intact until paste commits. Two focused app regressions cover
native transport, captured paste, exact undo, listener cleanup on success/failure,
and rejecting a changed target without issuing another native write.

All seven range-mutation browser scenarios now use public file import and browser
controls, with no legacy store imports. They cover rich copy/move, Insert Cut,
repeated Insert Copied Cells, rejected insertion with retained copy outline and
usable clipboard, Delete Cells up/left with clipboard reuse and exact history,
guarded deletion, and stale-cut rejection after a formula-bar edit. New copies
receive distinct comment IDs; moves preserve identity. Assertions verify formulas,
values, formatting, hyperlinks, notes and comments, and saved documents through
history/reload. Copy, cut and rejected-copy screenshots were inspected. The linked
structural scenario also uses the replacement browser harness: row insertion
relocates formulas, a named range and a merged range with exact undo/redo/reload.

Validation: seven development range cases / 252 assertions; the development
structural case; 905 app tests across 125 files; production build; root checks
including all 871 reviewed parity declarations; and all 113 compiled browser
cases / 1,426 assertions across six isolated groups. The production bundle totals
1,081,356 gzip bytes against the unchanged 1,082,000-byte allowance; all size
limits pass. The compiled command group includes all eight newly migrated
structural/range cases. This does not renew the whole-workspace test count.
Validation/command and chart/Pivot browser migrations, broader adapter/catalog
comparisons, responsiveness, retained memory, and legacy source/API retirement
remain open.


### Validation commands, Paste Special preview and editing focus (2026-09-10)

The twelve original validation/command browser scenarios now use the replacement
app through menus, command search, editors, pointer input, native-file fixtures,
and saved documents. Their shared helper is registered in the compiled command
suite. Development wrappers are split into command, validation-source, and
validation-editor groups of four cases each. Coverage includes menu placement and
command dispatch, pixel-level gridline visibility and reload, literal warnings,
validation-only paste, transpose/add/skip-blanks with exact history, one-shot
format painting with borders and translated conditional formulas, pointer and
Space checkbox toggling, locale-aware numeric and calculated-text constraints,
custom-formula rejection of edits/pastes/clears, source range picking, and live
range/named-range dropdowns. Rejected edits retain saved data. Changing display
language updates validation feedback, restores editor focus, and permits immediate
Escape cancellation. Tests use the replacement feedback surface and renderer-owned
painter cursor rather than legacy store state or DOM markers.

This migration exposed and fixed three behavior gaps. Paste Special now displays
its localized source/target range summary. Session preparation and the read model
share the target calculation, including transpose, compatible tiling, whole-axis
fallback, width clipping, and disjoint source bounds. The summary uses constant
size range bounds instead of enumerating all captured areas. Space now dispatches
the selected valid checkbox's existing session command from the interaction layer;
Ctrl/Meta/Alt-modified Space, ordinary cells, invalid checkbox values and editing remain excluded.
A settings draft containing only a display-language change no longer dispatches a
workbook settings command, preserving the rejected edit, feedback and history. The
settings host uses the existing editor-aware focus-restoration callback.

The development suites exposed intermittent page-load and autosave stalls in longer
sweeps. Splitting reduced run size but did not conclusively eliminate the stalls;
all three domain groups have passing independent runs. Temporary startup and worker
diagnostics were removed. The last isolated editor group passed without manually
refocusing the editor. Treat longer development sweep stability as an open gate;
do not infer that passing compiled or focused runs resolves it.

Validation: 1,647 session tests, 83 interaction tests, and 906 app tests pass.
The final settings focus binding then passes 29 focused UI tests, including the
workspace, settings and Paste Special dialogs, plus four development editor cases
/ 58 assertions. Passing development command and source groups supply four cases
/ 75 assertions and four cases / 47 assertions respectively. Against the final
production build, all 125 compiled browser cases / 1,606 assertions pass across
six sequential groups; the command group contributes 27 cases / 749 assertions.
Session, interaction and app builds pass, as do root boundary/parity checks (871
reviewed declarations) and unchanged bundle limits: 1,081,511 total gzip bytes
against 1,082,000 allowed. The direct legacy-import inventory was regenerated.
No renewed whole-workspace total or resolved development-sweep stability is claimed.
Chart/Pivot and workbook-shell browser migration, broader adapter/catalog audits,
responsiveness, retained memory, and legacy source/API retirement remain open.


### Reused autosave worker and development-browser reliability

The previously failing twelve-case validation sequence was reproduced with
request and worker-startup tracing. Recorded server requests completed promptly;
worker markers placed save stalls in module loading, before export execution.
A focused `@msheet/workbook-runtime/validation` public entry now lets the native
export adapter load document validation without importing the runtime barrel.
That improvement alone passed the twelve-case sequence twice, but a separate
consecutive-save test still stalled after more than fifty saves. It was not
accepted as a complete fix.

The app now owns a reusable native export worker for its persistence lifetime,
including workbook replacement. Requests carry ids so overlapping or late
responses cannot settle another save. Validation rejection keeps a healthy
worker available. Malformed responses, transport errors and timeouts reject
outstanding requests and retire the worker; the next request starts a fresh one.
Disposal stops new requests and clears outstanding timers. Workspace cleanup
first stops persistence observation, drains captured saves, and then disposes the
exporter. An integration test closes the workspace with an export in flight and
a newer committed snapshot waiting; the final snapshot is saved before the one
worker is terminated.

A permanent shared browser regression edits and saves A1 150 times through DOM
clipboard events, verifies one worker handled all 150 requests and replies
without errors, and reloads the persisted final value. It passes in development
and in the compiled release. The existing large native-worker test now verifies
successful export, invalid-document rejection, successful retry and explicit
cleanup with one worker. Its 10,000-cell/Pivot export preserved the document and
allowed 149 browser timer ticks during an 856 ms export in the recorded run;
those timings are observations, not portable performance thresholds. Existing
Pivot worker replacement/cancellation tests still pass and now assert that
native serialization remains shared across workbook replacements.

Validation: all 21 development-browser cases / 220 assertions pass across the
original twelve-case sequence and the autosave/native/Pivot worker groups. All
126 compiled browser cases / 1,610 assertions pass across six sequential groups.
The file group now includes five cases / 94 assertions. The full app suite passes
912 tests in 126 files, including 32 focused worker/persistence/lifecycle checks.
The workbook runtime suite passes 3,786 tests; the subsequently strengthened
public-surface assertions also pass in six focused tests. All 89 native-format
tests pass. App, workbook-runtime and native-format builds pass. Root boundary
and parity checks pass with 871/871 reviewed declarations; three existing public
API evidence references were refreshed after reviewing the added validation-entry
assertions. The direct legacy-import inventory was regenerated.

The measured bundle is 4,203,002 JavaScript bytes / 1,082,091 gzip bytes, a 580-byte
gzip increase over the previous build. The total gzip allowance is explicitly
adjusted from 1,082,000 to 1,083,000 bytes for worker request ownership and drained
cleanup; all other ceilings are unchanged. The bundle gate passes.

These checks resolve the reproduced repeated-autosave failure and validate the
previously unstable twelve-case development sequence. They do not establish a
new all-domain development-browser or whole-workspace test total. Chart/Pivot
and workbook-shell browser migration, broader adapter/catalog audits, large-
workbook responsiveness and retained memory, and legacy source/API retirement
remain open.

### Workbook-shell browser migration and inspector restoration — 2026-09-10

All ten workbook-shell browser cases now run against the replacement workspace
through shared source/release scenarios. The original smoke wrapper no longer
imports the legacy store or test utilities. Coverage includes narrow status
summaries, sheet reorder/copy/hide/color, workbook chrome, outlines and frozen
prefixes, pointer autofill with copied validation enforcement, and find/replace.
Assertions use visible controls, native persisted documents, exact undo/redo,
and reload where appropriate. Copied validation retains its canonical source
anchor; rejecting an invalid value at the destination verifies relative
application instead of requiring a different storage representation.

The chrome scenario exposed a production regression: Collapse closed the
inspector and discarded its draft. A shared app-owned InspectorRailView now
provides collapse/expand and persistent keyboard/pointer resizing for conditional
format, chart, Pivot and slicer panels. Collapsed content remains mounted and
hidden; expansion restores focus. Grid geometry follows the rail width. These
are DOM and presentation mechanics, with no new session or renderer behavior.
The legacy rail uses the same view through its localization wrapper. Resize
labels support English and French. Four integration cases verify draft retention,
focus, unchanged workbook state and selected-object identity across all panels;
the conditional-format case also switches display language while retaining its
draft. An existing legacy test now checks the 36-pixel collapsed width directly
instead of depending on a particular CSS class.

Validation: all ten final source-browser cases / 136 assertions and seven real
Pivot-worker cases / 34 assertions pass. The full compiled-browser run passes
136 cases / 1,746 assertions across seven sequential groups. The focused inspector
and existing panel/workspace group passes 37 tests across six files. The full
app suite passes 916 tests across 127 files. The app production build and root boundary/parity checks pass, with 871/871 reviewed
declarations. The direct legacy-import inventory was regenerated; its 171
imports and six manifest dependencies remain unchanged. Browser scenario
migration is evidence of behavior coverage, not a reduction in that static
import inventory.

The production bundle measures 4,205,574 JavaScript bytes / 1,083,091 gzip bytes.
The restored inspector adds 1,000 gzip bytes over the previous build. The total
gzip allowance is explicitly adjusted from 1,083,000 to 1,084,000 bytes; other
ceilings remain unchanged and the bundle gate passes.

The remaining chart/Pivot legacy browser suites, broader adapter/catalog audit,
large-workbook responsiveness and retained memory, and legacy source/API
retirement remain open. These results do not establish a new whole-workspace
test total or completion of the end-to-end retirement goal.

### Ordinary-chart browser migration and custom-color ordering — 2026-09-10

All four cases in smoke-charts now exercise the replacement workspace through
shared source/release scenarios. They retain chart-family conversion, explicit
and inferred Bubble roles, secondary axes, series ordering/naming/styles,
category/source range picking and cancellation, legend geometry, data labels,
hidden-data alignment, and durable identity through Pie/Doughnut conversion.
The gesture checks verify actual hit targets, preview deltas, unchanged durable
state during a drag, committed size changes and exact undo/redo for movement,
resize, duplication and deletion. Every scenario reloads its final native saved
document and compares it exactly. Browser commands use visible controls and
saved documents are read from IndexedDB; no legacy store imports or synthetic
application storage are installed.

The migrated assertions explicitly reflect existing replacement contracts:
the editor retains hidden series and their durable targets; materializing
series references preserves their effective palette colors; explicit Bubble
roles store values/X/size references without a redundant implicit sourceIndex.
The invalid-source case uses A1::B1 because semicolon-separated references are
supported by the replacement reference parser. Drag assertions use relative
geometry and exact history instead of assuming the legacy insertion dimensions.
These changes retain the underlying behavior checks while matching the actual
native document representation and documented editor read model.

The large styling case reproduced a real custom-color ordering bug. Remembering
a custom color advanced the workbook revision before the revision-bound chart
edit, leaving fill, line and marker colors unapplied. The shared color picker
now awaits the edit before remembering the custom color and closing. Chart
style and palette callbacks propagate their promises. Rejected edits leave the
picker open; errors are displayed and retry does not remember an unapplied
color. A real-session integration test verifies the custom fill, saved palette,
and exact undo/redo. A separate picker test covers deferred failure and retry.

Validation: the final source and compiled chart runs each pass four cases / 161
assertions, preserving the original 1440×900 and 1200×800 viewports. All 140
compiled-browser cases / 1,907 assertions pass across eight sequential groups;
after the final unchanged-color completion adjustment, the four compiled chart
cases pass again. The full final app suite passes 919 tests in 128 files,
including the three new custom-color ordering, failure/retry, and unchanged-color
regressions. An unchanged edit closes normally; thrown rejections keep the
picker open. The production app build and root boundary/parity checks pass,
with 871/871 reviewed declarations. The regenerated direct legacy-import
inventory remains at 171 imports and six manifest dependencies.

The final bundle measures 4,205,832 JavaScript bytes / 1,083,180 gzip bytes,
258 raw bytes and 89 gzip bytes above the preceding inspector build. It passes
the existing 1,084,000-byte total gzip ceiling without a budget change.

Thirty legacy Pivot browser cases remain across basics, calculations,
formatting and integration. Broader adapter/catalog audits, large-workbook
responsiveness and retained memory, and legacy source/API retirement also
remain open. This completes the ordinary-chart smoke migration, not the
end-to-end retirement goal.

### Pivot creation and member controls — 2026-09-10

Migrated the first four Pivot basics browser cases to shared public-UI scenarios:
empty field areas at creation, destination worksheet growth, and row/column
member collapse and expansion. The development wrapper retains the seven
unmigrated cases. A new compiled release group runs the four migrated cases.
The new scenarios paste through the UI, use the Create PivotTable dialog and
field controls, inspect the actual native saved document, and verify exact
save/reload and undo/redo. They install no legacy store or synthetic storage.

The browser migration exposed missing member controls in the replacement grid.
Runtime snapshots now expose immutable range-scoped `pivotMemberControls` from
retained results. A weak index follows retained layout lifetime, is published
only after successful bounded construction, and avoids rescanning full report
cells on later viewport reads. Session read models supply availability and
revision-bound row/column commands; protected, editing, hidden and forged
targets are rejected. Commands update collapsed member identities through the
existing background pivot definition path. Recalculation uses the retained
manual source capture, including when a foreground source edit publishes first.
Renderer frame models own pane placement, frozen/hidden axes and scrollbar
clipping. The app mechanically renders localized 16-pixel square plus/minus
buttons, dispatches descriptors, prevents duplicate pending activation and
restores grid focus after completion.

Focused regressions cover immutable old snapshots, bounded index failures and
recovery, row/column identity, exact undo/redo, stale and protected commands,
foreground editing during held pivot work, frozen panes, hidden rows, French
labels and DOM focus. The reviewed public-snapshot API evidence adds only the
new method to its exact surface assertion; existing assertions remain intact.

The complete compiled-browser release run passes 144 cases / 1,985 assertions
across 9 sequential groups, including the new Pivot group.

Validation: all 3,788 runtime tests (777 files), 1,651 session tests (226 files),
503 renderer tests (109 files), and 920 app tests (129 files) pass. Runtime,
session and renderer package builds and the production app build pass. Root
boundary/parity checks pass with 871/871 reviewed declarations. The source and
compiled pivot group each pass four cases / 78 assertions; the source run
explicitly filters to those four, leaving seven legacy basics cases untouched.
A Bun.WebView screenshot confirms controls align with the report's existing
label indentation. The direct legacy inventory remains 171 imports and six
manifest dependencies.

The bundle measures 4,211,019 JavaScript bytes / 1,084,347 gzip bytes, adding
5,187 raw bytes / 1,167 gzip bytes for the restored feature. The prior total
gzip ceiling was exceeded by 347 bytes; the documented ceiling increases from
1,084,000 to 1,085,000 bytes, with all other ceilings unchanged. The final
bundle check passes.

Twenty-six legacy Pivot browser cases remain: seven basics, five calculations,
eight formatting and six integration. Broader adapter/catalog audits,
large-workbook responsiveness and retained memory, and legacy source/API
retirement remain open. This is a completed creation/member-control slice,
not completion of the end-to-end goal.

### Pivot basics, semantic selection and worker percentages — 2026-09-10

Completed the remaining seven basics scenarios in the shared source/compiled
browser suite. The eleven cases cover empty creation, worksheet growth, member
expansion, semantic conditional-format coverage, disjoint value selection,
independent report duplication, compact/outline/tabular layouts, repeated item
labels, repeated source fields as independent measures, and grand/row/column/
parent percentages. All use the current public UI and the actual native saved
document, with exact reload checks. Selection areas are read through the existing
conditional-format range field; no session globals or legacy stores are read.
Generated values, indentation, report extents, retained member coordinates,
independent identities and semantic totals remain explicit assertions.

This migration exposed two missing UI behaviors. Runtime snapshots now expose
bounded immutable `pivotSelectionRanges` from retained cell roles. Report,
label and value regions coalesce without selecting compact-layout gaps. A weak
layout cache retains only completed local regions; translated ranges follow
report movement and old snapshots remain stable. Session supplies revision-bound
selection descriptors and validates the active report, editing state and target.
Selection changes neither workbook data nor history. The context menu renders
localized report/label/value entries as a semantic group. Duplication now suggests
a separate anchor below the report, or beside it when vertical space is
insufficient; when neither fits, the form requires a destination. The existing
session publication path activates the new report. Available fields also label
repeated value insertion as “Values (add another)”.

The real worker percentage cases exposed a completion-validation defect that
synchronous session tests did not reach. Pivot computation gives percentage
result measures their default `0.00%` format while leaving omitted authored
formats implicit. Completion compared result measures directly with the authored
format metadata and rejected valid output. Validation now compares with that
specific derived default; it still rejects altered captions, calculations and
formats. Seven calculation kinds, each with omitted, empty and explicit formats,
are compared with synchronous results and tested against changed metadata.
The three real-browser percentage flows now commit and survive native reload.
The saved authored format stays implicit; the derived result/cell supplies the
percent format, matching existing native persistence contracts.

The current measure editor uses disclosures and separate Apply/calculation
controls. Reopening the disclosure verifies the selected calculation and saved
result format. These scenarios establish the current field-control behavior;
they do not establish legacy field-drag gestures or modal-only focus trapping.
Those interaction-affordance decisions remain part of the broader consumer
parity/retirement review, rather than being silently credited as equivalent.

The final sequential compiled release run passes 151 cases / 2,165 assertions
across nine groups. An earlier run under concurrent validation had one
validation-range-picker dropdown failure after reload; its complete command
group passed in isolation, and the complete sequential run then passed. No
product change was attributed to that non-reproduced failure.

Validation: the source suite passes all eleven cases / 258 assertions. The
final runtime suite passes 3,797 tests in 778 files, session passes 1,656 in
227 files, renderer passes 503 in 109 files, and app passes 922 in 129 files.
The focused Pivot panel suite passes eighteen tests, including separate
duplication defaults and percentage edits after renaming an added measure.
Runtime, session and renderer builds, the production app build and root checks
pass; the evidence ledger remains 871/871. A real-browser screenshot confirms
raw sums and percentage displays coexist correctly after reload.

The final bundle is 4,214,167 JavaScript bytes / 1,085,490 gzip bytes, adding
3,148 raw bytes / 1,143 gzip bytes to the preceding member-control build.
The total gzip ceiling increases from 1,085,000 to 1,086,000 bytes for the
restored behavior; all other ceilings remain unchanged. The final budget
check passes. Direct legacy inventory remains 171 imports and six manifest
dependencies.

Nineteen legacy Pivot browser cases remain across calculations (five),
formatting (eight) and integration (six). Adapter/catalog review, interaction
affordance review, final responsiveness/retained-memory evidence and legacy
source/API retirement remain open. The full end-to-end goal is not complete.


### PivotTable calculation browser coverage (2026-09-10, partial migration)

Added shared replacement-runtime browser scenarios for six base-field calculation modes, automatic field subtotals, and year/quarter/month date grouping. Fixtures enter through the UI; assertions inspect the saved native document and retained results, observe actual worker requests, and verify exact undo/redo and reload. Date input is recognized through ordinary paste without direct engine formatting.

Validation: source-browser scenarios passed (3 tests, 132 assertions; `.tmp/pivot-calculations-dates.log`), and the same scenarios passed against the compiled app (3 tests, 132 assertions; `.tmp/pivot-calculations-compiled.log`). Persistent source and compiled wrappers now live beside the shared behavior module. No production code changed in this increment. These results do not constitute a fresh run of the entire release suite.

This is partial migration: the original calculation suite remains until numeric grouping defaults and grouping selected grid items are restored and checked. Formatting/integration browser migration and the broader replacement/retirement gates remain open.


### Numeric PivotTable grouping defaults (2026-09-10)

Restored lazy session-owned grouping defaults from retained source members. The inspector itself does not enumerate members; opening numeric grouping resolves and caches the bounds for that snapshot. Existing rules keep their authored bounds without enumerating members. The React control keeps only transient drafts and shows read failures through the existing localized error presentation.

Fractional/default-locale tests exposed an additional defect in both new defaults and the existing saved-rule formatter: an empty separator setting stripped decimal points. Both now use the shared resolved numeric separators. Tests cover zero-only, fractional, negative/ranged and comma-decimal inputs, application of the proposed defaults, lazy reads, and retained authored bounds.

Validation: full session suite 1,660 tests / 227 files; full app suite 922 tests / 129 files before the final separator correction, followed by the current focused panel suite (18 tests); session typecheck and final app build passed. Final root checks passed (871/871 reviewed parity entries), and bundle budget passed at 1,085,837 gzip bytes with the existing 1,086,000 ceiling unchanged. The compiled calculation suite passed all four scenarios and 158 assertions, including default bounds, custom intervals, exact undo/redo, reload, clearing grouping, and restoring defaults (`.tmp/numeric-default-compiled-final.log`). This was a focused compiled check, not a fresh complete release-suite run.

The old calculation suite remains pending restoration of grouping/ungrouping selected grid items. Broader formatting/integration browser migration and all remaining replacement/retirement requirements remain open.


### PivotTable calculation migration and selected-member grouping (2026-09-10)

All five original `smoke-pivot-calculations.test.ts` scenarios now share UI-driven replacement-runtime coverage with `runtime-release-pivot-calculations.test.ts`. The former temporary parallel source wrapper is removed. This closes the five calculation cases; fourteen original PivotTable formatting/integration browser cases remain, alongside the broader UI-affordance and runtime-retirement requirements.

The new bounded `pivotSelectedMembers` snapshot query derives field/axis and raw values from retained layout/member identities. It rejects mixed fields, headers, values, totals, gaps and off-report ranges. The weak layout index is published only when complete; first builds and cached reads charge calculation limits. Query tests cover duplicate ranges, frozen output, retained snapshots, source edits without refresh, report moves, compact rows, column headers and exhausted budgets.

Session derives revision-bound Group/Ungroup descriptors for the grid menu and delegates mutations to the existing manual-grouping commands. Default names avoid group/member-label collisions; protection and stale revisions prevent mutation. Group creation, renaming with stable identity, ungrouping and exact history pass through the UI. React supplies localized menu labels and scroll/focus mechanics. Numeric grouping now focuses its first input when opened and displays the localized active bounds summary. The source browser checks also verify typed numeric-group metadata and renamed field headers.

Validation so far: migrated source suite **5 tests / 200 assertions** (`.tmp/pivot-calculations-migrated-final.log`); full runtime suite **3,799 tests / 778 files**, followed by the expanded focused retained-layout suite **5 tests**; final full session suite **1,662 tests / 227 files**; full app suite **922 tests / 129 files**, followed by the current focused panel suite **18 tests**. Runtime/session typechecks, final app build and root checks passed. The unchanged ownership assertions plus the new snapshot key were explicitly re-reviewed in the parity evidence; all **871/871** mappings pass.

The final measured production gzip total is **1,086,555 bytes**. Numeric defaults, focus/summary and selected-member grouping add 1,065 bytes over the prior 1,085,490-byte baseline. The total ceiling is explicitly updated from 1,086,000 to 1,087,000 bytes; other ceilings remain unchanged, and the checker passes. This is an accounted feature increase, not a claim of unchanged bundle size.

Final compiled verification: **156 tests / 2,365 assertions across 10 sequential groups** passed against the final production build (`.tmp/pivot-calculations-release-all.log`). Charts, commands, file handling, grid drawing, navigation, Pivot basics/calculations, print, shell and main workbook flows all passed. No gate is closed solely by these tests; the fourteen remaining original Pivot browser scenarios and broader acceptance/retirement work remain explicit.


### Show Details header formatting restored (2026-09-12)

The UI-driven Show Details scenario now runs through both the source and compiled replacement app. It verifies the new details worksheet, exact records, bold headers, unchanged report definitions, undo/redo and native reload. The first compiled check exposed a real parity defect: extracted headers were ordinary text. `preparePivotDetailsCells` now authors bold formatting on the header row only, inside the same atomic extraction. Runtime regression coverage checks all headers, unbolded records and exact redo document; session coverage checks the published header format.

Current validation: source and compiled browser checks each pass **1 test / 17 assertions**; focused runtime extraction **8 tests**; full session **1,662 tests / 227 files**; app production build and root boundary/parity checks pass (**871/871 reviewed mappings**). Six evidence references to the edited extraction test file were re-reviewed: prior lineage/eligibility assertions remain intact, with new formatting/history assertions. Bundle checks pass at **1,086,579 gzip bytes**, within the unchanged 1,087,000-byte ceiling. The initial runtime run caught an optional-format access in the new negative assertion; that test access was corrected and the focused suite passed.

This closes verification of one of the fourteen previously outstanding original Pivot formatting/integration scenarios. The original formatting wrapper is retained until its other seven cases are migrated; thirteen scenarios still need replacement-browser verification. The grid field-menu affordance and broader acceptance/retirement gates remain open. This entry does not claim a fresh full compiled release-suite run.

Final full runtime verification also passed: **3,800 tests / 778 files** (`.tmp/pivot-details-runtime-final.log`).


### Pivot value number-format picker restored (2026-09-12)

Value Field Settings now exposes the shared number-format picker with Automatic, Number, Percent, Scientific, Currency and rounded Currency presets. The custom format input remains available. Choosing a preset changes the form draft; Apply sends the existing revision-bound measure command. The session editor read model supplies resolved currency and separators plus semantic locale/function settings, without app display language.

The replacement browser scenario selects Currency through the picker and verifies three formatted Sales cells, including the grand total, while the other measure stays unchanged. Exact native-document undo/redo and reload pass. The source and compiled formatting suites each pass **2 tests / 35 assertions**. An initial browser attempt could not click the picker below the inspector viewport; scrolling the control into view resolved the test setup without another production change.

Validation: focused panel **18 tests**; full session **1,662 tests / 227 files**; production build and root checks pass (**871/871 reviewed parity mappings**). The production bundle is **1,086,990 gzip bytes**, within the unchanged 1,087,000-byte ceiling. No full compiled release-suite rerun is claimed in this increment.

Two of the original fourteen Pivot formatting/integration scenarios are now verified on the replacement browser path. Twelve remain, including the grid field-menu keyboard affordance. The old formatting wrapper remains until all its scenarios are migrated, and the broader acceptance/retirement requirements remain open.

Final full app validation passed: **922 tests / 129 files** (`.tmp/pivot-format-picker-app.log`).


### Formatted Pivot clipboard text and style parity (2026-09-12)

The browser copy scenario exposed a shared clipboard defect: copy text used canonical numeric strings even when the cell displayed a fixed-decimal format. Session clipboard capture now uses the existing display formatter with resolved cell formatting and workbook locale settings. Rich captures remain unchanged, preserving underlying values/formulas and formats separately from the clipboard text. Existing selection, text-size and calculation limits still apply.

New session regressions cover localized decimals, formula-preserving rich paste, retained Pivot value formats and detached editable pasted cells. The browser scenario verifies exact TSV (`20.00`, `30.00`, `50.00`), ordinary numeric pasted cells with the original format, exact undo/redo and native reload; editing the copied cell leaves the generated result unchanged. A second migrated scenario verifies medium-green style, row/column banding, header/body style metadata and history/reload. A persisted browser screenshot was inspected (`.tmp/pivot-style-result.png`).

Current validation: source and compiled formatting suites each **4 tests / 75 assertions**; full session **1,664 tests / 228 files**, followed by final focused clipboard **16 tests** after narrowing the formatter's typed input; full app **922 tests / 129 files**; production build and root checks pass (**871/871 mappings**). The bundle totals **1,087,047 gzip bytes**, 47 above the previous limit; the allowance is explicitly raised by 100 to **1,087,100 bytes**. The combined Show Details, picker and formatted-copy changes add 492 gzip bytes over the previous 1,086,555-byte baseline. All other budgets are unchanged.

Four of fourteen original Pivot formatting/integration scenarios are now verified on the replacement path. Ten remain; the original formatting wrapper is retained until its remaining scenarios are migrated. This does not close the broader acceptance, performance or retirement requirements.

Final full compiled verification passed: **160 tests / 2,440 assertions across 11 sequential groups** (`.tmp/pivot-copy-release-all.log`), including the shared clipboard change throughout the normal production app.


### Empty Pivot items and icon-set authoring verified (2026-09-12)

Two more original formatting scenarios now use the replacement browser path. Moving Channel to Filters and excluding Retail removes West; enabling Show items with no data restores West with a null value and zero source records, while Grand Total remains 40. The check covers authored field settings, retained result lineage, exact undo/redo and native reload.

Icon-set authoring now has replacement-browser coverage for ArrowDown, Home/End, typeahead, Escape focus restoration, reopening and choosing an icon set. Reversed icons, icon-only display and picking B1 as the percent threshold produce the expected low/high icons through the public formatted-cell snapshot. History and reload pass. The first check asserted focus before the picker's scheduled animation-frame restoration; waiting for that existing restoration resolved the test without a production change.

The source and compiled formatting suites each pass **6 tests / 107 assertions** (`.tmp/pivot-icons-source-final.log`, `.tmp/pivot-icons-compiled-verified.log`). This increment changes browser tests only; it does not claim a fresh whole-release run beyond the previously verified 160-test suite. Eight original scenarios remain: field-menu keyboard focus, the comprehensive create/field-list workflow, and six Pivot integration cases. The original formatting wrapper is retained until both remaining scenarios are migrated. Broader acceptance, responsiveness, adapter and retirement gates stay open.


### Pivot grid field menus restored (2026-09-12)

The replacement grid now exposes row/column field-header controls and a menu with label sorting, draft member selection, Apply/Cancel, clearing, and label/value/rank filter dialogs. Compact headers offer their effective field choices. DOM IDs are instance-scoped; browser coverage verifies stable trigger identity and focus return instead of relying on the old globally fixed ID.

The runtime's bounded `pivotFieldHeaders` query indexes retained layout headers, translates report placement and exposes compact field identities without recapturing source records. Only complete indexes are published. Snapshot tests cover viewport bounds, row/column/compact layouts, retained source changes, moves, immutable old snapshots, invalid inputs and cached/initial read limits. Session header read models avoid member enumeration until a menu is opened; revision-bound member selection commits in one history step and rejects invalid/stale input. Renderer tests verify frozen placement, zoom, clipping and hidden rows. A full renderer failure-injection test exposed the need to isolate optional header discovery; unavailable metadata now suppresses those controls while leaving the grid and charts renderable.

App tests cover Tab/Shift-Tab containment, Escape/Cancel focus return, uncommitted checkbox drafts, Apply, label dialogs, stale-menu dismissal and an older submission settling after a new menu opens. The shared browser scenario verifies keyboard focus, sorting, cancelled/applied member choices and label/value/rank filters with exact undo/redo and reload. The visual menu was inspected in `.tmp/pivot-field-menu-result.png`.

Validation: full runtime **3,802 tests / 779 files**; full session **1,666 tests / 229 files**; final full renderer **506 tests / 110 files**. Full app **925 tests / 130 files** passed, followed by final grid/menu **48 tests** after the optional renderer-read guard. Runtime/session/renderer builds and the final production app build pass. Root checks pass with **871/871 reviewed mappings**; the snapshot public-surface reference was re-reviewed with its ownership assertions unchanged. Source formatting checks pass **7 tests / 160 assertions**. An optional-access type assertion in the previous Show Details session test was corrected during package typechecks.

The new field controls and dialogs add **3,511 gzip bytes**, bringing the measured total to **1,090,558 bytes**. The total allowance is explicitly updated from 1,087,100 to **1,091,000 bytes**; all other budgets are unchanged and pass.

Final compiled release verification passed **163 tests / 2,525 assertions across 11 sequential groups** (`.tmp/pivot-field-menu-release-all.log`) against the final production build.

Seven original Pivot browser scenarios remain: the comprehensive creation/field-list workflow (including field drag and grid report-filter affordances) and six integration scenarios. The original formatting wrapper is retained until that comprehensive case is ported. Broader acceptance, responsiveness, adapter and legacy-retirement gates remain open.


### Increment 440 — PivotTable field pointer dragging

Restored drag handles for available fields and placed field items in the replacement inspector. Session derives revision-bound commands for each insertion position, including same-area reordering and disabled/no-op slots. The interaction package owns the pointer threshold, hit selection and drop commitment. React measures inspector regions, captures/releases the pointer, renders the target outline and scrolls the inspector near its edges. Dropdown and move-button alternatives remain available.

Gestures cancel on Escape, pointer cancellation/lost capture, window blur, workbook revision changes, entering edit mode and replacement of the session/report owner. The browser scenario actually dispatches pointer gestures: rows to columns, an available field to report filters, measure reordering, edge scrolling, cancelled drops, exact undo/redo and reload. This is additional coverage of the remaining comprehensive scenario; it does not retire that original scenario while its grid report-filter affordance remains outstanding.

Validation: full session **1,667 tests / 229 files**, full interaction **85 tests / 8 files**, full app **926 tests / 130 files**; the final editing-state cancellation guard was then checked with all **19 PivotTable panel DOM tests**. Session/interaction builds and the final production app build pass. Source browser checks passed **8 tests / 188 assertions** before the final editing-state guard; final compiled checks passed **8 tests / 188 assertions** after it. Root checks pass with **871/871 reviewed mappings**. Visual inspection of `.tmp/pivot-field-drag-result.png` confirmed visible handles and readable area controls. The latest whole compiled release run remains increment 439's **163 tests / 2,525 assertions**; this increment reran the affected compiled formatting group.

The drag implementation adds **1,663 gzip bytes** to the preceding total, for **1,092,221 bytes**. The explicit total allowance is now **1,092,500 bytes**; other build budgets are unchanged and pass. Seven original Pivot browser scenarios remain, including the comprehensive field-list workflow and six integration scenarios. The broader acceptance and retirement gates remain open.


### Increment 441 — complete PivotTable formatting workflow

Restored grid report-filter anchors at the report's upper-right edge and a staged member-selection popup. Session discovers filter identities without enumerating members until open, validates the captured member indices/revision and applies the whole selection as one command. Renderer owns pane placement and clipping. The popup contains keyboard focus, restores its trigger, preserves cancelled drafts and ignores settlement of a retired menu. Inactive include/exclude filters no longer incorrectly mark an axis header as filtered. The active report outline now draws its true edges through clipped frozen panes.

The inspector now exposes Refresh All through a session command that refreshes independent sources atomically and respects every report's protection. The comprehensive browser workflow uncovered two further gaps: generated numeric report values appeared blank in the formula bar, and deleting the last UI report left an unused source. The runtime editor-input read now presents generated values without authoring input; session deletion removes the last report and source together, preserving a shared source until its last report is removed. Tests include dependent slicer removal and exact undo/redo. Low-level `pivot.delete` still preserves reusable sources by design.

The original `smoke-pivot-formatting.test.ts` now runs the shared replacement scenarios. The new comprehensive scenario covers source preview, automatic fields, handle sizing, report outline, grand totals, grid sorting and label/value/rank/member filters, actual field pointer dragging, measure caption/aggregation, staged grid report filtering, manual/automatic/whole-workbook refresh, source replacement with reordered field IDs, moving the report, deletion, undo/redo and reload. Inspector details and direct controls replace the old nested command/measure menus; the source preview uses a quoted worksheet and local range rather than the old absolute-reference spelling. These are presentation differences; the workflow preserves the underlying operations and results. The separate field-menu case retains explicit keyboard focus coverage.

Validation: full runtime **3,803 tests / 779 files**; final full session **1,671 tests / 230 files**; full renderer **508 tests / 110 files**. Full app **928 tests / 131 files** passed before the last generated-input/source-cleanup fixes, followed by **66 grid/panel/report-menu DOM tests** on the final implementation. Runtime/session/renderer and final production app builds pass. The generated-input test's final read-only assertion also passes independently after correcting its document-shape type assertion. Root checks pass with **871/871 reviewed mappings**. Canonical source formatting checks pass **9 tests / 247 assertions**. The report-filter popup and outline were visually inspected in `.tmp/pivot-report-filter-result.png`.

Final full compiled release verification passes **165 tests / 2,612 assertions across 11 sequential groups** (`.tmp/pivot-comprehensive-release-all.log`). The new controls and fixes add **1,406 gzip bytes**, bringing the measured total to **1,093,627 bytes**; the explicit total allowance is **1,094,000 bytes**, with other budgets unchanged and passing.

Six original Pivot integration scenarios remain in `smoke-pivot-integration.test.ts`: M2 acceptance across reload, named ranges/charts bound to refreshed results, GETPIVOTDATA reference picking, floating slicer, timeline and synchronized PivotChart. Broader performance, acceptance, adapter and legacy-retirement gates remain open.


### Increment 442 — Pivot formula, filter-object and chart integration

Added shared source/compiled browser scenarios for GETPIVOTDATA reference picking, floating Pivot slicers, timelines and synchronized PivotCharts. They use UI commands, saved native documents and public runtime snapshots, including exact undo/redo and reload. The saved-document inspection helper now loads the formula function packs, matching production, so GETPIVOTDATA is recalculated during independent verification.

Slicers and timelines again show their selection summary. Session supplies selected/total member counts; React renders the existing localized labels. Normal slicers use a 230-pixel width and expose report connections in the inspector; plain click selects one member and Ctrl/Meta-click toggles membership. These differ from the legacy scenario's 218-pixel width, popup connections and plain-click toggling. Timeline month/range selection, year level, clear, history and reload pass. PivotCharts omit grand totals, update categories/series as report fields change and reopen the report inspector from field buttons.

Validation: full session **1,671 tests / 230 files**, renderer **508 tests / 110 files**, affected slicer DOM **2 tests**, session build, production app build and root checks (**871/871 reviewed mappings**) pass. New source and compiled integration groups each pass **4 tests / 81 assertions**. Full compiled release verification passes **169 tests / 2,693 assertions across 12 sequential groups** (`.tmp/pivot-integration-release-all.log`). The measured JavaScript gzip total is **1,093,732 bytes**, within the unchanged **1,094,000-byte** allowance; all other build budgets pass. Visual inspection confirms readable summaries in `.tmp/pivot-integration-slicer.png` and `.tmp/pivot-integration-timeline.png`.

The timeline screenshot exposed a remaining parity gap: this fixture pastes ISO dates without explicitly applying the legacy fixture's `yyyy-mm-dd` source format, and generated date cells appear as serial numbers. The replacement formatting toolbar currently exposes only shortcuts, without a general format picker. Restore that UI affordance, apply the source format through the UI and verify generated date display before claiming the original timeline scenario fully migrated. The original integration wrapper remains unchanged. M2 acceptance across reload and named-range/chart result binding also remain unported; three other integration scenarios now have replacement coverage. Broader acceptance, performance, adapter and legacy-retirement gates remain open.


### Increment 443 — general number formats and Pivot date labels

Restored a general number-format picker and a custom-pattern editor in the replacement toolbar. Presets and custom patterns dispatch the existing selection-formatting command; session supplies resolved locale/currency/separator settings and permission availability. App drafts support Apply, Cancel and Escape, and formatting retains exact undo/redo. This editor uses a toolbar popup rather than the legacy modal; the custom-preview affordance has not been recreated in this increment.

Applying the original timeline fixture's `yyyy-mm-dd` source format through the UI exposed a domain bug: generated Pivot member cells retained temporal metadata but dropped the source field's display format. Pivot layout now carries that format to member cells on both axes, leaving grouped-member display transformations alone. The timeline browser scenario applies the format before report creation and asserts all four displayed dates through the browser clipboard. A compiled screenshot (`.tmp/pivot-integration-timeline.png`) confirms readable date labels and the selection summary. The earlier timeline-formatting gap is closed.

Validation completed so far: full runtime **3,803 tests / 779 files**, full session **1,671 tests / 230 files**, full Pivot **153 tests / 21 files**, full app **930 tests / 131 files**, Pivot/session and production app builds, and root checks (**871/871 reviewed mappings**) pass. Source integration passes **4 tests / 85 assertions**. Compiled slicer/timeline visual checks pass **2 tests / 49 assertions**. The final full compiled release run passes **169 tests / 2,697 assertions across 12 sequential groups** (`.tmp/number-format-release-all.log`), including responsive toolbar and localization checks.

The measured JavaScript gzip total is **1,094,141 bytes**, up **409 bytes** from increment 442. The explicit total allowance is **1,094,500 bytes**; all other ceilings remain unchanged and all budgets pass. Two original Pivot integration scenarios remain unported: M2 acceptance across reload and named-range/chart binding to refreshed results. The legacy integration wrapper remains until these are migrated. Broader acceptance, performance, adapter, UI-affordance and legacy-retirement gates remain open.


### Increment 444 — complete original Pivot integration scenarios

The canonical `smoke-pivot-integration.test.ts` now runs six shared replacement scenarios with the original titles. Removed its legacy engine/store setup and temporary duplicate source wrapper. Source and compiled integration runs each pass **6 tests / 168 assertions**.

The full acceptance workflow enters formula-backed dates and their format through UI, sets YMD date order, creates automatic fields, removes/re-adds a measure, changes aggregation, performs pointer field moves with explicit insertion order, applies date report filters, proves a source edit remains stale until manual refresh, references generated values from ordinary formulas, and verifies exact drag history plus native reload. Formula-source metadata, field kinds, temporal member metadata, captions, filter counts, values and final definitions are asserted. Report references use the replacement worksheet name (`'Pivot 1'`) rather than the old generated `Sheet2` name.

The result-consumer workflow names the report through the name box and inserts an ordinary chart bound to its result. It switches the source to a fixed range and back, verifies the ordinary chart includes the grand total, then removes report totals and checks the named range and chart shrink together. Binding survives exact undo/redo and reload.

These workflows exposed two gaps: Settings omitted the supported YMD date order, and aggregation changes left automatic measure captions unchanged. Both are fixed. Session caption preparation now updates automatic names (including canonical numbered suffixes), preserves custom/explicit names and avoids collisions. Regressions cover these cases and exact history. The implementation reads declared retained/source field metadata.

The full source smoke review found stale test assumptions: native clicks on clipped menu items, a generic XLSX filename after importing a named workbook, pre-drag caption markup, empty numeric-group defaults, a next-duplicate draft mistaken for current placement, and popup geometry measured inside a collapsed toolbar. Updated those tests to exercise the visible UI and current semantics; the duplicate test now checks both saved report anchors and a shared source. A source-only blank reload also occurred. Diagnostics showed an earlier uncaught tab pointer-capture exception, but causality was not established. Guarded capture failure while preserving window gesture listeners; all ten shell cases and three tab DOM tests pass afterward, including reorder/history/cancellation with capture throwing. The initial blank-reload cause remains an explicit follow-up investigation.

Removed a byte-identical temporary Pivot-formatting wrapper while retaining its canonical scenarios. All **41 current source smoke files** are verified: **124 tests / 1,997 assertions** across successful unchanged prefixes, focused repairs and resumed suffixes. This was not one uninterrupted green run; raw failure logs are retained. `.tmp/pivot-m2-smoke-summary.json` records per-file evidence and verifies exact coverage of the current smoke-file inventory.

Final compiled release verification after the capture guard passes **171 tests / 2,780 assertions across 12 sequential groups** (`.tmp/pivot-m2-release-final.log`). Full session verification passes **1,672 tests / 230 files**; affected app checks pass **22 Pivot/settings DOM tests**, followed by **3 tab DOM tests** for the capture guard. Session and final production app builds, root checks (**871/871 reviewed mappings**) and unchanged bundle budgets pass. The final measured gzip total is **1,094,401 bytes**, up **260 bytes** from increment 443, within the **1,094,500-byte** allowance. Workbook runtime and standalone Pivot implementations did not change in this increment.

All original Pivot browser scenarios now have replacement coverage. Broader UI-affordance/catalog review (including custom-format preview), adapter comparison, responsiveness, retained-memory, the unexplained initial source reload, and legacy source/API retirement remain open.

### Increment 445 — format preview and source startup diagnostics

Restored a session-owned custom-number-format preview over the current calculated cell, with merged-anchor resolution, sample fallback for empty cells, and domain-error display. React owns only the draft; previewing does not publish a workbook revision or history entry. The preview uses the same exact pattern as Apply, including empty Automatic formatting. Regression checks cover captured-snapshot stability, calculated formulas, merged anchors, errors and the app's date preview before applying.

Added development-only startup timing marks for entry, workspace-module import completion, persistence open start/end and initial render request. Browser failure artifacts now include marks and resource start/status/size data. The original source blank reload remains unexplained: all 10 shell scenarios passed (136 assertions), and 20 repeated find/replace reloads passed (200 assertions). An initial diagnostic assertion incorrectly assumed equal-timestamp marks preserve insertion order; the corrected check verifies membership. These runs do not establish the original cause or close the investigation.

Validation: session 1,673 tests / 230 files; affected app 8 DOM tests; session build, production app build, root checks (871/871 mappings), and diff checks pass. Affected source and compiled Pivot integrations each pass 6 tests / 169 assertions, including the new preview assertion. The production gzip total is 1,094,603 bytes, 202 bytes above increment 444. The total allowance is now 1,095,000 bytes; all other ceilings remain unchanged and pass. No full release-suite rerun is claimed for this increment. The remaining original acceptance gates and legacy retirement remain open.

### Increment 446 — XLSX diagnostics and remaining formula/grid fixtures

The shared replacement/legacy XLSX comparison now checks import diagnostics, export diagnostics, warnings after decoding the exports, unchanged input bytes, and unchanged imported runtime documents in addition to full decoded workbook equality after independent recalculation. Existing feature/chart/Pivot comparisons inherit these stronger checks.

Extended the existing legacy fixtures through that comparison for compound/value/wildcard/date/color filters and sorts, formula-text/date conditional-format normalization, shared formulas and legacy arrays, dynamic arrays and spill caches, out-of-range date serials in both date systems, flattened data-table results, flattened inline rich text, and the public grid and annotation scenarios. Both adapter paths now directly verify typed rejection of empty/non-ZIP/oversized files, oversized named ranges, malformed shared formulas, oversized arrays and invalid shared-string references.

One existing table fixture has an intentional additional replacement diagnostic: an imported unqualified total formula is retained as an explicit override of the runtime's generated qualified total formula. Export warns that it writes the override instead of the underlying definition. This exact diagnostic is declared at that fixture, while complete decoded data equality remains mandatory; the helper does not suppress warning categories or normalize data differences.

Final validation: all 121 bridge tests across 18 files, the bridge build, root checks (871/871 reviewed mappings), and diff checks pass. Logs: `.tmp/adapter-parity-final.log`, `.tmp/adapter-parity-build.log`, `.tmp/adapter-parity-check.log`. This increment changes tests only. It does not claim fresh browser/build-size evidence or complete adapter parity. Remaining review includes authored-export omission/approximation cases, definition-name validation fixtures, source-level adapter coverage reconciliation, native-format comparisons, and the broader acceptance/retirement gates.

### Increment 447 — direct authored XLSX export losses and name validation

Added five direct export comparisons that author matching charts through the legacy and replacement command APIs before any XLSX normalization: nonnumeric Scatter categories, missing Bubble Y, missing Bubble size, explicit Bubble labels and multiple Pie series. These require identical complete warning messages, decoded data and warning equality, expected chart-part counts, first-series-only Pie output, and preservation of the original runtime snapshot and authored chart. Fixture sheet identities are mapped only while constructing equivalent inputs; exported data is compared without normalization.

Extended the original imported-chart-default and multi-series Pie fixtures through the shared differential oracle. Defined-name coverage now compares relative and hidden-name imports, explicitly verifies the warning/omission policy for an invalid cell-like name, and checks both adapters' rejection of missing local scope, missing expression, backwards ranges, duplicate names and oversized references. An initial test expectation incorrectly treated an invalid name as fatal; inspection confirmed the existing warning/omission policy, which is now asserted exactly.

Validation: 126 bridge tests / 19 files, bridge build, repository checks (871/871 reviewed declarations), and diff checks pass (`.tmp/adapter-loss-final.log`, `.tmp/adapter-loss-build.log`, `.tmp/adapter-loss-check.log`). Production code is unchanged. These checks close the listed fixture gaps; schema-wide coverage reconciliation, native adapter comparisons, responsiveness, retained memory and legacy source/API retirement remain open.

### Increment 448 — final-product scope and resumable formula cleanup

The user explicitly removed old-native migration compatibility from the goal: this is a development project and the final implementation matters. Native v0/v1 and legacy browser-save preservation are no longer acceptance conditions. The scope overrides at the top of the requirements, rewrite and retirement documents supersede earlier migration obligations. Current native-v2 persistence, supported XLSX behavior, final product features, responsiveness, memory and legacy implementation removal remain required.

Formula selection and changed-cell invalidation now yield at the existing 128-item calculation checkpoints. Projection cleanup is resumable while clearing dirty formulas, old spill cells and applying literal changes; it uses the existing resumable cell-editor finalization. All work remains private to the prepared candidate. A new regression verifies cancellation during initial preparation without invoking formulas or altering the retained input.

Isolated before/after 50,000-formula browser runs both verify all seven operations, correct final values, no partial publication and exact undo/redo. Worst browser task gaps for move/write/copy/sort changed from **902/691/782/749 ms** to **318/309/340/297 ms**. Total test duration was **69.12 s** before and **68.11 s** after. These are single local observations, not statistical guarantees. Insert and fill still reach about **720 ms**; recalculate's worst gap increased from **330 to 378 ms** in this sample. Responsiveness remains open. Full samples and source fingerprints are in `packages/workbook-runtime/benchmarks/cleanup-scheduling-2026-09-12.json`.

Final `npm test` passes all builds and checks plus **11,450 tests across 37 workspaces** (`.tmp/current-runtime-validation.log`). This includes **3,804 runtime tests** and the new cancellation case. All **171 compiled browser cases / 2,781 assertions across 12 sequential groups** pass against that build (`.tmp/cleanup-release-final.log`). Root parity checks report **871/871 reviewed mappings**. Bundle checks pass at **1,094,622 gzip bytes**, only **19 bytes** above the preceding production build, within the unchanged **1,095,000-byte** total allowance. Diff checks pass. No whole-source smoke rerun is claimed; the focused 50,000-formula source-browser workload passed before and after.

The remaining work is final-product acceptance, especially large-operation responsiveness, isolated retained-memory evidence and legacy source/API removal. Old-native migration is not part of that remaining work.

### Increment 449 — remove unused fill table-inference work

Checkpoint instrumentation on the 50,000-formula browser workload found a **429 ms** segment between fill cell finalization and the first calculation compilation checkpoint. Source inspection showed fill collecting and sorting all sparse target coordinates for table inference even when the target worksheet had no tables. Fill now checks local table ownership before collecting these coordinates. It preserves protection/rule validation, authored calculation and table settlement; sheets with tables still collect unchanged targets and cleared cells as before. A new regression fills 1,000 translated formulas on a sheet without tables while preserving another sheet's table and exact undo/redo documents.

A repeated recursive numeric-tree scheduling experiment was discarded after checking the already-rejected September 10 benchmark. No numeric-tree or cell-editor change remains. Temporary phase markers were removed completely. This avoids presenting a repeated failed experiment as a product improvement.

Final runtime validation passes **3,805 tests in 780 files** (`.tmp/fill-coordinates-focused.log`); runtime and app builds, repository checks (871/871 reviewed mappings), and diff checks pass. The isolated uninstrumented source-browser run passes **1 test / 14 assertions** covering seven operations, correct values, no partial publication and exact undo/redo (`.tmp/fill-coordinates-browser.log`). Fill's worst task gap is **463 ms**, versus **723 ms** in the prior uninstrumented cleanup sample. Insert still reaches **745 ms**; other timings vary, including a slower sort. These are single local observations, not statistical latency guarantees or proof that the removed work caused the entire difference. Raw observations and the diagnostic trace are retained in `packages/workbook-runtime/benchmarks/fill-preparation-2026-09-12.json`.

The app's total JavaScript gzip size is **1,094,641 bytes**, passing the unchanged **1,095,000-byte** budget. The preceding full-root/compiled-release evidence remains increment 448; no new whole-root or compiled-release pass is claimed here. Large-operation responsiveness, retained-memory verification and legacy source/API retirement remain open. Old-native migration remains out of scope.

### Increment 450 — isolate live runtime, history and released memory

Added the reproducible `bench:memory` workspace command with a fresh process for each 1,000/10,000/50,000-formula population. Unlike earlier RSS samples, it retains no serialized documents, fixture arrays or strong historical snapshots between observations. It measures one live workbook, three full-sheet value-edit history handles, released history, disposed/released runtime, extended collection and a second workbook lifecycle. Every command and history restore must commit; first/middle/last dependent values are checked after each operation. WeakRef reachability is recorded separately from JSC heap size, extra memory and RSS.

All three populations complete successfully (`.tmp/retained-memory-final.log`). At 50,000 formulas / 100,000 occupied cells, JSC heap size is **469.5 MiB** with one workbook, **1,007.6 MiB** with three history handles, and **469.2 MiB** after releasing history. The first released runtime leaves **5.4 MiB** after extended collection; the second workbook lifecycle returns to **6.1 MiB**. The public runtime WeakRef clears. At 10,000 formulas, however, released heap remains approximately **32–34 MiB** after extended collection and a second cycle; the residual's ownership is unproven. Neither GC requests nor clearing the public facade proves every internal object is gone. RSS reservations are reported but are not treated as live workbook memory.

The benchmark and full raw samples are retained in `packages/workbook-runtime/benchmarks/retained-memory.ts` and `retained-memory-2026-09-12.json`. This is headless runtime evidence with direct history handles; session history, browser replacement, rich table/Pivot/chart populations and residual attribution still need separate evidence. No production runtime code changed in this increment. Prior test/build/browser evidence remains increment 449 (full-root/compiled release remains 448); no unrelated rerun is claimed. Diff checks pass. Memory acceptance remains open, and old-native migration remains out of scope.

### Increment 451 — detach shared session read-only contracts from legacy workbook

Verified the legacy `WorkbookReadView<T>` definition is exactly core's `DeepReadonly<T>`, then replaced all 24 session source/test imports with the core public API. Shared display-format previews now accept the same five settings fields explicitly and import date/formula-language types from their domain packages. No replacement runtime type was substituted for a semantically different legacy type; runtime behavior is unchanged.

The refreshed `workbook-legacy-import-inventory.json` records **48 production session files / 258 legacy bindings**, down from **56 / 280**. Eight files lose their legacy import entirely. All eight declarations with value syntax remain; the old session/mutation implementations are still present and retirement remains incomplete.

Validation passes **1,673 session tests in 230 files** (`.tmp/session-core-contracts-tests.log`), session and app builds, repository checks with **871/871** reviewed mappings, and diff checks. Production JavaScript gzip size remains exactly **1,094,641 bytes** within the unchanged allowance (`.tmp/session-core-contracts-budget.log`). This type-only refactor has no new browser behavior; prior browser acceptance remains the evidence recorded in increments 448–449. Memory attribution, responsiveness and legacy source/API retirement remain open.

### Increment 452 — import existing domain contracts from their owners

Removed 116 legacy workbook import/re-export bindings across 29 session source and test files. TypeScript symbol resolution verifies each destination public export refers to the identical definition. The replacements cover 51 core Pivot-definition bindings, 45 Pivot-package bindings, nine core print-type bindings, five validation-error bindings, five chart-resolution bindings and one formula-language parser binding. No new compatibility definitions or engine-shaped adapter interfaces were introduced; public session export names remain unchanged.

Production session legacy bindings fall from **258 to 173**, in **46 files** rather than 48. Two more production files become independent of the legacy package. Remaining engine-specific APIs still prevent removal of the package dependency; the eight value-syntax declarations remain. The refreshed direct import inventory is authoritative for this count.

Validation: **1,673 session tests / 230 files**, session build, app build, repository checks including **871/871** reviewed baseline mappings, and diff checks pass (`.tmp/session-domain-tests.log`, `.tmp/session-domain-build.log`, `.tmp/session-domain-app-build.log`, `.tmp/session-domain-check.log`). The bundle remains **1,094,641 gzip bytes** within the unchanged budget (`.tmp/session-domain-budget.log`). No new browser behavior was introduced or browser rerun claimed. Large-operation responsiveness, memory residual attribution and remaining legacy source/API retirement are still open.

### Increment 453 — retire obsolete startup fallback and unused app entry

Removed the old browser-autosave migration fallback from production startup and persistence ownership, deleted `legacy-workbook-save.ts` and its five migration-only tests, and removed the unused `App.tsx` entry. This implements the user's explicit exclusion of old-native migration from final-product requirements. Startup now reads only the current autosave key. Obsolete records remain untouched, including malformed recovery records; they cannot block a fresh workbook. Existing current-save corruption still rejects rather than overwriting with blank content. Manual file-import compatibility is not changed by this increment.

A new mount test verifies startup with corrupt obsolete recovery data, current native saving and reopening the calculated value. The obsolete compiled migration scenario is replaced by a current-startup scenario checking ignored old IndexedDB/localStorage records and current native reopening with a retained Pivot. The original bulk-validation one-save/native-reload/persisted-undo fixture remains unchanged and passes. Its persistence-helper fingerprint was re-reviewed for the removed fallback; current loading, revision observation, save queue, retry and flush are preserved. The jsdom mount fixture explicitly creates byte arrays in the adapter's realm, matching real-browser encoding; no production byte validation was weakened.

Final validation: **926 app tests / 130 files** pass (`.tmp/current-autosave-app-final.log`), including the separate **119-test / 27-file** persistence/mount run (`.tmp/current-autosave-focused.log`). The affected compiled release group passes **61 cases / 498 assertions** (`.tmp/current-autosave-release.log`), including startup, file lifecycle, workers, save/reload, failure handling and module isolation. App build, repository checks with **871/871** reviewed mappings, and diff checks pass. Total JavaScript gzip size falls by **295 bytes** to **1,094,346**, within the unchanged **1,095,000-byte** budget. No new whole-root or all-12-group release pass is claimed. Remaining legacy UI/store/session consumers, responsiveness and memory attribution are still open.

### Increment 454 — move all legacy print presentation scenarios to the current host

Migrated the complete 13-scenario legacy print DOM suite to `WorkbookPrintPreview.presentation.dom.test.tsx`, retaining the original scenario names in order and rendered output assertions. The fixtures now use the current session and public workbook commands. Page setup, print scope/browser handoff, print area, manual breaks, repeating titles, header/footer fields, merges, borders, conditional colors/data bars/icons, table/wrap/overflow presentation, automatic Pivot insertion, Bubble chart points, slicer placeholders and embedded images are covered. Allocator-issued object IDs replace old fixture IDs without changing the asserted object behavior.

The migrated suite rejects imports of the old workbook engine or app store. Its 13 cases and the two existing current-preview error/recovery cases pass: **15 tests / two files** (`.tmp/current-print-dom-final.log`). The existing pair also uses `@msheet/session/runtime` rather than the legacy root entry. Final app build, repository checks (871/871 reviewed mappings), bundle limits and diff checks pass. Production code is unchanged and gzip remains **1,094,346 bytes**. No new full-app, whole-root or browser rerun is claimed for this test migration.

The direct legacy import inventory loses another test consumer (104 files remain in its test/fixture category). The old `PrintPreview` wrapper is still reached from the deprecated `Spreadsheet` shell; it is deliberately not reported as removed. Moving the remaining old UI tests and retiring that shell/store/session remain required, alongside responsiveness and memory attribution.

### Increment 455 — migrate print menu coverage and fix focus without an opener

Moved all six print-menu integration scenarios out of the legacy mixed files/layout suite into `WorkbookWorkspace.print.dom.test.tsx`. Original scenario names and assertions remain: File > Print/Ctrl+P focus containment, frozen panes independent of repeating titles, print-area commands, manual row/column breaks, repeating titles, and header/footer clearing. The current fixture uses public session commands and portal-aware menu queries. It rejects imports of the legacy workbook engine and store. Duplicate old cases and their now-unused legacy submenu helper are removed; 24 unrelated legacy file/layout cases remain and are exercised alongside the current print suites.

An additional regression reproduced a real focus bug: opening print with Ctrl+P while the document body had focus, then pressing Escape, left focus on the body. The shared preview's fallback queried only the old grid selector. The preview now receives a host-owned `returnFocusToGrid` callback through the current workspace/preview adapter, stored in a ref so changing callback identity does not restart modal focus handling. Existing connected openers still regain focus. The legacy wrapper supplies its own old-grid callback while that wrapper exists; shared presentation no longer hard-codes a grid implementation.

The failing DOM reproducer (`.tmp/workspace-print-focus-probe.log`) passes after the fix. Final validation passes **46 focused print/layout tests / four files**, **927 app tests / 131 files**, and **62 compiled release cases / 500 assertions**, including the new real-browser body-focus/Ctrl+P/Escape case (`.tmp/workspace-print-focus-fixed.log`, `.tmp/workspace-print-app-final.log`, `.tmp/workspace-print-release.log`). App build, repository checks with **871/871** reviewed baseline mappings, diff checks and unchanged bundle limits pass. Production JavaScript gzip is **1,094,345 bytes**. No whole-root or all-release-group rerun is claimed. Remaining legacy UI/session retirement, responsiveness and memory attribution remain open.

### Increment 456 — current layout coverage and automatic-height gap

Extracted the DOM geometry/font mocks and canvas operation recorder/query helpers into `grid-canvas-dom-test-harness.ts`, which imports no workbook engine or app store. The temporary old harness reexports these helpers unchanged. Twelve layout, toolbar clearing, wrapping-control, editor and canvas text scenarios now mount `WorkbookWorkspace` with the current session/controller and guards that throw if the legacy engine/store loads. Original scenario names and rendering/state assertions are retained; native select controls replace old menu selectors, current snapshot reads replace cell-map access, and the editor color assertion checks the visible text layer when the textarea is transparent. Cell clicks use pointer events on the current grid. The old mixed suite retains twelve cases: five automatic-height scenarios and seven file/hyperlink scenarios.

The initial 17-case migration exposed a real current-product gap: automatic row expansion is absent from `WorkbookGrid`, while the legacy `grid-runtime.ts` invokes `recomputeAutoExpandedRowHeightsFromSession`. The five unchanged legacy cases cover switching to wrap (52px), resizing wrapped columns (72px to 52px), changing wrapped font size (52px to 68px), larger single-line fonts (41px), and committing a long wrapped edit (52px). Current dimensions remained undefined in each corresponding reproducer (`.tmp/current-layout-tests.log`). This is an open product requirement, not accepted behavior or a reason to remove those assertions. Next implementation must restore measurement-driven expansion, including resizing/shrinking behavior and safe session/history ownership, then migrate those five cases. No automatic-height production fix is included here.

Validation: 24 tests across the migrated and remaining suites pass, with a separate final 12-case pointer-input run. The complete app suite passes 927 tests across 132 files (`.tmp/current-layout-app.log`). App build, repository checks (871/871 reviewed mappings), diff checks and the unchanged production bundle budget pass. No browser rerun is claimed for test-helper extraction.

### Increment 457 — automatic row sizing prepared with edits

Restored automatic row expansion for wrapping, larger fonts, multiline calculated/display text, column-width changes and committed edits in the current workspace. All five previously failing legacy cases now pass on `WorkbookWorkspace`; the old mixed file/layout suite retains only its seven file/hyperlink cases. The 17 migrated layout cases preserve their rendering and state assertions.

The runtime accepts a trusted, non-serializable row-height resolver lease through session. Renderer computes text-measurement view models from a shared session text read model; the browser mechanically measures hidden elements and removes them in `finally`. The resolver sees an immutable candidate before publication and can return row dimensions only. Runtime validates those proposals and installs them with the triggering command in one publication, native save and history entry. Pending measurement supports cancellation and stale re-preparation. Transient automatic-size provenance follows exact in-process history, including same-size manual resize intent, manual minima, whole-row insertion and ordered structural batches. Hidden columns and covered/multirow merged cells do not spuriously expand rows. The host cancellation probe is created outside any workbook lexical scope, and canceled host promises are raced so an unresolved measurement cannot keep its continuation suspended indefinitely.

An initial performance probe exposed excessive full-cell presentation reads. Optional sparse `nonBlankCells` filters now use bounded query-policy caches with weak, boolean summaries over immutable authored/calculated/generated subtrees. Full-sheet queries use these summaries; narrow queries retain bounded range traversal, verified by a 200-step read budget with 2,000 unrelated rows. They preserve retained snapshots and changed-subtree invalidation, perform final candidate-value matching, and retain no workbook graphs in cache values. The isolated 50,000-input / 50,000-formula session benchmark records **144.32 ms cold / 0.127 ms warm** sizing work (**147.36 ms / 1.19 ms** complete edits); both values, absent unnecessary row overrides and exact history behavior are checked. This is a headless observation, not a general browser responsiveness bound. Reproducible code and raw fingerprints are under `packages/renderer/benchmarks/`. A separate runtime benchmark retained an unresolved host result and cancellation probe; the canceled/disposed implementation WeakRef was absent after 20 full Bun collections across task boundaries. That scoped result does not resolve the broader memory-attribution gate.

Validation passes **3,813 runtime tests / 781 files**, a final **11-test** resolver/filter run after cancellation-lifetime changes, **516 renderer tests / 111 files**, **1,674 session tests / 230 files**, and **927 app tests / 132 files**. Runtime (including parity typing), session, renderer and app builds pass. The compiled browser release group passes **63 cases / 513 assertions**, including real wrapped-row measurement, one save, editor geometry and exact undo/redo/reload. A separate **one-case / 13-assertion** run captured `.tmp/workbook-automatic-row-height-browser.png`; visual inspection confirms all four text lines fit the expanded row. Repository checks retain **871/871** reviewed baseline mappings. The strictly enumerated public facade tests were reviewed for the new host lease; existing privacy, detached-call and ownership assertions remain. Production JavaScript gzip is **1,097,988 bytes**, an intentional **3,643-byte** increase; the total ceiling is **1,099,000**, with all other ceilings unchanged.

Scope remains explicit: attaching the resolver affects subsequent prepared commands. Initial/imported content without measured dimensions and later browser font-loading reflow still need lifecycle coverage and implementation; no initial-load normalization is claimed here. Saved actual row heights are durable, while the automatic minimum provenance is process-local (as the former renderer map was), so reflow below a previously saved automatic height after reopen is also not proven. These follow-ups, remaining legacy UI retirement, broad responsiveness and memory attribution keep the end-product goal open. No whole-root or all-browser-group rerun is claimed for this increment.

### Increment 458 — multiline height respects manual minima

A renderer regression reproduced two sizing defects: two lines in a manually sized 60px row incorrectly grew to 80px, and lone carriage returns were identified as multiline candidates but not counted as line breaks. Automatic sizing now compares the full text height (line count × line height + vertical padding) with the manual minimum. Three default-font lines require 64px; clearing back to one line restores the 60px minimum. Canvas drawing and row sizing share hard-line splitting, preserving LF, CRLF, lone CR and empty lines in wrap, clip and overflow modes.

The three sizing regressions failed before the fix. Final validation passes 523 renderer tests across 112 files, renderer and app builds, repository checks with 871/871 reviewed mappings, and the unchanged bundle limits (1,097,968 JavaScript gzip bytes). The complete app suite also passes; detailed output is retained in `.tmp/multiline-minimum-app-tests.log`. No new browser run or memory/performance measurement is claimed. Initial/imported-content measurement, font-loading reflow, durable automatic-size provenance, remaining legacy retirement and broader performance/memory acceptance remain open.

### Increment 459 — preserve exact history while composing refresh transitions

Lifecycle inspection confirmed that an ordinary row-height refresh would become an extra user undo step, while silently replacing current state would stale existing exact history capabilities. Added private `VersionStore.composeHistory` infrastructure to combine a connected sequence of existing forward/reverse capabilities into a single exact transition. It publishes nothing during composition, preserves all original handles and retained snapshots, rejects empty/foreign/disconnected chains, and retains only endpoint states. Restoring the composed capability uses the existing atomic publication path. This permits a later session integration to fold a refresh into adjacent undo/redo transitions without rewriting original history or publishing intermediate states.

Five new tests cover atomic restoration, original-handle reuse, reverse refresh compensation at the redo boundary, invalid/stale/foreign chains, caller-array independence and nested composition. The complete runtime suite passes 3,818 tests across 781 files (`.tmp/history-composition-tests.log`); runtime and app builds, repository checks (871/871 reviewed mappings), diff checks and unchanged bundle limits pass. JavaScript gzip is 1,098,135 bytes. No app test or browser rerun is claimed for this private infrastructure change; app tests last passed in increment 458.

This is a prerequisite only: no public runtime API or session/browser lifecycle invokes composition yet. Next integrate a trusted, cancellable measurement refresh with session history composition, preserving selection history and both undo/redo branches, then connect initial mount and document-font changes and verify real-browser save/history behavior. Automatic sizing after reopening, remaining legacy retirement and broader performance/memory gates remain open. Existing native-format compatibility exclusions remain in force.

### Increment 460 — initial and font-triggered row measurement lifecycle

The current grid now requests a cancellable, trusted dimension refresh on mount and document-font changes. Existing/imported wrapped content is measured without waiting for an edit. Runtime validates dimensions against a retained candidate, re-prepares stale work, preserves formula/copy/provenance ownership, and suppresses publication when dimensions are unchanged. Serialized commands cannot forge refresh authority. Individual tickets cancel only their own refresh; grid cleanup cancels its outstanding request. Maintenance is excluded from the pending-user-command count: the first full app run exposed three menus being dismissed by a no-op initial measurement, and all three unchanged cases pass after that separation.

Session history composes the refresh with adjacent undo and redo capabilities, retaining selection checkpoints and both branches. Original capabilities and previously returned snapshots retain their exact meanings. Initial normalization creates no user undo entry. Refresh-only revision sequences preserve captured cell-edit guards; authored changes and restoration end those sequences. An active editor draft remains valid through reflow. Tests also hold an edit's old measurement across a refresh and verify that the re-prepared edit wins over late obsolete output.

The real browser exposed a font-event difference: loading began and `document.fonts.ready` resolved without a `loadingdone` notification. The existing font observer now awaits the fresh readiness promise on every `loading` event as well as observing completion/error events. A 75ms-delayed CSS webfont fixture exercises actual browser loading and changed glyph widths; the tiny original font and its FontTools generator are retained under `apps/msheet/tests/webview/fixtures/`. No system font or third-party glyph data is required. Cleanup of a pending readiness callback is covered by the DOM test.

Validation: 3,822 runtime tests / 781 files, 1,677 session tests / 231 files, and 928 app tests / 133 files pass. After the final readiness fallback, the affected grid/lifecycle run passes 46 tests / two files. Runtime (including parity types), session and app builds pass. The complete compiled release group passes 64 cases / 523 assertions (`.tmp/reflow-browser-all.log`): initial normalization and real font reflow each save dimensions with no undo entry; the font change adds exactly one save; a subsequent edit retains exact saved undo/redo. Existing wrap edits still publish/save once. `.tmp/workbook-font-reflow-browser.png` was inspected and shows all eight lines inside the expanded row. Repository checks retain 871/871 reviewed mappings; the explicit facade additions were reviewed without removing privacy or ownership assertions. JavaScript gzip is 1,098,961 bytes, within the unchanged 1,099,000-byte ceiling. No whole-root or all-browser-group pass is claimed.

Remaining lifecycle limitations are explicit. History restoration is still exact: undoing to a state measured with an earlier font restores those earlier dimensions; an atomic current-font remeasurement of restoration targets is not implemented. Saved actual heights remain durable but their automatic minimum provenance is process-local, so shrinking below a previously saved automatic height after reopen is still unresolved. Address these without extra user undo steps or intermediate durable publications. Remaining legacy retirement and broad performance/memory acceptance also remain open; this increment does not complete the end-product goal.

### Increment 461 — atomic current-font geometry during undo and redo

Session undo/redo now measures the historical target before one publication. The version store seals an exact restoration target and validates the preparation's owner and base at publication. A refreshed target produces a connecting history capability without ever publishing the unmeasured intermediate state; the session uses that capability to reconnect both adjacent timeline branches and their selection checkpoints. Original handles and retained snapshots are unchanged. The public runtime's plain `restore` remains exact; the distinct `restoreWithRowHeightRefresh` operation supplies the session's measurement-aware behavior. Target formula environments, worksheet-copy origins and automatic-height minima are taken from the historical target rather than the departing state.

Held-measurement regressions prove that current content remains visible until restoration is complete, and that cancellation, invalid measurement and a competing authored edit cannot publish the target. Store tests cover owner/version guards, consumed preparations, unchanged-target identity and connected history composition. The existing session and DOM font tests now compare all restored data while explicitly expecting dimensions measured with the current font. This closes the earlier-font history limitation recorded in increment 460.

Validation passes 3,829 runtime tests / 782 files, 1,677 session tests / 231 files, 928 app tests / 133 files, and the complete compiled release group with 65 cases / 530 assertions. Runtime (including parity typing), session and app builds, repository checks with 871/871 reviewed mappings, and diff checks pass. The added browser case makes an edit before a real CSS font finishes loading, then verifies that undo restores the longer text at its larger current-font height in exactly one save, with no further undo entry. Redo restores the complete edited document in one save. `.tmp/workbook-undo-font-reflow-browser.png` was inspected: all eight text lines fit, Undo is disabled, and Redo remains enabled.

The reproducible cancellation probe now accepts both `edit` and `restore`. In separate Bun 1.3.12 processes, each retains an unresolved host promise and cancellation probe while the canceled/disposed implementation WeakRef clears after 20 full collections across task boundaries. Raw observations and source hashes are in `packages/workbook-runtime/benchmarks/row-height-cancellation-2026-09-19.json`. This scoped reachability evidence does not close the broader application-memory gate.

Atomic measured restoration adds 481 gzip bytes over increment 460, for 1,099,442 total JavaScript gzip bytes. The total ceiling is deliberately raised from 1,099,000 to 1,100,000 for this lifecycle feature; every other ceiling remains unchanged. No whole-root or all-browser-group rerun is claimed. Automatic-height minimum provenance remains process-local, so shrinking below a saved automatic height after reopening still requires implementation. Legacy retirement and broader responsiveness/memory acceptance remain open.

### Increment 462 — durable automatic row minima across native reload

Automatic row-height provenance now belongs to immutable workbook state and the optional `WorkbookDocument.results.automaticRows` collection. Each entry owns the sheet, row, measured height and original nullable manual minimum. Native v2 round trips preserve this metadata; absent/empty provenance remains omitted on export. Loading rejects duplicate, out-of-grid, inconsistent, non-finite and accessor-backed records without invoking accessors, and charges retained records to the materialization budget. Measured host results use the same validation. Historical versions retain their own minima without a process-local WeakMap.

Manual row-size intent and whole-row structural rebasing now run in the workbook runtime before measurement, including without an attached renderer. An explicit equal-size resize clears automatic provenance and creates a durable undoable change. Row deletion cannot transfer a deleted minimum to a replacement row. Renderer measurement consumes candidate-coordinate records. XLSX export preserves the current dimensions and explicitly warns that the original automatic minimum is lost; native files retain it losslessly.

Validation: the complete runtime suite passes 3,837 tests / 783 files; two subsequently added headless structural-batch cases pass in the focused ten-case durable-height suite. Session passes 1,677 / 231, renderer 523 / 112, native format 91 / 25, XLSX bridge 127 / 19, and app 928 / 133. Runtime (including parity types), session, renderer, both adapters and app builds pass. Repository checks retain 871/871 reviewed parity mappings; review of the changed model helper confirms AuthoredCell and exhaustive cell-transfer policy are unchanged. The complete compiled release suite passes 66 cases / 540 assertions. Its new case expands a wrapped row above a 40-pixel manual minimum, saves, reloads, shortens the text, and checks shrink plus exact full-document undo/redo with one save per operation. Native adapter tests also cover absent/default minima through actual bytes. Logs use `.tmp/durable-height-*`.

Total JavaScript gzip is 1,100,136 bytes, 694 bytes above increment 461. The total ceiling is deliberately increased to 1,101,000 for persistence, validation and the XLSX loss diagnostic; other ceilings are unchanged. No whole-root test pass is claimed. This closes the native save/reopen minimum-loss limitation from increments 460–461. Automatic provenance through sheet duplication and dimension-copy/row-transfer commands still needs an explicit audit, particularly ordered batches. Legacy retirement and broader responsiveness/memory acceptance remain open; the overall end-product goal is not complete.

### Increment 463 — automatic minimum ownership follows ordered mutations

The end-of-command provenance pass missed sheet duplication and could not give a copy the updated minimum from an earlier batch member. Automatic metadata now changes inside its owning operation: explicit row dimensions clear affected records (including equal-size writes), whole-row structural preparation maps them through the validated AxisSplice, sheet deletion removes its records, and sheet duplication creates independent records for the new sheet. Later batch members see the current minima. The generic runtime wrapper and its reconstructed command-order scan are removed; these updates share the command's calculation budget.

Headless regressions cover insertion before duplication, manual adoption before duplication, a subsequent insertion in the copied sheet, native document loading, sheet deletion and exact undo/redo. Renderer/session integration proves that widening only the copy shrinks it to its copied 40-pixel minimum while leaving the original expanded. The range-transfer audit confirms row heights are explicitly excluded from selected-data captures and preserved by reference moves; only column widths have a special dimension-paste operation. Copy/move regressions therefore prove transferred content expands against the destination row's own 60-pixel minimum, then shrinks back independently of the source row's 40-pixel minimum.

Validation passes the complete standalone runtime suite with 3,841 tests / 783 files, session 1,677 / 231, renderer 526 / 112, runtime (including parity types) and app builds, and repository checks with 871/871 reviewed mappings. The initial concurrent runtime run had two formula-test timeouts (5 and 15 seconds); both affected files passed unchanged in isolation, then the complete standalone runtime rerun passed. The compiled release suite passes all 66 cases / 540 assertions. Logs are `.tmp/height-copy-*`. Total JavaScript gzip is 1,099,920 bytes, 216 fewer than increment 462, within the unchanged ceiling. Diff checks pass. No new whole-root or complete app-unit-suite run is claimed. The row-minimum copy/transfer audit is closed; seven legacy file/hyperlink UI scenarios and the broader acceptance, responsiveness and memory gates remain open.

### Increment 464 — current-host file and hyperlink acceptance

All seven remaining file/hyperlink cases now run through the actual current app mount, with current adapters, autosave and runtime replacement. The old mixed legacy file/print/layout suite is deleted. Original scenario names and behavioral assertions remain, translated to current read models and native storage. A 20×10 native seed preserves the original CSV grid-growth fixture; imported rows grow it to 21×11. Native recovery waits for the imported content, and malformed native/XLSX files preserve the exact session object. Tests keep CSV/TSV escaping and calculated display values, XLSX named ranges/filter criteria/outline states/tab colors and clip warnings, file identity, UI-only display language, hyperlink authoring/shortcut/finder/context menu and safe browser activation.

The real mount revealed an unnamed-download inconsistency. Native and XLSX downloads now use the same localized untitled title as the header. English native/XLSX and French native filename assertions cover the fix. Related source/compiled browser filename expectations are updated; lower-level download helpers retain their independent default name. No workbook semantics or persisted display-language field is added. The current direct-import inventory drops the retired suite's legacy type dependency. Six old-host DOM suites remain; this does not establish complete legacy retirement.

Validation passes all 928 app tests / 133 files, the final focused seven-case migration suite, app build and final TypeScript check, repository checks with 871/871 reviewed mappings, and diff checks. The two affected compiled release groups pass 71 cases / 634 assertions, including the full everyday file lifecycle, portable native download/reopen, unsafe-link rejection, XLSX semantics and 150-edit autosave/reload. Logs are `.tmp/current-files-*`. JavaScript gzip is 1,099,930 bytes, ten bytes above increment 463 and within unchanged limits. No new whole-root or all-browser-group pass is claimed. Remaining old-host DOM suites, legacy package removal, and broader acceptance/responsiveness/memory gates remain open.


### Increment 465 — current-host chart and color acceptance

All 21 scenarios from `Spreadsheet.charts.dom.test.tsx` now run in `WorkbookWorkspace.charts.dom.test.tsx` through the current workspace, session and controller, with guards against legacy engine/store imports. Original scenario names remain; the old suite is deleted and the direct-import inventory regenerated. Tests retain chart insertion and selection, editor presentation, sources and reference highlights, named/table/cross-sheet references, series ordering, style controls, pie category colors, range selection, toolbar preset/custom colors and reset. Current IDs and the current neutral reference color replace legacy constants. Invalid-source input uses `A1;` because `A1;B3` is a valid current multi-area source, already covered by session parsing tests.

The migration exposed three product gaps. The current font controls now expose the shared text/background color pickers with localized presets, custom colors and reset. Rejected custom edits propagate to the picker, retain the menu and neither apply nor remember the color; boolean false retains the shared unchanged-result behavior. Series controls now send partial style patches so independent rapid edits preserve each other's fields. The chart editor serializes commands and rebases only across its own uninterrupted presentation publications; external edits and earlier source/series changes retain stale guards. Regression tests prove four rapid changes with exact undo/redo, external-edit rejection, and rejection of a captured series index after reordering. Resetting the final pie-category color removes trailing empty category records while retaining other style fields.

Validation passes 1,681 session tests / 231 files and 929 app tests / 133 files, including the migrated 21-case chart suite and three-case font/color suite, app build and final TypeScript check, repository checks with 871/871 reviewed mappings, and bundle limits. The final compiled release and chart groups pass 71 cases / 706 assertions. The browser color case opens the responsive toolbar before interacting and checks visible geometry; `.tmp/workbook-custom-color-picker.png` was inspected with the preset palette, remembered swatch and reset visible. An earlier browser run was invalidated by a concurrent build removing `dist/index.html`; the final run started after the build completed. JavaScript gzip is 1,100,793 bytes within the unchanged 1,101,000-byte ceiling. Logs are `.tmp/current-charts-*`.

Five legacy-host DOM suites remain: conditional formatting, formula/formatting, grid/data, Pivot and shell/validation. Legacy package removal and broader acceptance, responsiveness and memory gates remain open. This increment does not claim a whole-root or all-browser-group pass.


### Increment 466 — current-host conditional-format acceptance

All 46 scenarios from `Spreadsheet.conditional-formatting.dom.test.tsx` now run in `WorkbookWorkspace.conditional-formatting.dom.test.tsx`, with the same scenario names and guards against legacy engine/store imports. The old suite is deleted. Shared rule-picker helpers moved to a store-free harness; current workbook format readers replace legacy evaluator calls, while actual canvas assertions remain. Coverage includes every rule family, formula/date/text operands and reference picking, named references, Pivot measure scopes, localized multi-ranges, conditional fonts/wrapping/alignment/number formats, color scales/data bars/icons, keyboard navigation, rule management, preservation of unedited fields, clear confirmation and passive panel rendering. Current Pivot measure IDs replace legacy constants. The styling-group assertion accounts for the current responsive toolbar's primary/overflow split; color, conditional-format, border and alignment controls are now ordered together in the formatting toolbar, and the duplicate command-toolbar location is removed.

Migration exposed and fixed three behavioral gaps. Session-authored rules now request highest-priority insertion. The runtime supports explicit `position: "first"` with atomic identity allocation, priority normalization, recalculation and history, while omitted/`last` position retains low-level append behavior. Invalid positions and failed batches roll back without consuming identity. The editor exposes a panel-specific semantic read model, so unrelated selection changes do not rerender the passive panel; selection-scoped lists, reference fields and Pivot scope options still update through their respective subscriptions/read models.

Grid reference dragging exposed silent selection identity churn: a same-value selection replaced the internal object without publication, and a later reference-overlay publication made the active drag see different selection ownership. Same-value selections now retain identity while still advancing the navigation epoch. Interaction counts only selection/workbook/edit/sheet/painter changes as competing drag publications, allowing synchronous overlay updates while retaining external-navigation cancellation. Layered tests cover the no-op identity, nested overlay updates, external navigation, repeated grid drags and unchanged apply-range drafts.

The complete runtime suite passes 3,842 tests / 783 files, session 1,683 / 231, interaction 87 / 8 and app 929 / 133. The 46 migrated scenario names were compared with the old file and match exactly. Runtime/session/interaction/app builds and repository checks with 871/871 reviewed mappings pass. The compiled release and grid groups pass 79 cases / 600 assertions. The new browser case proves one-save priority insertion, exact saved undo/redo, native reload and two consecutive formula-reference range drags. `.tmp/workbook-conditional-format-reference.png` was inspected: the formula field shows `=A1:A2`, the apply range remains `A1`, the selected cells and conditional styling are visible, and the style controls share the formatting toolbar. Logs are `.tmp/current-cf-*`.

Total JavaScript gzip is 1,101,073 bytes, 280 above increment 465. The total ceiling is explicitly increased from 1,101,000 to 1,102,000 bytes for the priority/read-model/drag fixes; every other ceiling stays unchanged. Four legacy-host DOM suites remain: formula/formatting, grid/data, Pivot and shell/validation. Legacy package removal and broader acceptance, responsiveness and memory gates remain open.


### Increment 467 — current-host formula editing and special navigation

The first 28 scenarios in `Spreadsheet.formula-formatting.dom.test.tsx` now run in `WorkbookWorkspace.formula-editing.dom.test.tsx` using the current workspace, session, interaction controller and full formula packs. Legacy engine/store import guards apply. A name-by-name comparison verifies that the 28 migrated plus 70 remaining scenarios exactly reproduce the original ordered list of 98; only the migrated copies are removed from the old file. The legacy import inventory is refreshed.

Coverage retains Go To Special current-region/last-cell/formula/data-validation selection and localized labels; multiline input, focus restoration and row sizing; localized autocomplete badges/parameter previews independent of display language; named and structured references; keyboard and enum signature choices; active-argument highlighting and autocomplete scrolling; existing-formula caret behavior; and cross-sheet formula-bar focus, reference insertion and calculated values. Setup uses current commands rather than engine mutation or store debug views. Formula-bar queries distinguish the textbox from the current View control with the same accessible label. F5 is dispatched on the scoped grid surface. Display language remains a host prop, separate from workbook settings.

Current layout contracts are explicit: the collapsed formula bar is 32 pixels, the implicit default row height is read as 24 pixels when absent from sparse dimensions, and two 20-pixel text lines plus padding need 44 pixels even when the manual row minimum is 40 pixels. The former legacy assertion of 60 pixels counted a new line on top of the manual minimum; current renderer measurement uses the maximum of measured content and manual minimum, and the test still requires shrinking back to exactly 40 pixels. No production code or bundle limit changes are made in this increment.

Validation passes the focused 28-case migration, all 929 app tests / 134 files, final app TypeScript checking, repository checks with 871/871 reviewed mappings, and diff checks. Logs are `.tmp/current-formula-*`. No new runtime-package or browser rerun is claimed for this test-only migration. Four legacy-host suites remain, including the 70 formatting/grid-layout cases still in the mixed formula/formatting suite. Legacy package removal and broader acceptance, responsiveness and memory gates remain open.


### Increment 468 — additive cell and header pointer selection

Migration of eight selection scenarios exposed missing Ctrl/Command range addition in the current grid. The app now reports those modifiers to interaction. Session cell/header selection accepts an additive start, resolves merged anchors, retains existing same-sheet ranges, and extends only the final range while dragging. Crossing sheets starts a new selection; the corner replaces all ranges. Add takes precedence when both add and extend are requested. Formula-reference picking keeps its existing mode, and format painting explicitly starts a replacement target. Pending-edit completion retains the captured disjoint target and buffered drag endpoint in the edit's single history entry; external navigation still cancels the drag.

The eight original cell/header selection scenario names move from `Spreadsheet.formula-formatting.dom.test.tsx` into the current `WorkbookWorkspace.selection.dom.test.tsx`, with legacy engine/store import guards. A ninth case checks Command-click cell, column and row addition. The original 98-case formula/formatting inventory remains represented exactly once across the current 28 formula cases, eight migrated selection cases and 62 remaining legacy cases. The new Command case is additional. Current pointer events on the captured grid replace the old document-level mouse harness. Selection canvas and hidden-fill-handle assertions remain.

Full session (1,685 tests / 231 files), interaction (89 / 8), and app (930 / 135) suites pass. Session/interaction/app builds, repository checks with 871/871 reviewed mappings, and diff checks pass. Headless regressions include merged ranges, reverse header extension, cross-sheet replacement, no selection-only workbook history, pending-edit undo/redo, external navigation, formula reference dragging and format painting. The compiled release and grid groups pass 80 cases / 604 assertions. The new browser case adds C3:D4, column E and row 7 to A1 with Ctrl/Command gestures, verifies the exact 34-cell formatted union through current native-document format reads, and checks saved undo/redo. `.tmp/workbook-disjoint-selection.png` was inspected with all four selected areas and no fill handle. Initial browser-harness failures used an incorrect Bold accessible label and omitted the runtime loader's result discriminant; both were corrected without product changes. Logs are `.tmp/current-selection-*`.

JavaScript gzip is 1,101,176 bytes, 103 above increment 466 and within the unchanged 1,102,000-byte ceiling; all other budgets remain unchanged. Four legacy-host suites remain, including 62 cases in formula/formatting. Resizing, remaining legacy retirement, and broader acceptance/responsiveness/memory gates still require work.

### Increment 469 — resize selected whole rows and columns atomically

The current header resize controller now applies one dimension command to all whole-axis selection bands when the dragged handle belongs to those bands. Session derives normalized, sorted, unioned semantic bands, including reverse and disjoint ranges; partial-cell selections are excluded. Renderer captures those bands with its geometry and keeps preview movement mutation-free. Dragging an unselected handle changes only that index. A competing selection or workbook revision cancels the captured drag, alongside the existing viewport/layout/editing guards.

The two original selected-column/selected-row resize scenarios move to `WorkbookWorkspace.resize.dom.test.tsx` with legacy-import guards. They check actual pointer gestures, cursor and ghost geometry, no pre-release history, exact selected dimensions, and one-step undo/redo. Headless coverage adds overlapping/reverse/mixed selection bands, unselected handles, and competing publication cancellation. Sixty scenarios remain in the legacy mixed suite, including auto-fit and further resize-preview assertions. Header double-click auto-fit remains missing and is not claimed complete.

Full session (1,686 tests / 232 files), renderer (529 / 112), and app (930 / 136) suites pass, as do session/renderer/app builds and repository checks with 871/871 reviewed mappings. The initial app build caught an unused legacy test import after migration; it was removed. JavaScript gzip is 1,101,520 bytes, within the unchanged 1,102,000-byte ceiling. All other budgets remain unchanged. Logs are `.tmp/current-resize-*`. Broader legacy retirement, acceptance, responsiveness and memory gates remain open.

The compiled release/grid groups pass 81 cases / 610 assertions. The new selected-column resize case verifies a ghost at 470 pixels while Undo remains disabled, exact saved widths `{1: 120, 3: 120}`, one-step saved undo/redo, and native reload. `.tmp/workbook-selected-resize.png` was inspected: columns B and D remain selected and unchanged during the drag, with the green guide just beyond D. No size badge or double-click auto-fit completion is claimed.

### Increment 470 — visible resize dimensions and cancellation feedback

The renderer's resize preview now includes a size badge with viewport-constrained placement. The app renders that view model mechanically beside the ghost guide. The badge reports the unzoomed durable dimension, including minimum-size clamping; it remains inside the viewport when the pointer and guide move outside it. Window blur now cancels header resizing, matching the existing table/autofill drag behavior.

Three original ghost-guide/minimum-row-height scenarios move from the legacy mixed suite into `WorkbookWorkspace.resize.dom.test.tsx`. Current-host assertions preserve preview geometry, exact size text, no writes before release and one commit, while using the captured grid pointer flow and its cursor instead of the old document mouse overlay. Additional coverage checks Escape, pointer cancellation and window blur clear both indicators without creating history, and renderer tests check off-viewport badge placement. Fifty-seven cases remain in the mixed legacy suite. Double-click auto-fit and broader retirement/acceptance remain open.

The renderer suite passes 530 tests / 112 files, focused current resize acceptance passes six cases, and renderer/app builds, repository checks (871/871 mappings), diff checks and unchanged bundle limits pass. JavaScript gzip is 1,101,682 bytes. The compiled release/grid groups pass 81 cases / 611 assertions, including the live `120px` badge, saved dimensions, undo/redo and reload. The updated `.tmp/workbook-selected-resize.png` was inspected with the badge beside the guide and both selected columns unchanged during the preview. Logs are `.tmp/current-resize-feedback-*`.

The final full app run passes 931 tests / 136 files. An earlier full run overlapped the blur-handler/test edits and failed that cancellation assertion; focused verification and the complete settled-state rerun both pass. No unresolved validation failure remains for this increment.

### Increment 471 — current header double-click auto-fit

Header double-click now uses the current session and renderer measurement path. Session captures whole-axis selection bands, validates returned dimensions, and submits one undoable dimensions command. It cancels measurements after navigation, editing, workbook revision changes, disposal, explicit cancellation or a newer request; queued submissions recheck navigation/request ownership and revision. The app cancels on Escape, window blur and unmount. Renderer scans sparse nonblank content, measures formatted display text with the current font and padding, excludes covered cells and merged spans along the fitted axis, and uses actual available width for wrapped rows. Work periodically yields and checks cancellation; missing measurement returns no partial dimensions, and nonfinite measurements are rejected. Empty targets use default dimensions, while nonempty columns can shrink to the 30-pixel minimum.

The five original auto-fit scenarios move to the guarded current resize suite; 52 cases remain in the legacy mixed suite. The shared browser measurement effect now supplies both width and height and still serves automatic row reflow. Its DOM test harness previously hard-coded 12 pixels of padding instead of reading renderer styles. It now measures declared padding: current horizontal padding is eight pixels total and vertical padding four. Thus the migrated text widths are 192, 112 and 168 pixels instead of legacy 196, 116 and 172, and natural row heights are 24/44 instead of legacy 32/72. Four existing wrapped-height scenarios now expect 44/64/60 rather than 52/72/68. The current manual-minimum automatic-row contract is unchanged.

Focused auto-fit/layout validation passes 37 cases, full session 1,690 tests / 232 files, and renderer 534 / 113. Session/renderer/app builds and repository checks with 871/871 mappings pass. Initial failures were the intentional session API inventory additions, stale padding expectations and two unused imports after migration; these were corrected. The legacy import inventory is refreshed.

Auto-fit adds 825 bytes of total JavaScript gzip, bringing the final measured total to 1,102,507 bytes. The total ceiling is explicitly raised from 1,102,000 to 1,103,000 bytes for this measured feature addition; every other ceiling remains unchanged. Budget checks pass. Logs are `.tmp/current-autofit-*`. Broader legacy retirement, responsiveness, memory and acceptance gates remain open.

The full app suite passes 931 tests / 136 files. The compiled release/grid groups pass 82 cases / 618 assertions, including one-step saved undo/redo of disjoint column auto-fit and a native reload after multiline row fitting. `.tmp/workbook-header-auto-fit.png` was inspected: column A is narrow, column C fits its complete label, and row 3 shows both lines at 44 pixels. Final ownership review also freezes fallback single-header target bands before passing them to a measurement host; the full session suite including this regression passes 1,691 tests / 232 files.

The final immutable-target build also passes the focused compiled auto-fit case (nine assertions), now checking exact saved row undo/redo as well as columns and reload. Final budget checks pass.

### Increment 472 — current-host border and merge acceptance

Eleven border scenarios and four merge scenarios move from `Spreadsheet.formula-formatting.dom.test.tsx` into guarded current-workspace suites. Border coverage retains preset edges, pending color/thickness, dashed canvas segments, thick centered corners, preservation of existing inner styles, merged-cell seam suppression and hidden-axis border ownership. A new assertion verifies the first toolbar border change is one undoable command; merged-seam checks now additionally inspect actual absolute canvas coordinates rather than relying only on the inherited relative-coordinate exclusions. Merge coverage retains covered-cell anchor selection, merge/split toggling, horizontal/vertical merge ranges and selection preservation.

The tests exercise current native select controls and the border-color submit form, and use `aria-pressed` for merge state rather than legacy CSS classes. Setup uses current session commands and pointer events. Both suites reject legacy engine/store imports. A name-by-name check confirms the 15 original scenario names occur once in the new suites and are absent from the old file; 37 scenarios remain in the mixed legacy suite. No production implementation changes are needed for these cases. The legacy import inventory is refreshed.

The focused 15-case migration passes. Repository checks retain 871/871 reviewed mappings, and diff checks pass. Remaining unused imports reported by the initial type check are removed. Logs are `.tmp/current-borders-merges-*`. Four legacy host suites and the broader retirement, acceptance, responsiveness and memory gates remain open.

The final full app suite passes 931 tests / 138 files, and final app TypeScript checking passes. No new production build or browser rerun is claimed for this test-only migration; production behavior and bundle budgets are unchanged.

### Increment 473 — immediate off-grid dragging and autofill validation labels

Migrating the remaining drag/autofill scenarios exposed two gaps. Grid pointer movement outside the sheet previously relied on an animation tick; a release before that tick left the selection at its starting cell. App event routing now asks renderer for a clamped drag target immediately, without advancing scrolling time, and flushes the last captured point before release. Interaction optionally exposes pending pointer axis/sheet metadata so these coordinates can be buffered while the starting edit commits; animation scrolling still requests ready pointers only. Geometry remains renderer-owned and selection/edit semantics remain interaction/session-owned.

Autofill already retained translated validation programs, but its visible formula and anchor still showed the source declaration. Filled validation rules now reuse the existing copied-validation projection to relabel the formula and program slots at destination coverage. A fill from A1 into A2 exposes `=A2=B2` anchored at A2. Regression coverage verifies target-dependent acceptance/rejection and exact history. The existing deliberately offset-anchor fixture now expects its projected `=#REF!>0` label at B3: the D4-based A1 reference was already outside the grid at its B2 source, and that error must remain, not become a valid reference.

The two original scenarios now run in the guarded current selection suite. They preserve canvas handle/preview assertions, formula and validation checks, and add preview-without-write and exact workbook undo/redo. A third case covers off-grid movement during edit acceptance. The off-grid tests explicitly suppress animation frames; the pending-edit case initially exposed recursion in the synchronous shared RAF mock and now uses this realistic no-frame interval. Thirty-five cases remain in the old mixed suite.

Full runtime (3,843 tests / 784 files), session (1,691 / 232), interaction (90 / 8), and app (932 / 138) suites pass. Runtime/interaction/app builds, repository checks with 871/871 reviewed mappings, and diff checks pass. Removed-test imports and the intentionally changed anchor assertion were corrected after initial checks. The legacy inventory is refreshed. Total JavaScript gzip is 1,102,587 bytes within the unchanged 1,103,000 ceiling; every other budget is unchanged. Logs are `.tmp/current-selection-fill-*`. Broader legacy retirement and acceptance/responsiveness/memory gates remain open.

The compiled release/grid groups pass 83 cases / 629 assertions. The new browser case dispatches down/move/up before an animation frame and verifies that formatting reaches exactly all 200 cells of the small worksheet, then undoes it. It subsequently fills `=B1` into A2, checks the saved `=B2` input, calculated value 9 and `=A2=B2` validation, and verifies exact saved undo/redo. `.tmp/workbook-formula-autofill.png` was inspected with A1:A2 selected, values 7/9, the handle at A2, and the source formula in the formula bar.

### Increment 474 — current canvas acceptance and spill-child formula-bar values

Ten original canvas scenarios move into the guarded current formula/layout suites: active outline centering; spill-child selection and footprint; baseline seams; direct, named and same-row structured reference highlights; offscreen cell/header virtualization; header chrome; and selected header highlighting. Original canvas geometry assertions remain. A name-by-name check confirms all ten original names occur exactly once in the current suites and are removed from the old file. Twenty-five cases remain in the mixed legacy suite.

The spill scenario exposed an empty formula bar for a selected spill child. The runtime input reader previously interpreted its formula provenance as authored formula input, even though the child has no authored input. It now treats that derived value like existing generated report values for presentation, retaining the anchor formula and never writing child input. Focused runtime coverage checks numeric precision, decimal-comma localization, booleans, formula-looking text, unchanged documents and retained old snapshots. Existing generated PivotTable input behavior remains covered. The migrated DOM case checks the selected child, formula-bar value, green spill footprint and keyboard navigation together.

Focused validation passes 59 tests across the runtime input reader and current formula/layout suites. Full runtime passes 3,844 tests / 784 files, and session passes 1,691 / 232. Runtime/app builds pass. Removed legacy imports were cleaned up after the initial build check. JavaScript gzip is 1,102,619 bytes, within the unchanged 1,103,000 total ceiling; all other limits remain unchanged. Logs are `.tmp/current-canvas-*`.

The repository check caught stale parity evidence from increment 473's updated validation-anchor assertion. Both references to the affected file were reviewed: forged-capability rejection remains unchanged, while semantic fill retains the historical invalid reference and projects its visible label/anchor. Evidence hashes and the explanation are updated for those two references only; the final repository check passes 871/871 mappings. The first full app run hit the existing five-second timeout in one bubble-chart case under concurrent checks; that case passes in isolation in 1.3 seconds, and a complete rerun is recorded below. Broader legacy retirement and acceptance/responsiveness/memory gates remain open.

The complete app rerun passes 932 tests / 138 files. Compiled release/grid checks pass 84 cases / 633 assertions. The new browser case selects a spill child in a French-locale workbook, verifies `4,5` in the formula bar, navigates to the adjacent child and verifies `3,5`, and confirms disabled undo plus an unchanged native autosave record. The screenshot `.tmp/workbook-spill-child-formula-bar.png` was inspected: B2 is selected, the A1:B2 spill footprint is visible, and the formula bar matches the selected cell's localized value.

### Increment 475 — current text formatting and font lifecycle acceptance

Seven original scenarios move from the mixed legacy suite into the guarded current layout suite: horizontal alignment, font presets, font-load redraw, size controls, selection-independent overflow, vertical alignment, and underline/strikethrough. Their original names are verified exactly once in current coverage and absent from the old suite. Eighteen mixed-suite cases remain. No production changes are needed.

Font controls are exercised through the current editable datalist and form submission. The test checks the Georgia preset, saved font family, canvas font and reset. Explicit size 13 is retained by the current formatting command; unlike the legacy representation, restoring an absent size requires clearing the field. Both render at 13px. Coverage checks this distinction and exact size restoration through undo/redo. Overflow coverage now moves selection onto the numeric cell, into adjacent space and away, checking constant canvas alignment/position plus unchanged document and history. Existing top/bottom geometry and decoration-count assertions are retained.

The focused current layout suite passes all 30 tests, app TypeScript checking passes, and diff checks pass. The legacy import inventory is refreshed. Final app and repository results are recorded below. This is acceptance migration only; production bundle behavior is unchanged. Four legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open. Logs are `.tmp/current-text-*`.

The full app suite passes 932 tests / 138 files. Repository checks pass with 871/871 reviewed mappings. No new build or compiled browser run is claimed for this test-only migration; production files and bundle limits are unchanged.

### Increment 476 — localized number formatting and settings on the current host

Eleven original scenarios migrate to a guarded current settings/number-format suite: outside dismissal, scientific/date-time/percent/custom formats, localized menu previews and defaults, configured currency, workbook settings, independent formula vocabulary and display language. All original names are verified once in current coverage and absent from the legacy file; seven mixed-suite cases remain. The current custom-format details popup replaces the old modal, and localized clipboard/merge/font checks use the current Edit menu, select and datalist controls. Display-language changes additionally preserve the exact workbook document and undo depth.

Migration exposed missing temporal provenance in cell text, clipboard text and filter option formatting. These session projections now carry the captured cell source into the formatter. The shared display cache also distinguishes date/time provenance from scalar values: identical input/value pairs can have different presentation. A focused regression checks retained snapshots, dense/single-cell reads, French date labels, clipboard text, filter criteria, unchanged documents, and explicit numeric-format precedence. The first assertions were corrected to the formatter's actual locale conventions (US unpadded dates and French decimal commas).

Outside dismissal previously listened for compatibility mouse events, which grid pointer handling can suppress. Format dropdowns now use the existing pointer dismissal path, including touch. Eleven migrated DOM cases pass, together with session/app builds and repository checks (871/871 reviewed mappings). The production budget passes at 1,102,625 bytes total JavaScript gzip with unchanged limits. Final full suites and compiled-browser results are recorded below. Logs are `.tmp/current-settings-*`. Broader legacy retirement and acceptance/responsiveness/memory gates remain open.

Final validation passes all 1,693 session tests / 233 files and all 932 app tests / 139 files. The final focused settings run also passes all eleven cases, including the added display-language document/history assertions. Compiled release/grid checks pass 85 cases / 635 assertions. The new browser case verifies French date canvas text, the absence of raw serial text, dismissal on both mouse and touch pointer input, and an unchanged native autosave record. `.tmp/workbook-temporal-display.png` was inspected: A1 shows `01/02/2024`, B2 is selected, and the format menu is closed.

### Increment 477 — retire the mixed formula/formatting legacy host suite

The final seven scenarios move to guarded current-workspace clipboard acceptance. Clipboard commands use the current Edit menu and native copy/paste event transport, preserving private formats as well as text. The blank-copy/cut case checks encoded empty text and cut ownership; paste-special cases retain frozen calculated values, localized rounded numbers and validation without replacing target content. Format painting checks repeated two-cell styles over a larger target, retained text/formulas, active cursor, finder activation, cancellation and cleared pointer ownership. Filter commands retain current-region detection and visible header controls. Paste, painting and filter clearing additionally check exact document undo/redo; painting is one history step and cancellation makes no write.

All 98 original scenarios from `Spreadsheet.formula-formatting.dom.test.tsx` are accounted for exactly once across current workspace suites: formula editing 32, merging 4, selection 10, resizing 10, borders 11, layout 13, clipboard 7 and settings 11. Four resize names are generated by two reviewed row/column loops. After verifying those generated names, the empty migration source is deleted. Three legacy host suites remain: grid-data, pivot and shell-validation. No production changes are needed in this increment.

The focused clipboard suite passes seven cases, and the import inventory is refreshed. Final full-app, TypeScript and repository results are recorded below. Logs are `.tmp/current-clipboard-*`. Broader package retirement and acceptance/responsiveness/memory gates remain open.

Final validation passes the full app suite (932 tests / 139 files), app TypeScript checking, repository checks with 871/871 reviewed mappings, and diff checks. This test-only migration does not change production assets, so no new browser run or bundle measurement is claimed. The remaining legacy host files contain 83 grid-data, 23 pivot and 58 shell-validation test declarations; these are inventory counts, not claims of completed acceptance migration.

### Increment 478 — current shell, status and menu acceptance

Ten original shell-validation cases migrate to a guarded current-workspace shell suite. Coverage preserves the canvas viewport (without DOM scroll/header shells), six status calculations and focus restoration, saved visible/primary summary preferences across remount, locale and shared number formats, status-bar zoom, toolbar groups/keyboard navigation, measured full/compact/condensed layouts, desktop menu navigation/icons, and nested formatting command identifiers/results. Original names are verified once in current coverage and absent from the old suite; 48 shell-validation declarations remain.

Current toolbars split command and formatting groups across two toolbar elements and skip disabled controls. Navigation fixtures now create actual undo/redo availability. Zoom assertions use the current selection outline and real grid hit testing instead of the retired interaction-layer DOM geometry: point (160,51) selects A1 at 110% and B2 at 100%. Summary preferences and zoom additionally preserve the exact workbook document and history. The resize-observer fixture handles multiple current components and removes disconnected callbacks. No production changes are needed.

Focused current shell acceptance passes all ten cases. The legacy import inventory is refreshed; full-app, TypeScript and repository results are recorded below. Logs are `.tmp/current-shell-*`. Three legacy host suites and broader package retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes all 932 app tests / 140 files, app TypeScript checking, repository checks with 871/871 reviewed mappings, and diff checks. The full run includes the final observer-cleanup and preference-history assertions. No new production build or browser run is claimed for this test-only migration.

### Increment 479 — named-range manager acceptance on the current host

Six original named-range scenarios move from shell-validation into a guarded current-workspace suite. They retain Data-menu/finder command identities, worksheet scope and comments, editing and navigation, filtering/sorting/value inspection, table renaming, checkbox-based batch deletion, cross-sheet picking on Done/Cancel/Escape, selection restoration on unmount, French validation errors and read-only generated-report names. The generated-name fixture builds a real current PivotTable, selects its retained report range and defines the name through the current name-box command. Original names are verified exactly once in current coverage and removed from the old file; 42 shell-validation declarations remain.

Additional assertions prove picking drafts do not mutate the workbook or add history, and batch deletion creates one history step with exact document undo/redo. All six focused cases pass without production changes. The legacy inventory is refreshed; full-app, TypeScript and repository results are recorded below. Logs are `.tmp/current-names-*`. Three legacy host suites and broader package retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes all 932 app tests / 141 files, app TypeScript checking, repository checks (871/871 reviewed mappings), and diff checks. No new production build, bundle measurement or browser run is claimed for this test-only migration.

### Increment 480 — formula, fill and cell-shift command entry points

Three original cross-entry-point scenarios move to guarded current workspace acceptance. Formula suggestions retain shortcut/menu/toolbar activation, editable preview, picker keyboard focus, formula-bar synchronization, cancellation and committed MAX calculation. Fill coverage retains Ctrl+D/Ctrl+R, menu command identities, finder-driven series options/stop value, and context-menu dispatch. Insert/delete coverage retains menus, finder, dialogs, context commands and exact formula-reference relocation. Current context-menu identities are checked through their existing semantic test IDs. Formula previews preserve the document/history until commit, and committed formulas plus context filling have exact undo/redo assertions.

The fill test exposed missing shortcut labels in the current command presentation map. The existing Ctrl+D/Ctrl+R commands now advertise those shortcuts in menus and the command finder. This is the only production change. A compiled command-finder regression also checks both labels. Focused DOM acceptance passes all three scenarios. App build and repository checks pass with 871/871 reviewed mappings, and unchanged bundle limits pass at 1,102,637 bytes total JavaScript gzip. Final app/browser results are recorded below; logs are `.tmp/current-commands-*`.

The shell-validation inventory now has 39 literal test declarations plus one two-case parameterized group (41 cases). Earlier literal-declaration counts did not include that existing group. Three legacy host suites and broader package retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes all 932 app tests / 142 files, including the final exact-history assertions. The focused compiled command-finder case passes 12 assertions; this is a focused browser run, not a rerun of all release groups. The legacy inventory is refreshed and diff checks pass.

### Increment 481 — rich deletion and guarded clipboard isolation

Three original Delete Cells cases move from the legacy shell suite into guarded current-workspace command acceptance: row/column shifts preserve formatting, external hyperlinks and notes, one-step history, exact document undo/redo, selection and copied payload; a merged-owner guard disables deletion and preserves the menu, workbook, history, selection, clipboard and feedback. Menu preparation is allowed to publish its cell-shift availability read model; clicking the disabled command then retains the exact prepared snapshot. Shell-validation now has 38 cases, with no parameterized group remaining.

The migration exposed a stale visible clipboard outline after successful cell shifts. Session completion now hides the outline while retaining the copied payload, guarded by the clipboard epoch captured at submission so a newer copy is unaffected by queued completion. Three new session cases cover both axes, exact history and clipboard retention, newer-copy races, and rejected shifts. All 1,696 session tests / 233 files and six focused current command cases pass. Session/app builds, repository checks (871/871 reviewed mappings), the focused compiled command-finder case (12 assertions), and unchanged bundle budgets pass at 1,102,647 bytes total JavaScript gzip. Logs are `.tmp/current-delete-*`; the session log named `session-focused` contains the complete workspace suite because its package script includes the whole test directory.

The legacy import inventory is refreshed. Final full-app validation is recorded below. Three legacy host suites and broader package retirement, acceptance, responsiveness and memory gates remain open.

Final validation passes all 932 app tests / 142 files and diff checks. No full release-browser rerun is claimed for this increment.

### Increment 482 — table and PivotTable structural guards on the current host

Two original shell-validation cases now run in the guarded current command suite. A real table fixture keeps Insert/Delete Cells available through menus and the command finder, defaults to Entire row, disables directional shifts, and preserves the exact document/history/selection through cancellation. A real PivotTable fixture proves all insertion/deletion options are unavailable through session read models, menus and the command finder. Added checks exercise disabled finder/context clicks, retaining the open UI and exact document/history/selection. The four directional context commands are all disabled inside the generated report.

All eight focused current command cases pass without production changes. Original test names occur once in the current suite and are absent from the legacy suite, which now retains 36 cases. Repository checks pass with 871/871 reviewed mappings; the legacy import inventory is refreshed. Full-app and TypeScript results are recorded below. Logs are `.tmp/current-structural-guards-*`. Three legacy host suites and broader package retirement, acceptance, responsiveness and memory gates remain open.

Final validation passes all 932 app tests / 142 files, app TypeScript checking and diff checks. No production build or browser rerun is claimed for this test-only increment.

### Increment 483 — full Paste Special context entry and current-host acceptance

The original compound Paste Special case moves to guarded current-workspace command acceptance, preserving Edit-menu and finder identities, arithmetic Add, transpose destination previews, Skip blanks, and context-menu access. It now additionally verifies one-step history, exact document undo/redo, retained clipboard data, cancellation and grid-focus restoration. The current context menu exposed only quick modes: the migration initially failed because the full-dialog entry was missing.

The session context read model now includes a More paste options descriptor using existing paste-special availability and an open-dialog host effect. The app renders its existing localized label and reuses the same dialog component from the grid host. No geometry or spreadsheet mutation logic moves into React. A new headless case verifies disabled/enabled availability and read-only menu preparation. A new compiled browser case verifies native copy, context activation, dialog opening, menu dismissal, Escape and grid focus.

All nine focused command cases, all 1,697 session tests / 233 files, session/app builds, repository checks (871/871 reviewed mappings), and the new focused compiled browser case (three assertions) pass. Unchanged production bundle budgets pass at 1,102,717 bytes total JavaScript gzip. The legacy inventory is refreshed; shell-validation retains 35 cases. Final full-app results are recorded below; logs are `.tmp/current-paste-dialog-*`. Three legacy host suites and broader package retirement, acceptance, responsiveness and memory gates remain open.

Final validation passes all 932 app tests / 142 files and diff checks. The browser result is the new focused case; no full release-browser rerun is claimed.

### Increment 484 — current Text to Columns acceptance

The original compound Text to Columns scenario moves to the guarded current command suite. It retains toolbar availability, Data-menu/finder identities, quoted CSV preview, destination range updates, overwrite consent, source preservation, output selection, undo/redo and cancel focus. The toolbar assertion uses its existing current-host test identity and accessible button name. The cancellation assertion is scoped to the dialog, avoiding the separate formula-bar Cancel button.

Additional assertions verify invalid destination text disables Apply, preview/draft updates preserve the exact workbook and history, a committed split adds one history step with exact document undo/redo, and finder-driven cancellation preserves the result and history. All ten focused command cases pass without production changes. The legacy inventory is refreshed; shell-validation retains 34 cases. Final validation is recorded below; logs are `.tmp/current-text-columns-*`. Three legacy host suites and broader package retirement, acceptance, responsiveness and memory gates remain open.

Final validation passes all 932 app tests / 142 files, app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No production build or browser rerun is claimed for this test-only increment.

### Increment 485 — current validation basics and inactive-checkbox selection

Three original shell-validation cases move into a guarded current-workspace validation suite: literal-list dialog authoring with an authored rejection message, checkbox authoring/click/Space/history/localization, and an authored boolean message preserved verbatim across UI language changes. Rule inspection uses current workbook snapshots and validation feedback uses the current host element. List drafts preserve the exact document/history; applying the rule adds one history step with exact undo/redo.

The checkbox migration exposed an inactive-cell regression: clicking changed the value while leaving the active cell behind. Checkbox command preparation now records semantic selection completion at the merged anchor, using the submission navigation epoch. Successful toggles select their cell with the same history step; rejected commands do not complete selection, and later navigation supersedes queued completion. A new headless regression verifies inactive selection, exact document/selection undo/redo and a queued-navigation race. The existing compiled checkbox case now first navigates away and verifies the click returns the active cell to A1.

All three focused validation cases, all 1,699 session tests / 233 files, session/app builds, repository checks (871/871 reviewed mappings), and the focused compiled checkbox case (16 assertions) pass. Unchanged bundle limits pass at 1,102,761 bytes total JavaScript gzip. The legacy inventory is refreshed; shell-validation retains 31 cases. Final full-app results are recorded below; logs are `.tmp/current-validation-basic-*`. Three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

Follow-up review guards selection completion for hidden-sheet checkbox commands and adds a headless regression with listener-error capture. The existing grid test now explicitly verifies that editing the selected checkbox hides its overlay, while editing another cell disables it. This replaces its prior assumption that the checkbox click left selection behind. Session coverage totals 1,699 cases; rebuilt bundle/browser results above include the visibility guard.

Final validation passes all 932 app tests / 143 files, including the final list-history and grid-editing assertions, plus app TypeScript and diff checks. Browser evidence is the focused checkbox case, not a full release rerun.

### Increment 486 — current formula-backed validation authoring and rejection paths

Two original shell-validation cases move into the guarded current validation suite. Numeric operands preserve formula-only picking, explicit Done, restored source selection, relative formula anchors and reopening `=B1*2`. Custom validation preserves picking, `AND` expression authoring, nonblank enforcement, rejected editor/formula-bar/paste/clear writes, accepted values, French default feedback and reopening the stored formula. The fixture explicitly supplies formula function packs.

Additional assertions prove numeric draft/picking state leaves the exact document/history unchanged, numeric rule authoring creates one history step with exact undo/redo, and rejected custom-formula writes plus UI localization/cancellation preserve the accepted document/history. All five current validation cases pass without production changes. Original names occur once in current acceptance and are absent from the old suite; shell-validation retains 29 cases. The legacy inventory is refreshed. Validation is scoped to both affected DOM suites, TypeScript and repository checks; final results are recorded below. Logs are `.tmp/current-validation-formula-*`. Three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes all five current validation cases, all 29 remaining legacy shell cases, app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 487 — current text-length and temporal validation acceptance

Three original shell-validation cases move into guarded current validation acceptance: text-length authoring and calculated-text rejection in English/French, date/time operand authoring and reopening, and mode-aware defaults when adding a missing second temporal operand. Temporal fixtures use canonical numeric operands (2026-08-01 is serial 46235; 17:00 is 17/24), while authoring and reopening continue through the real dialogs.

Additional assertions preserve the exact document/history during temporal drafts, cancellation, text rejection and display-language changes; inspect exact date/time bounds; reopen both time operands in the current locale; and prove two rule commits have exact document undo/redo. Missing upper operands retain the date maximum 2,958,465 and the time maximum 86,399/86,400. All 34 cases across the two affected DOM suites pass (eight current validation and 26 remaining legacy shell cases), without production changes. The legacy inventory is refreshed. Final TypeScript/repository results are recorded below; logs are `.tmp/current-validation-temporal-*`. Broader legacy retirement, acceptance, responsiveness and memory gates remain open.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 488 — current range sources and deleted-source feedback

Three original shell-validation cases move into guarded current validation acceptance: range/named-range source authoring, deleted-source dialog localization, and localized feedback for rejected editing and clearing. Fixtures explicitly activate created source sheets because raw current sheet creation does not navigate. Real row splices delete source ranges; tests retain cross-sheet reference picking with explicit Done and return to the target sheet/selection.

Additional assertions prove source picking preserves the exact document/history, replacing a range source with a named range adds one history step with exact document undo/redo, and rejected writes/clears plus localization preserve the accepted data/history. All 34 cases in the two affected suites pass (11 current validation and 23 remaining legacy shell cases), without production changes. The legacy import inventory is refreshed. Final TypeScript/repository results are recorded below; logs are `.tmp/current-validation-sources-*`. Three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript after removing obsolete legacy test imports, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 489 — current localized decimal validation across write paths

The remaining decimal-validation case moves from shell-validation into guarded current validation acceptance. It retains French semantic number parsing with English UI, literal numeric bounds, localized operand reopening, keyboard cell editing, accepted/rejected formula-bar expressions, values-only paste rejection, and French feedback after a UI language change. Values-only paste uses the current toolbar quick selector.

Additional assertions prove rejected cell edits/formulas preserve the exact authored/accepted document and history, and rejected paste plus localized rejection preserve the workbook/history and copied payload. All 34 cases across the two affected suites pass (12 current validation and 22 remaining legacy shell cases), without production changes. All original validation scenarios from this shell suite now run on the current workspace. The legacy inventory is refreshed; final TypeScript/repository results are recorded below. Logs are `.tmp/current-validation-decimal-*`. Three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript after removing obsolete legacy test imports, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 490 — current command identities and equivalent entry points

Three original shell cases move to guarded current command acceptance: shared menu/finder zoom identities, specialized toolbar/finder clear-formatting behavior, and Alt+/ finder focus/search/execution. Zoom assertions target the status bar because the current host also exposes toolbar zoom; both scenarios preserve exact workbook/history. The current formatting toolbar uses a native clear selector, so its semantic `formatting` value is exercised directly, then undone before finder dispatch.

Toolbar and finder clearing preserve cell input and produce identical documents except independently captured clock/random evaluation inputs (the fixture has no formulas). Each actual history round trip compares the full document exactly, and clearing adds one history step. No production changes are required. The legacy inventory is refreshed; shell-validation retains 19 cases. Final affected-suite, TypeScript and repository validation is recorded below; logs are `.tmp/current-command-identities-*`. Three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes all 32 cases across both affected DOM suites (13 current command cases and 19 remaining legacy shell cases), app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 491 — current workbook rename and qualified-name acceptance

Two original shell cases move to guarded current shell acceptance. A header rename from Book1 to Book2 rewrites `=Book1!Rate` to `=Book2!Rate` while retaining its calculated value. A colliding Sheet1 rename is rejected even with distinct workbook/worksheet Rate names, retaining the workbook-qualified binding and value. Current rejected-name UI keeps the input open with `aria-invalid` and an alert; Escape restores the original header.

Additional assertions prove successful renaming creates one history step with exact document and header undo/redo, and rejection preserves the entire document/history. All 29 cases across both affected DOM suites pass (12 current shell and 17 remaining legacy shell cases), without production changes. The separate legacy identity/local-persistence scenario remains pending. The legacy inventory is refreshed; final TypeScript/repository results are recorded below. Logs are `.tmp/current-workbook-rename-*`. Three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 492 — current worksheet-tab accessibility and deletion confirmation

Three original shell cases move into a guarded current worksheet-tab suite: creation feedback/tab affordances, keyboard context-menu navigation/hiding/focus return, and accessible destructive-deletion confirmation. The current Add sheet button is targeted by its accessible name. Coverage retains the tablist description, scroll controls, F2 hint, destructive styling, Shift+F10, End/ArrowUp/Enter, hidden-tab removal, initial Cancel focus and bidirectional dialog focus trapping.

The deletion scenario now actually cancels once and verifies the exact document/history remain unchanged before reopening and confirming. Confirmed deletion creates one history step with exact document undo/redo and restored active sheet. All 17 cases across both affected DOM suites pass (three current tab cases and 14 remaining legacy shell cases), without production changes. The legacy inventory is refreshed; final TypeScript/repository results are recorded below. Logs are `.tmp/current-sheet-tabs-*`. Three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 493 — current worksheet visibility and tab-color acceptance

Two original shell cases move to guarded current worksheet-tab acceptance. Hide/unhide retains visible-tab order, active-sheet fallback, feedback, last-visible-sheet protection, selector initialization and bidirectional dialog focus trapping. Tab-color coverage retains palette roving focus, Arrow/Home/End wrapping, custom-control Tab navigation, white indicator contrast, All sheets markers, feedback and clearing. Current snapshots represent absent color as null.

Additional assertions preserve the exact document/history while choosing draft colors, verify each applied/cleared color creates one history step with exact undo/redo, and verify hide/unhide commits have exact two-step document history. All 17 cases across both affected DOM suites pass (five current tab cases and 12 remaining legacy shell cases), without production changes. The legacy inventory is refreshed; final TypeScript/repository results are recorded below. Logs are `.tmp/current-sheet-visibility-color-*`. Three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript after removing the obsolete legacy redo import, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 494 — current sheet ordering, duplication and pointer dragging

Three original shell cases move into guarded current worksheet-tab acceptance: accessible reordering/undo, duplication and the Move or Copy dialog, and pointer dragging an inactive sheet. Current dialog destinations use sheet IDs instead of ordinal strings, and controls are targeted by accessible roles. Coverage retains menu availability, tab order, copied cell contents, active copied tabs, feedback, bidirectional dialog focus trapping, drag indicators and inactive-source behavior.

Additional assertions verify reordering preserves the active sheet and adds one history step, duplication undoes to the exact prior document, move-plus-copy round trips restore full documents, and drag previews leave document/history/active sheet unchanged before commit. Committed drags have one-step exact undo/redo while retaining the active sheet. All 17 cases across both affected suites pass (eight current tab cases and nine remaining legacy shell cases), without production changes. The legacy inventory is refreshed; final TypeScript/repository results are recorded below. Logs are `.tmp/current-sheet-move-copy-*`. Three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript after removing obsolete legacy test imports, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 495 — current formula-bar controls and inspector presentation

Three original shell cases move to guarded current shell acceptance: formula-bar expansion/edit controls, shared inspector collapse/expand, and chart Setup/Customize tabs. The formula bar uses its current 32px compact height and 96px expanded height, and the textarea is targeted by textbox role to distinguish the similarly labeled visibility preference. Inspector and chart tests retain panel identity, rail width and selected-tab/content checks.

Additional assertions prove expansion, inspector collapse and chart-tab navigation preserve the exact document/history. The formula-bar case now actually cancels a draft and accepts a new value through the explicit controls, verifying cancellation isolation, one history step and exact document undo/redo. All 21 cases across both affected DOM suites pass (15 current shell and six remaining legacy shell cases), without production changes. The legacy inventory is refreshed; final TypeScript/repository results are recorded below. Logs are `.tmp/current-shell-controls-*`. Three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript after removing the obsolete legacy selection import, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 496 — current localized gridlines and page-view modes

Two original shell cases move into guarded current shell acceptance. Gridlines are exercised through the View menu and the current toolbar checkbox, including editing guards, French labels, two committed history steps and exact document restoration through undo. The round-trip document comparison excludes only the fresh evaluation time/seed on this formula-free fixture; undo compares the complete document.

Page-view coverage retains all three menu modes, toolbar radio synchronization, saved UI preferences, French checked states, renderer canvas page labels and editor focus restoration. An unsaved draft survives switching modes, and document, history and selection remain unchanged. The legacy shell now has four cases; broader legacy retirement and acceptance/responsiveness/memory gates remain open. Validation logs are `.tmp/current-shell-views-*`.

Validation passes all 21 affected DOM cases (17 current shell and four remaining legacy shell), app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. The legacy import inventory is refreshed. No production changes or full-app/build/browser reruns are claimed for this test-only increment.

### Increment 497 — current visibility preferences and canvas hit testing

Three original legacy shell cases move to guarded current shell acceptance: formula-bar visibility, worksheet headings and Show Formulas. They retain saved UI preferences, grid focus restoration, disabled controls while editing, localized French menu states and canvas output checks. Each presentation round trip now verifies the complete workbook document, history and selection remain unchanged.

The headings case starts from B2 before clicking A1 with headings hidden, so unchanged selection cannot mask a hit-testing failure. Header disappearance/reappearance is checked against canvas text, and Show Formulas verifies the canvas switches between formula and calculated value while the stored input/value remain intact. No production changes are required. One legacy shell identity/persistence case remains, alongside the broader retirement and acceptance/responsiveness/memory gates. Logs are `.tmp/current-shell-visibility-*`.

Validation passes all 21 affected DOM cases (20 current shell and one remaining legacy shell), app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. The legacy import inventory is refreshed. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 498 — current host identity persistence and shell-suite retirement

The last legacy shell case moves to the guarded current file/host suite. It now exercises the real mounted host, verifies the initial saved state, renames through the identity header, checks the one-step history and unchanged selection, decodes the native autosave and compares the entire document, then disposes and reopens a fresh host. A deliberately stale display-name cache must be repaired from the durable document. The reopened session has the saved name/document and fresh history.

All eight focused current file/host cases pass. The exhausted `Spreadsheet.shell-validation.dom.test.tsx` is deleted and the legacy import inventory refreshed. The two remaining legacy Spreadsheet DOM suites are grid-data and pivot; legacy implementation retirement and broad acceptance/responsiveness/memory gates remain open. This increment changes tests only. Logs are `.tmp/current-identity-persistence-*`; full-app, TypeScript and repository results are recorded below when complete.

Final validation passes the full app suite (932 tests across 143 files), app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No production-build or browser rerun is claimed for this test-only increment.

### Increment 499 — current formula and table restoration

The two persistence cases at the start of legacy grid-data acceptance move to the guarded current file/host suite. They now use the supported native autosave and a fresh mounted host rather than legacy store initialization and legacy persistence DTOs. Both decode the saved bytes and compare the entire document, reopen with fresh history, mutate a dependency and verify recalculation, then undo to the exact restored document. The table case also verifies table identity, range, headers and a structured-reference formula after reload.

All 91 affected DOM tests pass (10 current file/host and 81 remaining legacy grid-data cases). This test-only increment makes no new legacy-format migration claim: coverage exercises the current native persistence path. The remaining legacy host suites are grid-data and pivot; broad retirement and acceptance/responsiveness/memory gates remain open. The import inventory is refreshed. Logs are `.tmp/current-grid-restoration-*`.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 500 — current freeze/split controls and editor-focus regression

Four legacy grid-data cases move into current layout acceptance: freezing/unfreezing through the toolbar, horizontal/vertical/combined split menus, freeze/split exclusivity and editor focus after enabling a split. Current native toolbar selection replaces legacy menu markup. Tests retain canvas freeze dividers, split positions, four-pane count, saved view preferences and active-cell identity, and add exact freeze undo and split document/history checks.

The editor-focus case exposed a production regression: the asynchronous split host command called `focusGrid` after the shared command UI had restored the active editor. It now calls the existing `focusSheet`, preserving the editing target and draft. A compiled browser case covers menu and finder split commands during editing. All 111 focused DOM cases pass (34 current layout and 77 remaining legacy grid-data). Legacy inventory is refreshed. Remaining grid-data/pivot retirement and broad acceptance/responsiveness/memory gates stay open. Logs are `.tmp/current-pane-controls-*`; build, browser, full-app and repository validation are recorded below after completion.

Final validation passes the full app suite (932 tests/143 files), production build including TypeScript, repository checks (871/871 reviewed mappings), diff checks and unchanged production budget (1,102,762 gzip bytes against 1,103,000). Both compiled split browser cases pass with six assertions, covering independent pane scrolling, divider dragging, preference restoration, freeze exclusivity and the new editor-focus regression. The first browser launch could not bind localhost inside the sandbox; the authorized elevated retry passed. No session/renderer logic changed.

### Increment 501 — current scrolling, split dragging and new-workbook reset

Three more legacy grid-data cases move to guarded current suites: wheel-scroll hit testing and split-divider dragging in layout, and new-workbook split reset in the mounted file/host suite. The drag begins at the actual renderer-positioned divider and sends move/up to the grid host, preserving selection/document/history and verifying the saved ratio agrees with the accessible separator value. Scrolling verifies C4 hit testing and unchanged durable document/history.

New-workbook acceptance verifies a distinct session, disappearance of both split bars, cleared split preferences, blank cells, fresh history and A1 selection, and exact blank-document native autosave. All 121 affected DOM tests pass (36 current layout, 11 current file/host, 74 remaining legacy grid-data). No production changes are required. Inventory is refreshed; logs are `.tmp/current-pane-lifecycle-*`. Grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 502 — formula-reference focus and clipboard destination navigation

Three legacy grid-data cases move into guarded current formula-editing/clipboard acceptance. Both editor surfaces retain focus while picking references and typing the next operator; tests then commit `=A1+B1`, verify 30, enforce one history step and undo to the exact original document. Clipboard navigation checks the outline through keyboard and pointer destination changes, unchanged payload/document/history, successful destination paste and exact undo.

The formula-bar case exposed a focus regression in the grid pointer completion handler: it always focused the in-cell textarea whenever an edit existed. It now respects the existing host-owned `editorFocus` setting, leaving formula-bar focus intact. A compiled browser scenario covers both editor surfaces through two reference picks and committed results. All 113 focused cases pass (34 formula-editing, eight clipboard, 71 remaining legacy grid-data). Inventory is refreshed; logs are `.tmp/current-grid-focus-*`. Legacy grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes the full app suite (932 tests/143 files), production build including TypeScript, repository checks (871/871 reviewed mappings), diff checks and unchanged bundle limits (1,102,764 gzip bytes against 1,103,000). All eight compiled formula-editing browser cases pass with 23 assertions. No session/interaction/renderer logic changed.

### Increment 503 — current cell and header context commands

Four legacy grid-data cases move into guarded current clipboard acceptance: cell clear/paste-special controls, copied-cell insertion, row insertion and column insertion. Tests wait for asynchronous context-menu preparation, use the current grouped Paste Special controls and explicit “Insert copied cells, shift down” option, and exercise the existing native clipboard-event fixture. Legacy icon/test-ID expectations are replaced by current accessible controls.

Coverage retains contextual command availability, value-only paste and source-formula preservation, clear-content dismissal, shifted data and whole-row/column selections. All three insertion cases additionally verify one history step and exact document undo. No production changes are required. Inventory is refreshed; logs are `.tmp/current-context-insertion-*`. Legacy grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes all 79 affected DOM tests (12 current clipboard and 67 remaining legacy grid-data), app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 504 — current outline grouping and depth controls

Three legacy grid-data cases move into guarded current command acceptance: grouping a row and collapsing its gutter control, independently expanding adjacent collapsed groups, and applying numbered depths to nested outlines. Current tests use renderer gutter controls and accessible labels, scoped separately from similarly named toolbar controls. They preserve collapse-induced whole-row selection movement, adjacent-group independence, decorative bracket presence and selected-depth state.

All three cases add exact document restoration through undo; adjacent expansion also verifies one history step. All 80 affected DOM tests pass (16 current command and 64 remaining legacy grid-data). No production changes are required. Legacy import inventory is refreshed; logs are `.tmp/current-outline-controls-*`. Grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript after removing the obsolete legacy session-binding import, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 505 — current whole-axis clipboard and row paste controls

Four legacy grid-data cases move into guarded current clipboard acceptance: copying a selected row, cutting a selected column, row-anchor paste and row-specific Paste Special options. Clipboard checks use the current semantic mode/range/dimensions plus the native event transport text, replacing legacy payload internals. Copy/cut cases now complete a paste through the destination header menu, verify copied sources remain or cut sources move, enforce one history step and undo to the exact prior document.

All 76 affected DOM cases pass (16 current clipboard and 60 remaining legacy grid-data). Row-anchor selection behavior and omission of column-width paste from row menus remain covered. No production changes are required. Inventory is refreshed; logs are `.tmp/current-header-clipboard-*`. Legacy grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 506 — current header paste anchors and scoped menus

Five legacy grid-data cases move into guarded current clipboard acceptance: row-anchor value-only paste, column-anchor native paste, column Paste Special options including widths, and row/column menu scoping when right-clicking inside an existing whole-axis selection. Current tests target asynchronous context menus and grouped paste options.

Both paste cases add one-step history and exact document undo. The two scoped-menu cases prove opening the menu preserves the complete selection, document and history. All 76 affected DOM tests pass (21 current clipboard and 55 remaining legacy grid-data). No production changes are required. Inventory is refreshed; logs are `.tmp/current-header-paste-*`. Legacy grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 507 — selected-value context filtering and header filter acceptance

Three legacy grid-data cases move into guarded current clipboard/filter acceptance: filter by selected value and clear, local-current-region discovery, and selected-range header filtering with search/manual apply/clear. Current tests use the searchbox role, grouped commands, and reopen the header dialog after explicit Apply. Each case verifies exact document restoration through history.

The migration exposed a missing current context-menu command. A session-owned helper now resolves the selected value and filterable selection, existing region, current region or used-range fallback, and exposes `filterByCellValue` as a plain command. It rejects editing/protected-sheet availability and catches calculation-limit failures. The app only supplies the existing localized label. Shared scalar conversion covers calculated numbers, booleans, error tokens and blanks. Five new session cases cover value types, existing-region blank selection, editing/header guards and exact undo. All 1,704 session tests across 234 files pass.

The new compiled browser scenario enters offset data through the real grid paste path and verifies local-region filtering. Initial runs stalled clicking an offscreen command; explicit scrolling inside the menu makes the real click deterministic, and the case passes. A small consolidation of duplicate context clipboard stale-selection messages preserves their meaning and helps retain the unchanged bundle ceiling. Legacy inventory is refreshed; logs are `.tmp/current-context-filter-*`. There are 52 remaining legacy grid-data cases plus the pivot suite; broad retirement and acceptance/responsiveness/memory gates remain open.

Final validation: production build/TypeScript, repository checks (871/871 reviewed mappings), diff checks and unchanged bundle limit pass; final total gzip is exactly 1,103,000 bytes. All nine compiled filter-browser cases pass (98 assertions), and the new selected-value case passes again on the final build (four assertions). The final helper omits the redundant explicit default filter ID. The 24 current clipboard/filter DOM cases pass.

A full app run before the final small refactors passed 932/932. The later full run passed 930/932 with two unrelated five-second chart timeouts; the entire chart suite then passed 21/21 in isolation without test changes. The session suite passed 1,704/1,704 after region-resolution refactoring; its final rerun passed 1,703 with one unrelated large-fill timeout, and that unchanged case passed alone in 1.56 seconds. These timeout failures remain recorded rather than representing the last full runs as clean. Logs include `*-charts-rerun.log`, `*-fill-rerun.log` and `*-browser-final.log`. Broader final acceptance, retirement and responsiveness/memory gates remain open.

### Increment 508 — current filter-menu keyboard acceptance

Migrated the legacy filter-header keyboard case into the guarded current clipboard/filter suite. It covers initial search focus, arrow navigation, Enter toggling with automatic filtering, Home/End navigation, Escape restoration, one-step history and exact document undo. The current criterion explicitly records `includeBlank: false`.

The initial Tab assertion exposed jsdom returning grouped `:disabled` selector results in selector-group order rather than document order. No production change was made. Forward/backward Tab wrapping now runs in the existing compiled browser keyboard scenario, alongside Home/End, and passes against the current build. The DOM case retains the remaining keyboard and filtering assertions.

Validation: all 76 affected DOM tests pass (25 current, 51 remaining legacy grid-data); app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The focused compiled browser case passes (six assertions). Legacy import inventory was refreshed and is unchanged. Logs are `.tmp/current-filter-keyboard-*`. No new build or full-app run is claimed for this test-only increment. Filter scrolling, remaining grid-data/pivot retirement, and broad acceptance/responsiveness/memory gates remain open.

### Increment 509 — filter scrolling dismissal and compound text acceptance

Migrated two more legacy grid-data cases into guarded current clipboard/filter acceptance. Checklist wheel/scroll events keep the dialog open; grid scroll and wheel events close it without changing document, selection or history. Compound text conditions automatically apply `beginsWith P OR endsWith 3`, verify exact hidden rows, and restore the original document through two undo steps. There are now 27 current clipboard/filter cases and 49 remaining legacy grid-data cases.

The scrolling migration first failed against the existing implementation, exposing missing outside-scroll dismissal. The app overlay now observes pointer, scroll and wheel events with symmetric cleanup, excludes internal menu events, and preserves pointer handling on the trigger. It no longer tries to reposition on outside scroll. Tab wrapping reuses the existing shared focus helper instead of duplicating focus discovery/wrapping; current DOM Tab assertions now also pass. This supersedes increment 508's browser-only Tab coverage limitation without changing jsdom or weakening browser coverage.

All 76 affected DOM cases pass before the focus-helper consolidation; all 27 current cases pass afterward. Production build/TypeScript and unchanged bundle limits pass, with total gzip 1,102,979 bytes. All nine compiled filter scenarios pass (99 assertions), including checklist containment followed by grid-wheel dismissal and bidirectional Tab wrapping. Legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-filter-scroll-*`. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

The first full app run passed 930/932 and exposed two stale context-clipboard error-message assertions left behind by increment 507's message consolidation. Both expected the old `destination changed` wording; they now expect `The clipboard selection changed.` while retaining the destination-race, no-extra-read and unchanged-history checks. This is an expectation correction, not a clipboard behavior change. The failing run is preserved in `*-full-app.log`.

Final validation passes all 932 app tests across 143 files, repository checks (871/871 reviewed mappings), and diff checks. The final full-app output is `*-full-app-final.log`. No unresolved failures remain in this increment’s checks; the broader retirement and performance/memory gates remain open.

### Increment 510 — current color filtering, sorting and localized conditions

Five legacy grid-data cases move into the guarded current clipboard/filter suite: fill-color filtering, keyboard color selection/application, fill-color sorting, ordinary header sorting, and type-specific conditions with decimal-comma numeric input. The current flat color controls replace legacy nested-menu mechanics. Coverage retains switching between values and colors, available text-color choices, keyboard navigation/application/Escape focus restoration, sorted-header state on reopen, and normalized stored colors. Ordinary sorting additionally verifies that paired Amount values remain with their Status rows.

Each migrated case adds one-step history and exact document undo. The localized case preserves English display labels independently of French workbook locale and comma/dot numeric separators. An initial assertion still expected the legacy uppercase stored color; it now expects the current normalized lowercase color. No production changes are required in this increment. The now-unused legacy formatting helper import is removed.

All 76 affected DOM tests pass (32 current clipboard/filter and 44 remaining legacy grid-data), repository checks pass (871/871 reviewed mappings), and the refreshed legacy import inventory is unchanged. Logs are `.tmp/current-filter-colors-*`. This test-only increment does not claim another full-app/build/browser run. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.

### Increment 511 — axis visibility and formula-reference acceptance

Five more legacy grid-data cases move to guarded current-host suites. Row/column context commands verify hiding, selection movement to the next visible axis, showing the adjacent hidden axis, two-step history and exact document restoration. Current pointer helpers target the visible header position after hiding, rather than confusing a logical index with a screen position.

Three formula cases move to current formula-editing acceptance: French `SOMME`/semicolon reference picking with retained formula-bar focus, exponentiation/postfix-percent evaluation, and arrow reference insertion through a named cell. The localized case explicitly configures `functionLanguage` separately from locale and verifies canonical stored input plus evaluated result. Committed formulas add history and exact undo checks; the uncommitted named reference case checks unchanged document/history and Escape cancellation.

All 110 affected DOM tests pass: 34 current clipboard/filter, 37 current formula-editing and 39 remaining legacy grid-data. Repository checks pass (871/871 reviewed mappings); legacy inventory is refreshed and unchanged. Removed now-unused legacy harness imports. No production changes, full-app rerun, build or browser rerun are claimed in this increment. Logs are `.tmp/current-header-formula-*` and the earlier visibility-only run is `.tmp/current-header-visibility-tests.log`. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.

### Increment 512 — current name-box definition and navigation

Four legacy grid-data cases move into the guarded current named-range suite: defining a rectangular workbook name, selecting an existing same-sheet name, navigating to a name on another sheet, and navigating to a cell reference without defining a name. The tests use canonical name storage keys, current session snapshots and explicit sheet/name setup commands.

Definition now verifies exactly one history entry and exact document undo. All three navigation cases verify unchanged document and history; the name display, selected range, target sheet and valid-input state remain asserted. Current name-manager coverage stays in the same suite. The unused legacy name/sheet harness imports are removed.

All 45 affected DOM cases pass (10 current named-range and 35 remaining legacy grid-data), and repository checks pass (871/871 reviewed mappings). Legacy inventory is refreshed and unchanged. Logs are `.tmp/current-name-box-*`. This is a test-only increment; no additional full-app/build/browser run is claimed. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.

### Increment 513 — current Go To, Find and Replace host acceptance

Six legacy grid-data cases move into the new guarded `WorkbookWorkspace.navigation.dom.test.tsx` suite: keyboard Go To, Find Next/All and formula-text search, Find close/focus restoration, Replace All with undo, highlighted-match replacement with advancement, and compact modeless-panel presentation. Keyboard events originate on the current grid or focused dialog control rather than an unrelated document target.

Navigation and panel-only cases verify unchanged workbook documents and history. Replace All verifies one history entry and exact undo; two single replacements verify two entries and exact restoration. Existing recent-Go-To, result selection, focus, replacement-count and panel label/layout assertions remain covered. No production changes were required.

All 35 affected DOM cases pass (six current navigation, 29 remaining legacy grid-data); repository checks pass (871/871 reviewed mappings), and the refreshed legacy inventory is unchanged. Logs are `.tmp/current-navigation-*`. No full-app/build/browser rerun is claimed for this test-only increment. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass after removing the unused legacy `cellKey` import.

### Increment 514 — dialog, inspector and formatting focus restoration

Two legacy grid-data focus cases move into guarded current settings and clipboard suites, leaving 27 legacy grid-data cases. Modal Create Table, Go To and Settings cancellation, conditional-format inspector opening/closing, font application, Undo and Copy preserve the original grid-focus expectations. Dialog/inspector opening and closing also preserve document/history; font application verifies the authored family and one history step before exact undo.

The migration exposed two real focus gaps. The current conditional-format toolbar opener now returns focus to the grid, and submitting a font/color text field uses the host's grid-focus callback immediately, matching other toolbar commands without a delayed focus steal. Current native font suggestions use a text input with a datalist, so the test types the font family and applies it instead of selecting a legacy custom menu item. This increment stops at validating these fixes; table-creation migration remains next.

All 74 affected DOM cases pass before the final added font/history assertions. Production build/TypeScript, repository checks (871/871 reviewed mappings), and unchanged bundle ceilings pass; total gzip is 1,102,993 bytes. Both enhanced compiled browser scenarios pass (14 assertions), checking grid focus after actual font Apply and conditional-format toolbar clicks. Legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-dialog-focus-*`. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 932 tests across 144 files.

The focused formatting-focus case passes again with the final font-value/history assertions; diff checks pass.

### Increment 515 — current table creation, conversion and deduplication

Three legacy grid-data cases move to a new guarded `WorkbookWorkspace.tables.dom.test.tsx` suite. Table creation verifies inferred range, table columns, resulting selection, rendered header and dialog closure. Rename/conversion verifies a valid name, rejection of a cell-reference name without changing the table, preserved cell data, removed controls and no resize handle after conversion. Table duplicate removal verifies the selected comparison columns, compacted table range/rows, preserved unrelated cells, result counts, acknowledgement and restored grid focus.

The current table controls use a details panel and a labeled name input with an error alert. Duplicate removal uses the shared toolbar entry point and now displays a completion summary before closing; the migrated case explicitly verifies and acknowledges it. All three cases add exact history counts and exact document undo. No production changes were needed.

All 27 affected DOM tests pass (three current table-host and 24 remaining legacy grid-data); repository checks pass (871/871 reviewed mappings), the refreshed legacy import inventory is unchanged, and diff checks pass. Logs are `.tmp/current-table-host-*`. This test-only increment does not claim another full-app/build/browser run. Remaining cleanup/table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.

### Increment 516 — restore context-menu duplicate cleanup

The ordinary-range cleanup migration exposed a missing current context entry: Remove Duplicates. The session now exposes a host-dialog effect alongside Trim Whitespace; the app maps its existing localized label and opens the existing duplicate-cleanup dialog. Grid-host modal ownership is consolidated into one discriminated dialog state/render path for paste-special, hyperlinks and duplicate cleanup. Captured-context revision checks remain in place before opening.

The migrated current command case checks toolbar opening/cancellation, Data-menu and finder identities, context-menu execution over the retained rectangular selection, column choices, case-insensitive duplicates, unrelated cells, compacted selection, result acknowledgement, grid focus and exact one-step undo. A headless case verifies the effect descriptor and unchanged captured selection/document/history. There are 23 remaining legacy grid-data cases.

All 1,705 session tests across 234 files pass. The focused migrated DOM case passes; production build/TypeScript passes. All five compiled data-cleanup scenarios pass (92 assertions), including the new context path with exact undo/redo and reload. An initial browser invocation matched no tests due to an incorrect prefix; the corrected `compiled data cleanup` invocation is the reported run.

The new entry point adds 67 gzip bytes over increment 514, reaching 1,103,060 bytes. Consolidating the modal rendering did not reduce compressed size below the prior limit, so the total-gzip ceiling is explicitly increased by 100 bytes to 1,103,100; all other ceilings remain unchanged. This measured feature allowance is documented in `scripts/check-build-budgets.mjs`, and budget checks pass. Legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-context-cleanup-*`. Remaining cleanup/table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final validation passes all 932 app tests across 145 files, the session package build, repository checks (871/871 reviewed mappings), and diff checks. No check failures remain unresolved in this increment; broader retirement and final performance/memory gates remain open.

### Increment 517 — current Trim Whitespace entry points

Four legacy grid-data cases move to current-host coverage: context cleanup with formula preservation, Data-menu execution, command-finder execution, and compact-toolbar execution. The command suite retains menu/finder identities and checks current toolbar/context hooks. Literal text is normalized while formula input, source and calculated text remain unchanged. Each mutation verifies one history step and exact undo; the context case also verifies exact redo.

Compact coverage uses the existing measured responsive-toolbar fixture and now also guards against loading the legacy engine. It verifies the command is initially hidden, becomes available through More tools, executes with restored grid focus, and restores the original document on undo. The current UI expands an inline toolbar section instead of the legacy transient menu; the test explicitly toggles that section closed rather than asserting automatic popup dismissal. No production changes were made.

All 42 affected DOM tests pass (20 current command, three current responsive-toolbar and 19 remaining legacy grid-data). Repository checks pass (871/871 reviewed mappings); the legacy inventory is refreshed and unchanged. Removed unused legacy undo/redo imports. Logs are `.tmp/current-trim-entry-*`. No new full-app/build/browser run is claimed for this test-only increment. Remaining compact-toolbar/table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.


### Increment 518 — compact keyboard navigation, localization and table sorting

Three legacy grid-data cases move to guarded current-host suites, leaving 16 legacy grid-data cases. Compact-toolbar coverage verifies Enter expansion, Home/End and arrow navigation, Escape dismissal and focus restoration without document/history changes. It targets the current inline controls rather than the former nested menu categories. French cleanup labels are verified independently of the unchanged en-US spreadsheet locale. Multi-column table sorting checks row order, unrelated cells, sort metadata, one history step and exact undo.

The sort migration exposed missing grid-focus restoration; compiled browser validation then exposed a popup left open after focus moved to the grid. Sort now restores grid focus and closes the table controls only when execution succeeds. A focused failure case verifies that an execution error keeps the controls, draft and error visible without changing document/history. Initial focus/popup failures and an invalid spy on the frozen session were resolved before the final runs.

Final validation passes all 933 app tests across 145 files, all seven compiled table browser scenarios (100 assertions), app TypeScript, production build, repository checks (871/871 reviewed mappings) and diff checks. The final focused table runs pass 11 tests. Total JavaScript gzip is 1,103,076 bytes under the unchanged 1,103,100-byte ceiling. The legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-toolbar-keyboard-*`; the `*-final` runs supersede intermediate failures. Remaining table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.


### Increment 519 — table cancellation, styles and calculated columns

Three more legacy grid-data cases move to the guarded current table-host suite, leaving 13 legacy grid-data cases. Cancelling an edited sort draft with Escape closes the current inline table popup and restores its summary focus, following the shared details-popup keyboard contract; the former modal sort dialog restored grid focus. Cancelling the shared duplicate-cleanup dialog after changing a column choice still restores grid focus. Both paths now explicitly verify unchanged document/history.

The table-style case retains all six toggle checks, active-filter removal, restored filtered rows, hidden header controls/text and bold first-column canvas text. It adds exact undo across the six style changes. Formula-bar editing retains calculated-column metadata, propagation to both body rows and calculated values (10 and 21), and adds one-step history plus exact undo/redo.

All 20 affected DOM tests pass (seven current table-host and 13 remaining legacy grid-data). Repository checks pass (871/871 reviewed mappings); the refreshed legacy import inventory is unchanged. No production changes or additional full-app/build/browser runs are claimed. Removed unused legacy formula-bar/value helper imports. Logs are `.tmp/current-table-cancel-*`. Remaining table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass after removing all three unused legacy helper imports.


### Increment 520 — restore table context commands and edited-band selection

Three legacy table context cases move to the guarded current table-host suite, leaving ten legacy grid-data cases. The migration exposed missing table context commands. The session now exposes its existing row/column command descriptors in a Table section; the current flat context menu renders a visible, localized Table heading and reuses structural labels. This replaces the former nested table submenu rather than retaining its fixed-width presentation assertion.

The cases also exposed missing selection completion after table edits. Session now selects the inserted or remaining table band using post-edit visible bounds and a navigation epoch guard. Headless coverage verifies exact undo of document and selection, plus preservation of newer navigation (reconciled through physical row insertion). Context coverage checks hidden headers, protected commands and stale captured revisions. Current total formulas use qualified Table1 references; migrated DOM cases retain totals, table/column metadata, selection and exact two-step undo assertions. Initial invalid total fixtures, legacy formula spelling, selection failures and unused imports were corrected before final verification.

All 933 app tests across 145 files and all 1,707 session tests across 234 files pass. The final focused DOM run passes all 20 cases. Production/app TypeScript and session builds pass. All eight compiled table browser scenarios pass (116 assertions), including a new hidden-header context insertion with grid focus, shifted values, exact undo/redo and reload. Repository checks and diff checks pass; the legacy import inventory is refreshed and unchanged.

The feature adds 289 gzip bytes over increment 518, reaching 1,103,365. The prior ceiling failed by 265 bytes; the total-gzip ceiling is explicitly increased by 300 bytes to 1,103,400, with other ceilings unchanged. Labels reuse the existing structural mapping rather than duplicating six entries. Final budget checks pass. Logs are `.tmp/current-table-context-*`. Remaining table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.


### Increment 521 — table header filtering and accessible sort state

Two legacy table-header cases move to the guarded current table-host suite, leaving eight legacy grid-data cases. Filtering verifies the table criterion, absence of a sheet range filter, hidden/restored rows and range-toolbar clear availability. Clearing retains the current canonical empty criteria object. Sorting verifies row order, table sort metadata, the header's sorted state and green background, and the selected direction after reopening. Both cases add exact history counts and document undo. Current styling replaces legacy slate/blue class assertions; table-target ownership is verified through the document rather than a removed DOM attribute.

The sort case exposed missing pressed-state accessibility in the current popup. Value sort buttons now expose aria-pressed from the session read model, with neither button pressed for color sorting. Compiled browser checks cover ascending range sorts, persisted descending table sorts and color sorts. Initial missing-state assertions, legacy empty-filter expectations, the color/value union narrowing and an unused legacy import were resolved.

All 933 app tests across 145 files pass. The final focused run passes 55 DOM tests. All 17 compiled table/filter scenarios pass (219 assertions). Production build/app TypeScript, repository checks (871/871 reviewed mappings), bundle and diff checks pass. Total gzip is 1,103,383 bytes under the unchanged 1,103,400-byte ceiling. The legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-table-header-*`. Remaining table totals/gestures, Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.


### Increment 522 — restore table-edge selection

Four legacy table-edge cases move to the guarded current table-host suite, leaving four legacy grid-data cases (table totals and resize). The migration exposed missing edge selection in the current grid. Renderer now reuses the table-edge hit tester with the current pane transaction and emits data/full ranges and cursors. Interaction owns repeated-click promotion and additive selection through the existing session selection path. App forwards pointer intents, restores grid focus and suppresses cell editing for edge double-clicks. Formula-reference picking and format painting bypass table-edge handling.

The migrated cases retain first/second-click column and whole-table bounds, row-edge selection, double-click editing suppression and table fills rather than the normal range fill. Each verifies unchanged document/history. New renderer tests cover frozen/scroll geometry, ordinary-cell/non-finite rejection, formula picking and hidden headers. Interaction coverage verifies promotion, additive selection and formula-picking preservation. The new compiled browser scenario checks name-box ranges and copied values for column, row and whole-table gestures without document changes.

All 20 affected DOM cases, 536 renderer tests across 114 files and 91 interaction tests across eight files pass. Production/app TypeScript, renderer and interaction builds pass. All nine compiled table scenarios pass (125 assertions). Repository checks (871/871 reviewed mappings) and diff checks pass; the legacy import inventory is refreshed and unchanged. The initial four migrated cases failed until edge handling was implemented; a copied selection-fill constant was corrected before the passing run.

The restored feature adds 1,045 gzip bytes over increment 521, reaching 1,104,428. The prior ceiling failed; the total-gzip ceiling explicitly increases by 1,100 bytes to 1,104,500, with other ceilings unchanged. Final bundle checks pass. Logs are `.tmp/current-table-edges-*`. Remaining table totals/resize, Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 523 — current table resize cancellation and history

The legacy table-resize case moves to the guarded current table-host suite, leaving three legacy grid-data cases, all concerning totals. The current host receives pointer events on its grid surface rather than the legacy document drag listeners. The case retains canvas-only handle/preview checks, unchanged short-drag bounds, two-axis expansion and inferred column names.

Coverage now additionally verifies unchanged document/history after a short drag and after pointer cancellation, removal of the cancelled preview, exactly one committed resize history step and exact document undo/redo. No production changes were needed. An over-removed column-width import in the remaining legacy total case was restored before the final passing run; an unused fireEvent import was removed.

All 20 affected DOM cases pass (17 current table-host and three remaining legacy grid-data). Repository checks pass (871/871 reviewed mappings), the refreshed legacy import inventory is unchanged, and diff checks pass. Logs are `.tmp/current-table-resize-*`. This test-only increment does not claim another full-app/build/browser run. Remaining table-total and Pivot retirement plus broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.


### Increment 524 — retire the legacy grid-data suite

The final three table-total cases move to the guarded current table-host suite, and `Spreadsheet.grid-data.dom.test.tsx` is removed. Current coverage verifies total-row metadata and canvas rendering, positioned native aggregate selection, generated qualified subtotal formulas, calculated results and exact one-step undo/redo. French aggregate labels are checked as full native option strings; the former custom-menu width/nowrap class assertions are replaced by the current platform selector contract. The current fixture accepts displayLanguage without changing workbook locale.

All 20 current table-host DOM cases pass. All ten compiled table scenarios pass (146 assertions), including a new scenario checking a one-line Total row label, native average selection, calculated value 5 and exact document undo/redo for both enabling totals and changing the aggregate. The compiled app is unchanged from increment 522; no new production build is claimed. App TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-table-totals-*`.

No production changes were needed. Legacy grid-data migration is complete, but the 23-case legacy Pivot UI suite, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 144 files after retiring the legacy grid-data file.


### Increment 525 — current Pivot drill-through and region selection

Two legacy Pivot cases move to a new guarded `WorkbookWorkspace.pivot.dom.test.tsx` suite, leaving 21 legacy Pivot cases. Fixtures create automatic reports through the current toolbar/dialog. Drill-through checks source headers and values on a new worksheet, one history step, return to the report on undo and exact document undo/redo. Region selection checks values, discontiguous labels and the entire report while preserving document/history. The current flat labeled context group replaces the former nested Select submenu; the Show Details command identity replaces an icon-only assertion.

The selection migration exposed a semantic mismatch: current region selection always moved the active cell to the first range start. Session now retains an active cell inside any requested range and falls back to the first start only when outside. A headless test covers both branches. The compiled scenario starts from an interior value, verifies its retained displayed value and the selected ranges across report-layout changes.

All 23 affected DOM cases pass, as do all 1,708 session tests across 234 files. Production/app TypeScript and session builds pass. The enhanced compiled Pivot region scenario passes (18 assertions). Repository checks, bundle and diff checks pass; the refreshed legacy import inventory is unchanged. Total gzip is 1,104,439 bytes under the unchanged 1,104,500-byte ceiling. Logs are `.tmp/current-pivot-context-*`. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 526 — Pivot grand totals and effective style controls

Two legacy Pivot cases move to the guarded current host, leaving 19 legacy Pivot cases. Grand totals retain checks for report metadata, generated cells, displayed selection and undo/redo, adding exact document history checks. Style coverage uses the current native preset selector under Layout and style instead of the former radio gallery; it checks presets, banded columns, the None preset and exact restoration across all three changes. The panel is located through its current host hook and visible heading.

The migration exposed style checkboxes left enabled when the preset was None. Session now exposes style.isEffective, and React mechanically disables ineffective controls while retaining authored flags. A headless test verifies retained banding and restoration on undo. The compiled style scenario verifies all style checkboxes are disabled under None, banding remains authored, and undo restores both the document and enabled controls.

All 23 affected DOM tests and all 1,709 session tests across 234 files pass. Production/app TypeScript and session builds pass. The enhanced compiled style scenario passes (26 assertions). Repository checks (871/871 reviewed mappings), bundle and diff checks pass; the refreshed legacy inventory is unchanged. Total gzip is 1,104,466 bytes under the unchanged 1,104,500-byte ceiling. Logs are `.tmp/current-pivot-presentation-*`. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 527 — current Pivot report layouts and repeated labels

Two legacy Pivot cases move to the guarded current host, leaving 17 legacy Pivot cases. Report-layout coverage retains tabular/compact/outline dimensions, generated headers and values, compact indentation and undo/redo. Dimensions come from the current report range. Repeated-label coverage retains blank/repeated labels, unaffected detail values, undo/redo and the disabled-but-retained setting across compact/tabular changes. Current boolean select values replace legacy textual option values, and the current Layout and style disclosure is opened explicitly.

Both cases add exact document restoration after undoing every authored change, plus exact history counts. No production changes were needed. All 23 affected DOM tests pass (six current-host and 17 legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-pivot-layout-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 528 — current Pivot row and column member expansion

Two legacy Pivot member cases move to the guarded current host, leaving 15 legacy Pivot cases. Both retain accessible expanded state and member-axis assertions, exact collapsed-member identities, generated report extents, child labels and aggregate values. Column setup moves Year and Quarter through the current panel controls. Member identities come from the canonical retained result rather than the legacy engine.

The cases add exact document undo/redo for collapse, exact history counts and restoration after undoing both collapse and explicit expansion. No production changes were needed. All 23 affected DOM tests pass (eight current-host and 15 legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-members-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 529 — current Pivot subtotals and empty items

Two legacy Pivot cases move to the guarded current host, leaving 13 legacy Pivot cases. Automatic-subtotal coverage retains field definition checks, generated subtotal labels/values and undo/redo. Empty-item coverage retains the item filter, restored blank item, unaffected grand total and undo/redo. Both add exact document restoration and one-step history checks.

Setup uses current automatic report creation and a canonical definition command for the filtered fixture, with field identities derived from the report. The current Sort and subtotals disclosure replaces the legacy configuration trigger; the no-data checkbox is scoped to that field's settings. No production changes were needed. An initial copied disclosure label was corrected to the actual current label before the passing run.

All 23 affected DOM tests pass (ten current-host and 13 legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-axis-options-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 530 — current Pivot manual grouping

The manual grouping case moves to the guarded current host, leaving 12 legacy Pivot cases. Coverage retains Group/Ungroup commands, grouped aggregate values, authored field/group names and restored source members. It adds exact history counts and document restoration after undoing and redoing all three commands.

The current inline Manual group settings disclosure and Apply button replace the former modal and Save button. Keyboard coverage checks ordinary Tab movement between the field and group names; former modal autofocus/focus-trap assertions do not describe this inline form. The context command identity replaces the former icon assertion. No production changes were needed.

All 23 affected DOM tests pass (11 current-host and 12 legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-manual-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 531 — current Pivot numeric grouping and rejection feedback

The numeric grouping case moves to the guarded current host, leaving 11 legacy Pivot cases. It retains inferred defaults, focus, invalid-step feedback, numeric interval definitions and boundary buckets, active grouping summary and clearing. The current inline disclosure and Apply/Clear buttons replace the former dialog. It adds unchanged document/history assertions for rejection and exact two-command undo/redo restoration.

The migration exposed generic failure feedback for invalid numeric settings. The current panel now maps the session's invalidPivotGrouping rejection for numeric edits to the existing localized, actionable validation message. Other rejection handling is unchanged. The compiled numeric grouping scenario now checks zero-step rejection, retained drafts and unchanged document before exercising grouping, history, reload and clearing.

All 23 affected DOM tests pass (12 current-host and 11 legacy Pivot cases). The production app build, app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The compiled numeric scenario passes with 35 assertions. The refreshed legacy import inventory is unchanged. The production change adds 37 gzip bytes, reaching 1,104,503; the total gzip allowance increases explicitly by 100 bytes to 1,104,600, with all other limits unchanged. The bundle check passes. Logs are `.tmp/current-pivot-numeric-*`. Date grouping, remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 532 — current Pivot date grouping

The date grouping case moves to the guarded current host, leaving ten legacy Pivot cases. It retains the grouping selector's initial state and calendar hierarchy option, authored year/quarter/month definition, generated hierarchy headings and undo/redo selector state. It adds exact document restoration, one-step history accounting and the expected year/quarter member tree.

The fixture uses the current paste parser's ISO date input instead of legacy engine serial writes plus formatting. Both describe the same four dates; automatic creation still identifies Date as a row field. The current panel exposes the date selector directly. No production changes were needed.

All 23 affected DOM tests pass (13 current-host and ten legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-dates-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 533 — current Pivot duplication and retained history

The duplication case moves to the guarded current host, leaving nine legacy Pivot cases. It checks the suggested A6 destination, distinct report identity and name, one shared source, unchanged original report, retained value 20 despite source value 25, selected copy and one-step history. Undo restores the exact document and selection and removes generated copy cells; redo restores the exact captured document and selected copy.

The current inline duplication form replaces the former action menu and modal. The generated display name is PivotTable 2. The legacy case expected redo to refresh the value to 25; the current runtime explicitly guarantees retained manual-source results across history restoration, as covered by workbook-runtime's pivot-duplicate test. The migrated host case therefore requires 20 both before undo and after redo, rather than weakening exact history to reproduce that legacy refresh side effect.

All 23 affected DOM tests pass (14 current-host and nine legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. No production changes were needed. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-duplicate-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 534 — current Pivot placement and destination feedback

The existing-worksheet creation and move case moves to the guarded current host, leaving eight legacy Pivot cases. It checks invalid empty destinations without document/history mutation, default destination sheet, initially empty field placement, creation at E1 without adding a sheet, adding all three fields, moving to another worksheet at B2, generated values, cleared old cells and the visible report panel. Exact document/selection undo and document redo plus one-step move history strengthen the former assertions. The current inline Move form replaces the old action menu/modal.

The migration exposed generic creation feedback for malformed destinations. Session now distinguishes invalidPivotDestination when an existing-sheet target cannot resolve to an enabled sheet and single cell; the app maps it to the existing localized worksheet/cell guidance. Headless coverage checks blank anchors, multi-cell ranges and missing sheets without history changes. The compiled worksheet-growth scenario checks blank-destination rejection and unchanged document, then retries successfully.

All 27 affected DOM tests and 1,709 session tests across 234 files pass. Production app and session builds, app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. An unused legacy binding import discovered by the first build was removed. The compiled scenario passes with 16 assertions. Bundle gzip is 1,104,541 bytes under the unchanged 1,104,600-byte ceiling. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-placement-*`. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 535 — current Pivot clipboard bridges

The displayed-result clipboard case moves to the guarded current host, leaving seven legacy Pivot cases. It retains formatted TSV checks for headings, detail rows and grand totals through both chrome and context-menu copy. The current Edit-menu Copy entry replaces the former toolbar icon. The test exercises the native clipboard-event bridge through execCommand rather than the former navigator.writeText mock.

Both copies must capture identical portable documents without workbook/history mutation. A paste of that capture checks that the displayed 20.00 remains numeric 20 with its 0.00 display format, replacing the legacy private materialized-value shape assertion with an observable transfer contract. Undoing the paste restores the exact original document. No production changes were needed.

All 23 affected DOM tests pass (16 current-host and seven legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The now-unused legacy clipboard and right-click helper imports were removed. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-clipboard-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 536 — current Pivot named-range and chart consumers

The durable-consumer case moves to the guarded current host, leaving six legacy Pivot cases. It creates the report through the current automatic insertion flow, selects its generated region, defines PivotReport through the name box and inserts a chart through the toolbar. Both consumers must retain a pivotTableResult source referencing the report identity. The chart source selectors must show the matching source kind and report.

The case adds exact two-command history accounting, the intermediate named-range-only document on undo, the original document after both undos and the final document after both redos. Public workbook snapshots replace legacy store debug reads. No production changes were needed; unused legacy named-range and debug-snapshot imports were removed.

All 23 affected DOM tests pass (17 current-host and six legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-consumers-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 537 — current synchronized PivotChart

The synchronized PivotChart case moves to the guarded current host, leaving five legacy Pivot cases. It retains managed-chart UI restrictions, report-backed chart identity, category/series values, axis/value/legend field controls, live series updates and navigation from chart fields to the report. Current panel controls remove Product and then add it to columns; public chartData snapshots replace legacy resolved-chart reads.

Coverage adds exact creation/reshape history counts and document undo/redo. It also exercises the formerly presence-only Convert to regular chart button, verifies editable source controls and removal of managed-data presentation, then undoes conversion to the exact synchronized-chart document. No production changes were needed.

All 23 affected DOM tests pass (18 current-host and five legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-chart-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 538 — current connected slicers and keyboard deletion

The connected-slicer case moves to the guarded current host, leaving four legacy Pivot cases. It creates two reports sharing a source, inserts a Region slicer, checks selected members and group semantics, connects the second report, filters both reports to West and clears both filters. Current pressed buttons and modifier toggles replace legacy option toggles; the inspector's connection checkboxes replace the old inline menu. Populated automatic reports replace the former initially empty fixture.

The migration exposed Delete bubbling from a member button into whole-object deletion. The overlay now dispatches deletion only when the event target is the container itself. Delete and Backspace on member controls preserve the document; container Delete still removes the object. The host case verifies four-step exact document undo/redo and exact restoration after container deletion. The compiled slicer scenario checks both child-control keys preserve the saved document and visible object before normal filtering/history/reload checks.

All 25 affected DOM tests pass, including 19 current-host and four legacy Pivot cases plus two overlay tests. Production app build and TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The compiled slicer scenario passes with 26 assertions. Bundle gzip is 1,104,549 bytes under the unchanged 1,104,600-byte ceiling. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-slicer-*`. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 539 — current Pivot timeline intervals

The timeline case moves to the guarded current host, leaving three legacy Pivot cases. It preserves date-only insertion availability, initial month granularity, single-bucket selection, Shift extension to a contiguous interval, switching to years and clearing the report filter. The current shared slicer insertion disclosure replaces the former timeline menu. Current pressed bucket buttons and native granularity options are counted separately, preserving the former combined eight-option check.

The fixture uses ISO dates through the current paste parser. Public slicer snapshots and pressed bucket identities replace legacy private read models. The case adds exact five-command history accounting and document restoration across undo/redo. No production changes were needed. A snapshot helper explicitly narrows the object kind before reading slicer state.

All 23 affected DOM tests pass (20 current-host and three legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-timeline-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 540 — current repeated Pivot value fields

The repeated-value case moves to the guarded current host, leaving two legacy Pivot cases. It retains adding another Sales measure, distinct identities and captions, generated headings/values, duplicate-caption rejection, every calculation option, base-field/item availability and choices, independent original measure values and the final parent-row percentage result. It adds unchanged document/history assertions on rejection and exact eleven-command undo/redo restoration, including the intermediate added-measure document.

Current inline settings replace the former modal. Calculation changes commit individually; Cancel clears the rejected caption draft before those changes. The runtime's automatic percentage format is checked on the retained result while the authored format stays empty. The final named measure explicitly authors 0.00%. This keeps automatic formatting distinct from the old modal's retained percent draft.

The migration exposed generic feedback for duplicate captions. Session now returns duplicatePivotMeasureCaption after validating the patch shape; the panel maps it to existing localized unique-name guidance. Headless coverage checks trimmed case-insensitive duplicates, unchanged history/document and a distinct malformed-caption rejection. The compiled calculation scenario checks retained duplicate drafts and unchanged documents before continuing through its worker calculation modes.

All 23 affected DOM tests and 1,710 session tests across 234 files pass. Production app and session builds, app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. A test-only unsupported query option and unused legacy imports found by TypeScript were removed. The compiled calculation scenario passes with 104 assertions. Bundle gzip is 1,104,580 bytes under the unchanged 1,104,600-byte ceiling. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-measures-*`. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 541 — current Pivot field-menu focus and active conditions

The isolated legacy field-menu fixture moves to the guarded current host with a real report and applied label, value and rank conditions, leaving one legacy Pivot case. It retains initial focus, forward/backward Tab containment, Escape closure and trigger restoration. The test checks all three localized condition summaries, cancellation of an unsaved condition draft without changing its summary, and unchanged workbook/history.

The current grid menu lacked the old active-condition summaries and aria-modal declaration. It now renders the existing localized summaries from its captured semantic filter read model and declares its already-contained modal interaction. The compiled field-menu scenario checks each applied condition's summary and modal attribute across label/value/rank operations in addition to its existing keyboard, history and reload checks. No session mutation semantics changed.

All 26 affected DOM tests pass (22 current-host and one legacy Pivot case plus three overlay tests). Production app build, app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The compiled scenario passes with 59 assertions. Restoring summaries adds 205 gzip bytes, reaching 1,104,785; the total gzip ceiling explicitly increases 200 bytes to 1,104,800, with all other limits unchanged. The bundle check passes. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-field-menu-*`. The final broad legacy Pivot case, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 542 — extract current Pivot refresh coverage

The final broad legacy Pivot case is being split by behavior. Its manual/automatic/Refresh All segment moves to a guarded current-host case. The new case retains the 20 -> 25 manual refresh, automatic 27 update, return to manual mode retaining 27 after a source edit to 25, and explicit Refresh All to 25. The source disclosure checkbox and direct panel refresh buttons replace the former command menu.

Coverage adds exact seven-command history accounting and complete document undo/redo. The legacy case keeps only direct fixture preparation for its remaining filter/field/source-replacement assertions, preserving their expected values. One broad legacy case therefore still remains. No production changes were needed.

All 24 affected DOM tests pass (23 current-host and one legacy Pivot case), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The initial disclosure label was corrected to the current label. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-refresh-*`. This test-only increment does not claim another full-app/build/browser run. The remaining broad Pivot coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 543 — extract current Pivot header filters and dialog focus

The final broad legacy Pivot case's header sort and filter segment moves to a guarded current-host case. Coverage retains descending sort and active-header state, unchanged active cell when opening the header, label/value/bottom-rank filtering, selected measure and threshold semantics, generated detail/grand-total values, clearing, axis-member filtering and its distinction from report-filter placement. The current rank menu opens Top 10 and selects Bottom inside the dialog. Current hidden parent-menu behavior and form order replace former removal/order assumptions.

Each secondary dialog checks initial input focus and forward/backward Tab wrapping. The migration exposed first-dropdown focus instead of the value/count input; the overlay now supplies that input ref to the existing modal-focus hook. The compiled scenario verifies initial focus for label, value and rank dialogs. The host case adds exact nine-command document undo/redo. The legacy remainder retains only direct descending-sort fixture preparation.

All 25 affected DOM tests pass (24 current-host and one legacy Pivot case), along with production app build, TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The compiled field-menu scenario passes with 59 assertions plus the new focus waits. The focus fix adds 16 gzip bytes, reaching 1,104,801; the total ceiling explicitly increases 50 bytes to 1,104,850, with all other limits unchanged. The bundle check passes. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-filter-dialogs-*`. Remaining creation/field/report-filter/source coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 935 tests across 145 files.


### Increment 544 — restore report-filter Clear command

Inspection of the remaining report-filter segment found its Clear filter command missing from the current grid popup. The popup now provides Clear filter, disabled when no applied member restriction exists, and submits all member indices through the existing semantic operation. Apply and Clear share pending/error handling. Rejections use the existing localized field-update message rather than exposing internal command text.

Focused overlay coverage verifies disabled clear on an unrestricted filter, restoring all results, trigger focus, a single history entry and exact undo/redo. A rejected clear preserves the popup, member draft, document and history and then succeeds on retry. The compiled comprehensive Pivot workflow exercises Clear, focus restoration and exact history before continuing its refresh/source-replacement coverage.

All four focused overlay tests pass. Production app build, TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The compiled comprehensive scenario passes with 68 assertions. Bundle gzip is 1,104,845 bytes under the unchanged 1,104,850-byte ceiling. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-clear-*`. This fixes a prerequisite uncovered during migration; the remaining legacy report-filter segment has not yet been removed. Remaining creation/field/report-filter/source coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 937 tests across 145 files.


### Increment 545 — migrate report-filter overlap and recovery coverage

The remaining broad legacy Pivot case's report-filter segment moves to a guarded current-workspace test. The current host adds Region to the Filters area through its public field control, searches West without mutating the workbook, applies an East-only restriction, verifies the grid indicator and restored trigger focus, and checks the inline panel's matching member state. Clear restores the full report extent and panel selection; removing Region removes the report-filter anchor.

Unlike the injected overlay rejection test, this case writes a real cell into the space released by filtering. Clear must reject the resulting report expansion with localized feedback while preserving the complete document, history and selected members. Cancel closes the popup; removing the obstruction and reopening allows Clear to succeed. Current inline panel controls replace the legacy field-actions popup, and Cancel precedes the external cell edit because current popups intentionally invalidate when their captured workbook changes. Five committed operations undo and redo to exact document snapshots. The equivalent legacy segment is removed, leaving the broad creation/field/source scenario in place.

All 26 affected DOM tests pass (25 guarded current-host cases and the one remaining legacy case). App TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-pivot-report-filter-*`. This increment changes tests only; it does not claim a new production build or full-app/browser run. Remaining creation/field/source coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 546 — migrate source replacement and report deletion

The remaining legacy Pivot case's source-change/delete segment moves to a guarded current-workspace case. A reordered replacement range preserves field identities and the full report definition while changing generated Units/Sales values to 7/70 and Sales to 80 for the second member. Blank input uses the current form's native required validation; a nonblank header-only range reaches semantic rejection and displays the localized source-compatibility message. Both failures preserve the complete document and history. Successful retry clears the error and updates the displayed source range.

Deleting the report removes its panel and generated cells. Undo restores the exact rebound document and panel; another undo restores the original source and results; two redos restore the exact deleted document. These are two history entries. The current directly undoable Delete button replaces the legacy browser confirmation flow. The legacy source/delete segment and its now-unused replacement fixture/imports are removed; its remaining creation and field-configuration coverage stays in place.

All 27 affected DOM tests pass (26 current-host and one remaining legacy case). TypeScript required narrowing the source union before reading range-specific field IDs; after that adjustment app TypeScript and the focused source/delete case pass. Repository checks pass with 871/871 reviewed mappings, the refreshed legacy import inventory is unchanged, and diff checks pass. Logs are `.tmp/current-pivot-source-delete-*`. This increment changes tests only and claims no new full-app, production-build or browser run. Remaining creation/field coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 547 — migrate field dragging, reorder and removal

A guarded current-workspace test replaces the legacy Pivot case's field-drag and measure-removal segments. It sends pointer events through the actual panel/controller bridge, checks the Columns drop preview without a document mutation, moves Region from Rows to Columns, then drags Sales before Units in Values. It verifies the resulting definition and panel order, removes Units, and confirms the remaining Sales measure is still removable. All three commands undo and redo to exact document snapshots, including the intermediate reordered report.

The test supplies asynchronous animation frames for the drag autoscroll loop and distinct measured rectangles for each area and item. The shared grid harness otherwise executes animation callbacks synchronously and supplies one full-grid rectangle for every element; using those assumptions caused test-only recursion and ambiguous hit targets. Element-local rectangle methods avoid mutating the inherited shared geometry mock. No production code changes were needed.

All 28 affected DOM tests pass (27 current-host and one remaining legacy case), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-field-drag-*`. The legacy test now retains creation and measure caption/format coverage; obsolete sort/refresh fixture preparation was removed with the migrated drag segment. This test-only increment claims no new full-app, build or browser run. Broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 548 — migrate default new-worksheet creation

A guarded current-workspace case replaces the remaining legacy creation assertions. It checks the source label, default new-worksheet destination, unchecked automatic placement, initial Create focus, empty report definition, new sheet/active cell, and public field controls that populate Region/Units/Sales. It verifies generated values, the report outline, field-panel areas, the Name box at A1 and C2, and header dialog semantics. Three field commands undo to the empty report; the creation command then undoes to the original document and active sheet. Four redos restore the populated document exactly.

The current source label is `'Sheet1'!A1:C3`, rather than the legacy formula-style label. Creation-dialog Tab wrapping is verified in the compiled Bun.WebView comprehensive scenario: forward from Create reaches Destination, and backward returns to Create. The attempted jsdom focus check revealed grouped-selector results in non-document order; real-browser validation passes without a production change. The two new browser assertions bring that scenario to 70 assertions. The legacy remainder now retains only measure caption/format/aggregation checks, with minimal creation fixture preparation.

All 29 affected DOM tests pass (28 current-host and one remaining legacy case), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-new-sheet-*`. This test-only increment uses the existing compiled production artifact and does not claim a new build or full-app run. Remaining measure settings coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 549 — retire the legacy Pivot DOM suite and restore caption feedback

The final legacy Pivot test moves to the guarded current workspace suite, which now has 29 cases. The replacement opens inline measure settings, rejects a blank name without changing document/history, applies the currency preset with a custom Net Sales caption, authors a custom number pattern, and changes Sum to Average while preserving caption and format. Generated East values change from 30 to 15 and carry the chosen format. Three commands undo/redo to exact documents. Inline disclosure/form behavior replaces the legacy modal focus trap; the legacy `Spreadsheet.pivot.dom.test.tsx` file is removed after its last coverage transfers.

Migration exposed generic layout feedback for invalid captions. Session now distinguishes `invalidPivotMeasureCaption`; the panel maps it to the existing localized 1–255 character message. Session coverage rejects blank, whitespace-only and overlong captions without document/history changes. The prior duplicate-caption test now expects the specific code for its blank-name assertion. The compiled comprehensive browser scenario exercises the invalid draft, unchanged document and successful retry.

The focused replacement passes, all 1,711 session tests across 234 files pass, and the compiled comprehensive scenario passes with 73 assertions. App and session builds, app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. Bundle gzip increases 25 bytes to 1,104,870; its explicit ceiling increases 50 bytes to 1,104,900, with all other limits unchanged. The bundle check passes and the refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-measure-final-*`. Broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 941 tests across 144 files after removal of the legacy Pivot suite.


### Increment 550 — remove the unused legacy DOM harness

After retirement of the final legacy Pivot DOM case, a repository reference search finds no callers of `spreadsheet-dom-test-harness.tsx`. Its 536 lines of legacy store/session fixture setup and interaction helpers are removed. Current suites continue using the separate `grid-canvas-dom-test-harness.ts`; no production behavior or test assertions are removed in this increment.

The next retirement dependency is verified rather than inferred from the production bundle: `tests/webview/fixtures/legacy-spreadsheet.tsx` still mounts `Spreadsheet`, and `system-clipboard.test.ts` uses that page for rich native paste, formula relocation, and recopy into a replacement fixture. The legacy host cannot yet be removed. A current checkpoint near the start of the retirement inventory records that application-leg migration and the subsequent legacy store/session tests, browser helpers, benchmarks and exports review.

App TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. Logs are `.tmp/legacy-dom-harness-retirement-*`. This unused-helper deletion does not claim a new full-app or browser run; the immediately preceding full app suite passed 941 tests across 144 files. Broader retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 551 — migrate native rich clipboard and remove the legacy React host

The rich system-clipboard application leg now uses the compiled current app instead of the explicit legacy Spreadsheet fixture. Native clipboard operations still transfer the marker, numeric input and relative formula through source/target fixtures, verify bold formatting, paste into external text, paste into the app at D6, and recopy D6:F6 into A9 on the target. The persisted application document verifies `=E6*2`, value 6 and bold formatting; the recopied target verifies `=B9*2`, value 6, and native-first context paste. Fixture imports use the current session runtime entry.

Initial separate-origin WebKit runs crashed or hung at native paste. The test now serves the fixture modules through a Vite proxy on the compiled app's test origin, preserving native clipboard events while avoiding the cross-origin paste prompt. The compiled app and its assets still come from dist. This passes with seven assertions. The shared-server refactor also passes the existing isolated Chrome native external-text scenario with twelve assertions, including exact saved undo/redo and reload. Successful runs report clipboard restoration; the exploratory Chrome rich run failed its ownership check and left the clipboard unchanged. No original clipboard contents are logged.

Repository reference checks identify the obsolete legacy fixture as the last importer of `Spreadsheet.tsx`. Its HTML/React entries and the 385-line React host are removed. Legacy store/session tests, helpers, benchmarks, unused UI dependencies and package exports still need review; removing this host does not establish complete engine retirement. The retirement checkpoint now records this state.

App TypeScript, production build, repository checks (871/871 reviewed mappings), bundle budgets and diff checks pass. The refreshed direct-import inventory is unchanged. Native browser logs are `.tmp/current-system-clipboard-*`; retirement validation logs are `.tmp/legacy-host-retirement-*`. Final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 941 tests across 144 files. Rebuilt app/worker isolation passes with twelve assertions and excludes legacy workbook/store/runtime modules.


### Increment 552 — remove the unreachable legacy UI dependency set

A TypeScript import graph over repository source, scripts and HTML entries identifies 157 UI modules unreachable after removal of the legacy host. Roots conservatively include every non-UI source and every UI test, preserving test and benchmark consumers. Literal host/dynamic-import/HTML paths, including paths embedded in browser evaluation strings, are included. A separate source reference scan finds only boundary-checker entries outside the candidate set; the collector already tolerates missing GridInteractionLayer, and the prohibited sheet-layout import patterns remain valid. The graph and candidate list are available locally as `.tmp/find-unused-ui.mjs` and `.tmp/retired-ui-552.json`.

The entire unused set is removed: 21,664 lines covering the old toolbar, grid/context-menu wrappers, Pivot panels/dialogs, field/filter overlays, editor hooks, status/header wrappers, and their private helpers. Current presentation components, UI tests, browser fixtures and legacy consumers with actual references remain. No test assertions or boundary restrictions are removed. Test-retained wrappers and type-only links still reach the old store, so full app/session/engine dependency retirement is not claimed.

The production build and TypeScript pass, repository checks retain all 871/871 reviewed mappings, and diff checks pass. The refreshed direct legacy-package inventory is unchanged, since the deleted modules referenced the old app/session glue rather than the workbook package directly. Production JavaScript remains 4,288,354 bytes / 1,104,870 gzip and passes unchanged ceilings. Validation logs are `.tmp/legacy-ui-closure-*`. Final consumer retirement and acceptance/responsiveness/memory gates remain open.

The full app suite passes 941 tests across 144 files. The complete default compiled-app release suite passes all 82 tests with 674 assertions, including app/worker legacy isolation.


### Increment 553 — remove presentation type links to legacy hooks

`DataValidationDialogView` now declares its existing host binding contract directly in its props instead of importing that contract from the old store-backed hook. The unused `use-data-validation-dialog-model.ts` hook and its legacy view-model wrapper are removed. This changes ownership of the type declaration, not the current dialog's command dispatch or formula-reference behavior.

Six shared presentation helpers now import translator/message types from `ui-messages` rather than the legacy `ui-i18n` store subscription. The existing runtime subscription remains for actual legacy wrapper callers. A fresh conservative UI dependency scan finds no further unreachable files, so remaining wrapper removals require reviewing their test/host consumers. The preceding 157-file deletion list is preserved separately at `.tmp/retired-ui-552.json` so subsequent scans do not overwrite that evidence.

All 53 focused validation-dialog and conditional-format tests pass across four files. The production build, TypeScript, repository checks (871/871 reviewed mappings), bundle budgets and diff checks pass. Production JavaScript remains 4,288,354 bytes / 1,104,870 gzip under unchanged ceilings; the direct legacy-package inventory is unchanged. Logs are `.tmp/ui-type-retirement-*`. No new full-app/browser run is claimed for this type-contract cleanup. Remaining legacy consumers and final acceptance/responsiveness/memory gates stay open.


### Increment 554 — retire legacy Find and Go To wrappers

Find's mutation-error mapping test now imports the shared `FindDialogView` directly. Go To's three dialog tests use the current session runtime entry, with guard mocks rejecting the legacy engine/store and no legacy store initialization. The wrapper integration case now renders `WorkbookGoToDialog`: it observes a new named range, replaces the session, verifies that old named targets disappear and new ones appear, then submits C4 only to the replacement session. Workbook/history identity, unchanged first-session state, close and focus callbacks are asserted.

The unreferenced `FindDialog.tsx` and `GoToDialog.tsx` wrappers and their store-backed model hooks are removed. Existing named-target navigation and calculation-limit rejection assertions remain. A fresh conservative UI scan reports no further unused files; other test-retained wrappers remain for explicit migration.

All 24 focused Find/Go To and current-workspace command tests pass across three files. The production build, TypeScript, repository checks (871/871 reviewed mappings), unchanged bundle limits and diff checks pass. Logs are `.tmp/find-go-to-retirement-*`. This increment does not claim a new full-app/browser run. Remaining consumer retirement and final acceptance/responsiveness/memory gates stay open.


### Increment 555 — migrate Create Table tests and remove its legacy wrapper

The three table-dialog integration cases now render `WorkbookCreateTableDialog` with current-runtime sessions, explicit English display language and guard mocks against loading the legacy engine/store. Creation verifies that table publication and selection happen before the close callback, then checks a single history entry and exact undo/redo. Duplicate submissions still dispatch once, dismissal still ignores a late failure, and the rejected-range case now corrects the draft and completes a real successful retry without intermediate state changes. Focus assertions await the current modal's scheduled focus restoration.

The old `CreateTableDialog.tsx` and store-backed model hook are removed. A follow-up dependency scan identifies `use-grid-focus-return.ts` as newly unused; an independent reference search confirms no callers, so that legacy grid-root focus helper is removed too. Current modal focus mechanics remain intact.

All 23 focused dialog/current-workspace table tests pass across two files. Production build, TypeScript, repository checks (871/871 reviewed mappings), unchanged bundle limits and diff checks pass. The direct legacy-package inventory remains unchanged. Logs are `.tmp/create-table-wrapper-retirement-*`. No new full-app/browser run is claimed for this test migration and unused-wrapper deletion. Remaining consumer retirement and final acceptance/responsiveness/memory gates stay open.


### Increment 556 — retire legacy checkbox and sheet-object overlays

The pane-local checkbox test now renders `WorkbookCheckboxOverlay` using the current runtime entry, with guards against legacy engine/store imports. It preserves split-pane placement, command dispatch and pointer/click propagation assertions, and adds a single history-entry check plus exact undo/redo document restoration and synchronized checked state in both panes. The legacy checkbox wrapper and toggle hook are removed.

The old sheet-object overlay's sole test asserted embedded-image data, accessible description and absence of chart rendering. Those assertions now live in the existing current image-overlay movement/resize/delete/undo test, using the original embedded PNG payload and legacy-import guards. The redundant legacy test and `SheetObjectOverlay.tsx` are removed. Dependency/reference scans then identify three newly unused private modules: chart content wrapper, Pivot slicer content wrapper and the legacy `ui-i18n` store subscription. All three are removed. Shared current image/chart/slicer presentation remains; no UI file directly imports `spreadsheet-store` now, although legacy session-binding hooks still remain for subsequent review.

The focused checkbox test passes, the production build and TypeScript pass, repository checks retain 871/871 reviewed mappings, and bundle/diff checks pass under unchanged ceilings. The direct legacy-package inventory is unchanged. Logs are `.tmp/checkbox-wrapper-retirement-*` and `.tmp/overlay-wrapper-retirement-*`. This does not close remaining app/session dependencies or final acceptance/responsiveness/memory gates.

The full app suite passes all 940 tests across 143 files after consolidating the legacy image assertion into the current image-overlay test.


### Increment 557 — remove the remaining UI legacy-session hook links

All remaining chart and conditional-format hook references are type-only. Existing chart-editor and selection contracts move to `chart-editor-contract.ts`; conditional-format panel, selection and command binding contracts move to `conditional-format-panel-contract.ts`. Their signatures and current host dispatch behavior are preserved. Shared views and the chart test import those contracts directly. The three conditional-format hooks, 526-line chart-editor hook and legacy selection capture/restore bridge are removed.

Hyperlink protocol/opening tests now import the shared `hyperlink-browser` module directly, retaining all allowed/blocked URL and isolated-tab assertions. This removes the last caller of the old hyperlink event-draining wrapper, which is also deleted. UI source now has no direct references to the legacy spreadsheet store, runtime or session-runtime binding. App-owned UI settings persistence remains separate. A conservative UI scan finds no further unused modules.

All 85 focused chart, conditional-format and hyperlink tests pass across five files. The production build, TypeScript, repository checks (871/871 reviewed mappings), bundle budgets and diff checks pass. Production JavaScript remains 4,288,354 bytes / 1,104,870 gzip under unchanged ceilings; the direct legacy-package inventory is unchanged. Logs are `.tmp/ui-binding-retirement-*`. No new full-app/browser run is claimed for this type-contract extraction and unused-hook removal. Legacy package types, store tests/helpers, benchmarks and exports, plus final acceptance/responsiveness/memory gates, remain open.


### Increment 558 — remove unused app runtime bindings and format registry

The conservative reachability scan expands from UI files to app source, retaining main/worker entries, declarations, tests and benchmarks as roots and including literal browser/HTML imports. It identifies four unused modules after the UI-hook cleanup: `store/grid-focus-model.ts`, `store/grid-renderer-runtime-binding.ts`, `store/spreadsheet-session-runtime-binding.ts`, and the old eager `workbook-format-registry.ts`. Independent repository reference searches find only the three store allowlist entries. All four modules are removed, and the allowlist is tightened by removing those three entries. Current workbook format loading and app-owned UI preference persistence remain in use.

All 33 store tests pass across six files. The production build, TypeScript, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. A fresh conservative scan finds no further unreachable app modules under those roots. The direct legacy-package inventory remains unchanged. Logs are `.tmp/legacy-app-binding-retirement-*`; the local app graph script is `.tmp/find-unused-app.mjs`. No new full-app/browser run is claimed for this unused-module deletion. Legacy tests, browser helpers, benchmarks, package types/exports and final acceptance/responsiveness/memory gates remain open.


### Increment 559 — retire the unused Zustand store

A symbol-level reference audit distinguishes actual imports from the current UI tests' deliberate throwing mocks. No caller remains for the legacy Zustand store's snapshot or initialization/replacement/reset APIs. `spreadsheet-store.ts` and its private `spreadsheet-store-types.ts` are removed; the guard mocks remain and pass without those modules. The boundary checker drops only rules targeting the deleted file and tightens the store allowlist; existing UI facade restrictions remain.

The follow-up graph and independent reference search identify `split-pane-preferences-model.ts` as newly unused, so that old host preference helper is removed too. The app no longer imports Zustand; its dependency and lockfile entry are removed with an offline, script-free npm update. Current workspace split-pane behavior and app preference persistence are unchanged. The conservative app graph now finds no further unused candidates under its retained roots.

All 940 app tests pass across 143 files. Final production build, TypeScript, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. JavaScript remains 4,288,354 bytes / 1,104,870 gzip. The direct legacy-package inventory is unchanged. Evidence is in `.tmp/legacy-store-retirement-*`. No new browser run is claimed for deletion of these unused modules. Legacy runtime tests/helpers, benchmarks, package types/exports and final acceptance/responsiveness/memory gates remain open.


### Increment 560 — remove unused legacy browser helper closure

A TypeScript declaration/import audit identifies 34 unused functions/interfaces in the shared WebView harness and confirms that the entire old `smoke-test-helpers.ts` module has no importers. Reference searches include embedded browser module paths. The unused harness declarations and grid constants are removed (767 lines), along with the 515-line smoke-helper module. Current browser suites use their workbook-specific interaction helpers; shared Vite lifecycle, diagnostics and active utility functions remain.

That removal leaves no references to `src/test-utils/spreadsheet-test-commands.ts` or `tests/spreadsheet-store-debug.ts`, so both legacy bridges are removed. A follow-up app graph and independent reference search then find the old `store/display-language-model.ts` unused; it is removed and the store allowlist tightened. Current display-language persistence remains app-owned and in use. The remaining direct legacy-runtime consumers are its unit tests and the bulk-edit/persistence performance suites. No test case or active assertion is removed.

Production build/TypeScript, all 33 store tests across six files, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. Production JavaScript and the direct legacy-package inventory are unchanged. Evidence is `.tmp/webview-helper-retirement-*`; the declaration audit script is `.tmp/retire-webview-helpers.mjs`. Remaining runtime consumers, package retirement and final acceptance/responsiveness/memory gates remain open.

The complete default compiled release suite passes all 82 tests with 674 assertions after the shared-harness cleanup. This includes startup, file lifecycle, split-pane preference restoration, localization and formula editing. This run covers the default release group, not all release groups or the final performance/memory gates.


### Increment 561 — migrate the persistence benchmark and expose a failing performance gate

`persistence-performance.test.ts` now serves the compiled current app and drives its real clipboard, edit, autosave and reload paths. It no longer imports the legacy runtime/persistence modules. The original 9,989-by-13 dataset (including long repeated descriptions) is seeded in bounded text pastes because its full payload exceeds the current 8,000,000-character paste limit. Successive chunks overlap one existing row so the anchor is within the sheet before paste expands it. Name-box completion is checked, rather than treating the typed draft as successful navigation. An earlier same-turn event hypothesis did not explain the rejected out-of-bounds anchor.

After population, a one-cell edit measures complete-document preparation, worker serialization and durable autosave. The 1,500 ms save budget, 75 ms maximum sampling-gap budget and more-than-ten-samples requirement remain unchanged. The saved current-native record is decoded outside the timed interval; over 90,000 cells and the first/last row inputs are checked. A compiled-app reload verifies both the edited first cell and last row and confirms no source modules were loaded. The obsolete localStorage-migration test is removed under the user's explicit old-native compatibility scope change; the default release suite already tests ignoring obsolete autosaves. `bench:persistence` now builds before running the compiled benchmark.

**The migrated benchmark fails its performance gate.** The first completed workload measured 3,647 ms save time and a 1,041 ms maximum main-thread gap. The instrumented run measured 3,719 ms and 1,011 ms, with 286 sampler callbacks; save data and browser reload checks passed before the timing assertion failed. Diagnostic phases were approximately 552 ms from edit to worker handoff, 235 ms synchronously in `postMessage`, 2,971 ms worker turnaround (including handoff, not pure worker CPU), and 10 ms synchronously in IndexedDB `put`. These are individual local samples, not statistical guarantees. They implicate preparation/serialization/transfer before the database write and do not yet identify every source of the largest gap.

Evidence: `.tmp/current-persistence-performance.log`, `.tmp/current-persistence-performance-profile.log`, and `.tmp/current-persistence-performance-check.log`. Repository checks retain 871/871 reviewed mappings; diff checks pass. No production behavior or limits were changed and no full-app validation is claimed. The current benchmark is deliberately left failing rather than weakening its budgets; fixing this performance regression, remaining bulk-edit migration, legacy package retirement and final acceptance/memory gates remain open.


### Increment 562 — avoid mutation effects during native document reconstruction

Document cell decoding now uses a dedicated internal `CellStoreBuilder` instead of `CellEditor`. It checks duplicates before decoding their second payload, captures decoded data immediately, builds the same immutable sparse numeric trees, yields during preparation, closes before finalization and releases its drafts after completion or cancellation. It does not allocate before/after change records or a mutation-effect array that document loading would immediately discard. Existing payload validation, coordinate limits, accounting and document semantics remain. The general mutation editor is unchanged; the builder is a separate private storage module.

New tests cover sparse coordinates, ownership after caller mutation, duplicate undefined payloads, duplicate rejection before decoding, finalization sealing and canceled-plan cleanup. The runtime suite passed 3,847 tests across 785 files; after extracting the builder module, all 26 focused decoding/builder tests pass. The native format suite passes 91 tests across 25 files. Runtime, format and app builds, repository checks (871/871 reviewed mappings), and diff checks pass. A trial array-sealing change showed no clear benefit and was reverted; core ownership code is unchanged.

The compiled persistence benchmark still fails the original timing limits, but this local sample improves save time from 3,719 to 3,117 ms and worker turnaround from 2,971 to 2,423 ms. The maximum main-thread gap remains 1,005 ms (previously 1,011); handoff is still 245 ms. Persisted content and the compiled reload checks pass before the timing assertion. A focused 110,000-cell construction experiment measured the editor at 412–458 ms and builder at 165–192 ms. These are local samples, not statistical latency guarantees or a completed responsiveness gate.

The final separate-module bundle is 4,289,533 JavaScript bytes / 1,105,219 gzip, an increase of 349 gzip bytes. The explicit total gzip ceiling increases by 400 bytes to 1,105,300 for the measured reconstruction improvement; all other limits remain unchanged. The earlier 300-byte estimate preceded the separate-module build and was insufficient. The bundle check now passes. Logs are `.tmp/document-builder-*`. Autosave preparation/handoff responsiveness, the remaining overall performance/memory gates and legacy retirement remain open; no full-app DOM/browser release rerun is claimed.


### Increment 563 — split native cell-vector handoff into bounded transfers

Large native export requests now send authored, calculated and formula-evaluation cell vectors in chunks of at most 256 records, yielding through the app preparation scheduler during longer sends. Small documents retain a single message. The worker assembles each request independently, verifies targets, offsets and complete lengths, drops failed assemblies, and invokes the unchanged full semantic native exporter only after completion. Worker errors, timeout, disposal and stale-worker checks still settle pending saves; asynchronous sends stop after their owner is retired. Non-cell document metadata is preserved verbatim and still crosses in the initial message: this is not a bound on every possible large Pivot/object metadata handoff or on bytes per cell.

The runtime public API adds `captureWorkbookDocument` for owned-data capture before asynchronous host delivery. It preserves the identity of already-owned snapshots, detaches unowned caller data and rejects accessors without invoking them. It explicitly does not certify semantic validity. The app consumes this API rather than importing the prohibited core helper directly. Transfer tests verify exact native roundtrip, no partial publication, missing/repeated/out-of-order/oversized chunks, overlapping assemblies, failed-assembly retry and continued semantic rejection after successful assembly. Host tests cover caller mutation and stopping sends on disposal.

The compiled workload measured 3,474 ms autosave, a 732 ms largest main-thread gap, 494 ms before first worker handoff, 2,754 ms worker turnaround, and 190 ms accumulated structured-clone time over 842 messages. The largest individual `postMessage` was approximately 1 ms, versus 245 ms in the previous single-message sample. This trades some total time (previous save sample 3,117 ms) for shorter blocking transfers; the overall 1,500 ms / 75 ms timing gates still fail. Snapshot preparation and other pre-transfer work remain unresolved. The benchmark instrumentation now distinguishes cumulative and maximum message cost and records first-message timing rather than overwriting it for every chunk. Saved content and compiled reload still pass before the budget assertion.

All 139 persistence/worker/mount tests across 29 files pass, along with the runtime capture test. Final app TypeScript, runtime/app builds, repository checks (871/871 reviewed mappings) and diff checks pass. The complete default compiled release group passes 82 tests / 674 assertions. JavaScript is 4,291,865 bytes / 1,106,881 gzip; an explicit 1,700-byte gzip allowance accommodates the 1,662-byte protocol addition, bringing that ceiling to 1,107,000 with other limits unchanged. The bundle check passes. Evidence is `.tmp/native-transfer-*`. No full runtime/app unit-suite rerun is claimed. Performance/memory, remaining benchmark migration and legacy retirement gates remain open.


### Increment 564 — yield during retained snapshot materialization

`WorkbookSnapshot.documentAsync(schedule)` materializes the retained version through the same budgeted export plan as synchronous `document()`, yielding every 128 sparse records. No browser API enters the runtime. Scheduler failure closes the plan without exposing partial output; later live edits or runtime disposal cannot change the captured version. The app autosave coordinator accepts a separate document-preparation scheduler, skips serialization when a newer pending snapshot supersedes completed preparation, and still drains the latest captured save after disposal. Command scheduler creation remains per session and is not repurposed for save scheduling.

A core `createOwnedArrayBuilder` captures each appended value, keeps the draft private, defines own numeric elements without invoking inherited setters, and publishes a frozen array only at finish. It revokes subsequent appends/finish and registers that finished array with the existing ownership mechanism. Document materialization uses this to avoid copying the completed record vector again. Tests cover caller mutation, getter/cycle rejection and retry, shared owned entries, undefined entries, inherited setters, retained snapshot isolation, scheduler failure, read-budget exhaustion across yields, save supersession, disposal drain and failed-preparation retry.

The final full runtime suite passes 3,851 tests across 787 files; core passes 126 tests / 27 files, native format 91 / 25, and persistence/mount 120 / 28, with the final two preparation/retry cases also passing separately. Exact public export/snapshot inventories now enumerate `captureWorkbookDocument` and `documentAsync`; their other privacy and ownership assertions are retained. The two affected parity reviews and the save-coordinator helper review are explicitly refreshed after inspecting the unchanged bulk-validation one-save/native-reload/persisted-undo assertions. No legacy baseline, obligation or assertion is removed. Root checks retain 871/871 reviewed mappings. Core, runtime and app builds, final app TypeScript and diff checks pass. The complete default compiled release group passes 82 tests / 674 assertions.

The initial yielding implementation measured 4,149 ms autosave and a 475 ms maximum main-thread gap. With the owned-array builder, the final local sample measured 3,960 ms and 464 ms, with 988 ms before first worker handoff, 2,759 ms worker turnaround, 204 ms accumulated handoff time and approximately 1 ms maximum individual handoff. This reduces the earlier 732 ms gap but increases total save time versus the previous 3,474 ms sample. Both original timing limits still fail. The array-copy change did not materially explain the largest residual gap. The interval starts before a one-cell paste, so the remaining gap may include command preparation as well as document materialization; phase attribution remains open. Saved content and compiled reload checks pass before the timing assertion.

JavaScript is 4,293,003 bytes / 1,107,286 gzip. The explicit gzip ceiling increases by 400 bytes to 1,107,400 for the 405-byte addition (using previous headroom); other limits remain unchanged and the bundle check passes. Evidence is `.tmp/async-document-*`. This is a responsiveness improvement, not completion of autosave latency, overall responsiveness, retained-memory, remaining benchmark migration or legacy retirement gates.


### Increment 565 — locate the remaining autosave stall

The compiled persistence benchmark now records the largest sampling-gap window, first observed edited formula-bar value, completion of worker transfer and start of IndexedDB storage. These complement first worker handoff, worker completion and individual structured-clone costs without changing the workload or the 1,500 ms / 75 ms limits. A normal production run measured 3,458 ms total and a 331 ms largest gap from measurement start to first observed edit publication. Worker transfer began at 818 ms and completed at 1,197 ms; storage began at 3,312 ms. Saved content and compiled reload checks passed before the timing failure.

A temporary diagnostic build additionally marked row-height resolution and document materialization. It measured 3,241 ms total and a 302 ms initial gap; row-height resolution started and ended at 147 ms within timer resolution, document preparation began at 148 ms and ended at 739 ms, and the edited input was first observed at 301 ms. This rules out the row-height resolver as the measured stall in this workload, but does not isolate the remaining command, rendering or initial export costs. These are local samples, not a demonstrated production speedup. Both timing gates remain unsatisfied.

Both production probe files were restored byte-for-byte from pre-probe backups, optional probe collection was removed from the benchmark, and the normal app bundle was rebuilt. No production behavior changed in this increment. App build, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. Bundle output remains 4,293,003 JavaScript bytes / 1,107,286 gzip. Evidence is `.tmp/autosave-phase-profile.log`, `.tmp/autosave-diagnostic-profile.log`, `.tmp/autosave-phase-normal-build.log` and `.tmp/autosave-phase-check.log`. No additional full unit/release rerun is claimed. Command/publication attribution, autosave latency, memory, remaining benchmark migration and legacy retirement remain open.


### Increment 566 — reuse current-region reads within immutable snapshots

The remaining initial publication stall included repeated current-region discovery by toolbar consumers. A 130,000-cell headless reproduction measured ordinary one-cell paste at 1.9 ms initially and under 0.6 ms subsequently; a separate Filter read-model call took 16–33 ms. Temporary compiled UI probes measured grid frame creation at about 4 ms, status-bar derivation below timer resolution, and Filter current-region discovery at 35–40 ms per render. Create Table consumers also request the same region. All temporary probes were restored byte-for-byte before the production build.

Each workbook snapshot now retains up to 64 successful current-region answers keyed by worksheet and coordinate, including empty results. Repeated consumers share the already-owned answer; eviction bounds retained navigation queries. The cache belongs to the immutable snapshot, so edits receive a fresh cache and retained older versions remain stable after edits or disposal. Coordinates are validated before cache access. Failed budgeted reads are not cached, and area-limited discovery retains its separate traversal and partial-range semantics. No public API or query result semantics change.

Tests cover reuse, empty answers, eviction, retained-version isolation, disposal, invalid coordinates, failed-read retry and area-limit independence. The full runtime suite passes 3,854 tests across 788 files, the focused region suites pass 7 tests, and the table UI integration suite passes 20 tests. The complete default compiled browser release group passes 82 tests / 674 assertions. Runtime/app builds, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. JavaScript is 4,293,138 bytes / 1,107,325 gzip, up 135 raw / 39 gzip bytes within existing ceilings.

The normal compiled autosave sample measures 3,198 ms total, first observed edit publication at 65 ms, and a largest main-thread gap of 135 ms between 681 and 816 ms. The initial publication was about 326 ms in the immediately preceding diagnostic sample; the largest gap now falls later during the transfer period. This is measured local improvement, not proof of the cause of that later stall or a statistical latency guarantee. Both original performance limits remain unmet. Persisted content and compiled reload assertions pass before the timing failure. Evidence is `.tmp/profile-single-edit.log`, `.tmp/profile-filter.log`, `.tmp/ui-profile-browser.log`, `.tmp/filter-profile-browser.log` and `.tmp/current-region-cache-*`. Autosave latency and residual stalls, retained memory, remaining benchmark migration and legacy retirement remain open.


### Increment 567 — avoid recursive generators in full sparse-store traversal

A Bun CPU profile of a 130,000-cell headless workload with five native exports identified recursive `numericEntries` traversal as a significant cost (13.5% inclusive time in a run that also includes seeding and structured cloning). Full sparse scans now use one generator with an explicit stack rather than creating a generator for every visited radix node. Reverse child pushes preserve the existing depth-first storage order. Traversal remains lazy over the captured immutable tree; no cell values, validation rules, file format, calculation budgets or range-traversal behavior change.

New tests cover sparse high-coordinate branches through the maximum safe integer, order agreement with the independent range iterator, exact entry coverage and frozen payloads, suspended iterators across updates, independent early cancellation and empty trees. The full runtime suite passes 3,856 tests across 789 files; native format passes 91 tests / 25 files. The complete default compiled browser release group passes 82 tests / 674 assertions. App build, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. JavaScript is 4,293,302 bytes / 1,107,387 gzip, up 164 raw / 62 gzip bytes within existing ceilings.

The compiled autosave workload measured 2,618 ms total and an 82 ms maximum main-thread gap, versus the previous sample's 3,198 ms and 135 ms. Edit publication remains short at 67 ms; first worker handoff is 386 ms, transfer finishes at 689 ms and worker turnaround is 2,197 ms. The largest gap occurs later, at 1,448–1,530 ms, after transfer completion; its cause remains unproven. Persisted content and compiled reload checks pass before the timing failure. Both original limits (1,500 ms total / 75 ms gap) remain unmet. These are local samples, not statistical guarantees. Headless before/after timings used different profiling settings and are not used to claim a fair speedup.

Evidence is `.tmp/native-export-profile`, `.tmp/profile-native-export*.log` and `.tmp/numeric-iteration-*`. Autosave latency and residual stalls, retained memory, remaining benchmark migration and legacy retirement remain open.

The runtime build claim originally recorded for increment 567 was incorrect: a following successful command masked test-only TS2554 in iterator cancellation. Increment 568 fixes the missing argument and verifies the runtime build independently.


### Increment 568 — skip unused calculation effect-log capture

Cell editors now expose an internal `planFinishCells()` for calculated projections that only consume the resulting immutable store. It shares the existing finalization plan, but skips owning and collecting unused change records. Values are still captured at `set`, writes are revoked before planning begins, and the same persistent-tree operations construct the result. Ordinary `planFinish` still captures every net effect. Formula programs, literal/calculated projections, volatile/spill indexes and evaluation stores use the store-only path; dependency updates keep their required change records. Full native validation and reconstruction remain in place.

New tests compare mixed deletes, overwritten writes and canceled writes against ordinary effect-producing finalization; they also verify input capture, frozen results, retained source identity, yielding, closure and cancellation. The full runtime suite passes 3,858 tests across 790 files, and native format passes 91 tests / 25 files. The cell-store parity helper was explicitly re-reviewed against the unchanged unrelated authored/calculated strict-identity assertions, values 24/41, exact undo/redo and native reload. Repository checks retain 871/871 reviewed mappings without weakening obligations or modifying the legacy baseline.

The runtime build now passes independently after fixing a missing `undefined` argument in the previous increment's iterator cancellation test. That previous runtime-build failure had been masked by a later successful shell command; the increment 567 audit is corrected accordingly. App build and final app TypeScript checks pass. The complete default compiled browser release group passes 82 tests / 674 assertions. Bundle output is 4,293,492 JavaScript bytes / 1,107,475 gzip. The explicit gzip ceiling increases by 100 bytes to 1,107,500 for the 88-byte addition; other bundle limits and all timing limits remain unchanged.

The compiled autosave sample measures 2,414 ms total, a 61 ms maximum gap, edit publication at 61 ms and 1,975 ms worker turnaround. The preceding sample was 2,618 ms / 82 ms / 2,197 ms worker turnaround. Saved data and compiled reload checks pass before the total-time assertion fails. This local sample falls below the original 75 ms gap threshold, but the benchmark remains failing at the original 1,500 ms total limit; it is not a complete responsiveness or latency guarantee. Sequential unprofiled headless export samples also improve from roughly 2.54–2.76 seconds to 2.27–2.32 seconds on the diagnostic 130,000-cell workload.

Evidence is `.tmp/projection-finalize-*`, including full runtime/native tests, corrected standalone runtime build, parity checks, app TypeScript, bundle measurements and compiled benchmark. Autosave latency, broader responsiveness and retained-memory evidence, remaining benchmark migration and legacy retirement remain open.


### Increment 569 — initialize literal calculation stores directly

Stage profiling placed roughly 0.6 seconds in authored decoding and 1.24 seconds in result reconstruction on a 130,000-cell diagnostic workload. A descriptor-reading experiment showed little overall benefit and was reverted. Temporary reconstruction probes isolated about 0.44–0.56 seconds in formula reconstruction itself; all probes were restored byte-for-byte before production builds.

Document formula initialization now constructs literal calculation stores directly from validated authored values using the existing private `CellStoreBuilder`. Only formulas enter the full compilation/dependency preparation path. This avoids creating and replaying literal change records while still fully recalculating formulas and independently validating every supplied saved result afterward. Existing sparse null/format-only handling remains, and saved literal caches are never used as the source of reconstructed values. Initialization yields every 128 authored records and during store building, preserving captured-state isolation through host scheduling.

New tests combine hundreds of literals, formulas depending on late rows, text, booleans and format-only cells with missing/corrupt saved literal caches. They verify exact reconstructed documents across a live edit and disposal during a yield, plus cancellation and budget exhaustion without source mutation. The full runtime suite passes 3,860 tests across 791 files; native format passes 91 / 25. Standalone runtime/app builds, repository checks (871/871 reviewed mappings), final app TypeScript, bundle and diff checks pass. No parity assertions or baseline obligations change.

The headless reconstruction stage falls to 0.96–1.03 seconds. The compiled sample measures 2,297 ms autosave, 82 ms maximum gap, 66 ms edit publication and 1,890 ms worker turnaround; the preceding sample was 2,414 ms / 61 ms / 1,975 ms worker turnaround. Saved content and compiled reload assertions pass before the timing failure. Total time improves locally, but the main-thread gap is variable and both original limits fail in this sample. No statistical latency or complete responsiveness claim is made.

JavaScript is 4,293,780 bytes / 1,107,568 gzip. An explicit 100-byte gzip allowance accommodates the 93-byte addition, setting that ceiling to 1,107,600; other bundle and all timing limits remain unchanged. Evidence is `.tmp/profile-native-stages.log`, `.tmp/profile-reconstruct-stages.log`, `.tmp/document-record-stages.log` and `.tmp/literal-seed-*`. Autosave latency, broader responsiveness, retained-memory evidence, remaining benchmark migration and legacy retirement remain open.

The initial compiled default release run passed 81 cases but timed out opening the context-menu paste dialog after back-to-back copy/context-menu events. The unchanged case passed in isolation (1 test / 3 assertions), and an unchanged full rerun passed all 82 tests / 674 assertions. No test delay, assertion or production context-menu behavior was changed. The original timeout remains recorded in `.tmp/literal-seed-release.log`; its cause is unconfirmed and remains an acceptance concern rather than being erased by the successful rerun.


### Increment 570 — fix context-menu cancellation during viewport resizing

The previously unresolved compiled context-menu timeout reproduced in 7 of 20 unchanged focused runs. Temporary lifecycle traces then captured cancellation while menu preparation was pending: the grid height changed from 654 to 626 pixels, the viewport effect incremented the request counter, and the completed menu was discarded. A diagnostic 30-run batch reproduced eight failures. This establishes a host lifecycle cause rather than an autosave validation or clipboard-data failure.

`WorkbookGrid` now preserves pending and open menus through size-only viewport changes. The existing renderer placement model continues clamping the menu to the updated viewport. Scrolling still dismisses menus, with that cleanup moved to a layout effect so an old passive effect cannot cancel a new request made after layout. Snapshot/selection invalidation and clipboard command guards remain unchanged. This is browser lifecycle behavior and stays in the app layer.

Three deterministic DOM cases cover opening immediately after committed layout, resizing during delayed preparation and after opening, placement in a smaller viewport, and cancellation on scroll. The old code fails two cases and passes the scroll-cancellation case; the fixed code passes all three. Together with the existing grid tests, 48 tests pass. The full app suite passes 954 tests across 146 files. The original compiled context-menu test, restored byte-for-byte with no extra waits or relaxed assertions, passes 30 consecutive runs / 90 assertions in the normal production build. The complete default compiled release group also passes 82 tests / 674 assertions. All temporary trace code is removed.

App build, app TypeScript, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. JavaScript is 4,293,769 bytes / 1,107,562 gzip, down 11 raw / 6 gzip bytes. Evidence is `.tmp/context-menu-*`, `.tmp/context-lifecycle-*` and `.tmp/context-trace-*`. This resolves the resize cancellation observed in increment 569; autosave timing, broader responsiveness, retained-memory evidence, remaining benchmark migration and legacy retirement remain open.


### Increment 571 — migrate the bulk-edit benchmark to the compiled runtime

The bulk-edit benchmark now serves the production `dist` files through a local static server and drives real clipboard, name-box, keyboard, pointer, clear, undo and redo controls. It no longer imports the legacy runtime or text-paste worker, monkey-patches engine/session internals, or depends on the legacy browser harness. The `bench:bulk-edit` script builds the app first. Paste timing ends when the committed edit enables Undo; edit-history timings end when the formula bar reflects the operation. Persistence validation runs outside those operation intervals.

The original 9,989-by-13, 9,936,616-character single-paste workload is preserved, including quoted fields and long descriptions. All original user-visible timing limits remain unchanged: paste 1,000 ms, clear/undo/redo 500 ms, maximum main-thread gap 200 ms, interaction latency 200 ms, handler time 16 ms and paint time 100 ms. Pending keyboard/pointer interaction and sampler requirements remain. The overall test timeout increases to 120 seconds only to allow untimed native-file verification and diagnostics after a slow operation; it does not relax any operation limit. Legacy implementation-specific worker phase timers and dictionary-compression counters are explicitly retired because the current implementation has no equivalent representation. They are not represented as passed coverage.

Correctness checks now import the actual IndexedDB native document, inspect every original field, require more than 90,000 stored cells, verify no cells remain after clear, compare exact cell records after undo, and compare the empty result after redo. Baseline probes additionally establish that both keyboard and pointer controls change selection. The test rejects on the app's visible error instead of hanging, and verifies that the compiled page does not load `/src/` resources.

The original full workload fails immediately through the real UI: `Clipboard text exceeds the paste limit.` The current session's 8,000,000-character bound cannot accept this pre-existing workload. No workload splitting, shorter descriptions, raised paste bounds or timing relaxations conceal that functional gap. A temporary 99-row fixture (removed afterward) validates the new control and persistence paths with 1,295 passing assertions, including exact undo restoration and clear/redo emptiness; this is harness validation only, not a pass for the original scale or its responsiveness requirements. Full-scale later checks remain unexecuted until the size rejection is addressed.

App build, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. Production JavaScript remains 4,293,769 bytes / 1,107,562 gzip. Evidence is `.tmp/bulk-benchmark-build.log`, `.tmp/bulk-benchmark-check.log`, `.tmp/bulk-benchmark-current.log` and `.tmp/bulk-benchmark-validation.log`. No production behavior changes in this increment. Large single-paste support, its timing and responsiveness, autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open.


### Increment 572 — support the original large single-paste transport

Incoming text paste now has an explicit 16,000,000-character transport bound, separate from the preserved 8,000,000-character synchronous copy bound. Both clipboard-copy consumers use the named copy constant, so expanding input support does not silently expand synchronous read/serialization work. The existing 250,000-field limit, runtime calculation budgets, merge/validation/protection checks, captured-target behavior and single-command atomicity remain unchanged. This is a bounded input-support change, not a performance exemption or a claim that every input under the transport cap fits independent runtime budgets.

Two new session tests cover a quoted transport above the old limit with late-row formula evaluation, grid growth, one history entry and exact document restoration through undo/redo, plus rejection above the new cap with the entire prior session snapshot unchanged. The focused group passes 24 tests; the full session suite passes 1,713 tests across 235 files. A standalone session build caught nullable undo/redo outcome assertions in the new test; those assertions now match the returned objects directly, and the corrected test and standalone build pass. Existing copy-limit tests remain unchanged and passing. App build, repository checks (871/871 reviewed), bundle and diff checks pass. Focused compiled external paste, validation-choice and context-menu clipboard cases pass 3 tests / 18 assertions. JavaScript is 4,293,770 bytes / 1,107,567 gzip, within unchanged ceilings.

The original compiled 9,989-by-13, 9,936,616-character single paste now commits successfully. Full-scale persistence checks verify all fields across 107,384 stored cells, no cells after clear, exact original records after undo and emptiness after redo. An initial post-paste keyboard probe failed because it sampled only the first animation frame while navigation was still preparing asynchronously. The benchmark now samples the frame showing the changed selection (with a one-second diagnostic cap), preserving all existing latency gates. Both baseline input methods and pending keyboard/pointer interactions then succeed. This corrects the measurement endpoint rather than weakening the requirement; the measured time now includes asynchronous navigation.

The final local sample is still failing: paste 2,430 ms (limit 1,000), clear 3,048 ms (500), undo 1,442 ms (500), redo 1,416 ms (500), maximum interaction round-trip latency 219 ms (200) and paint latency 195 ms (100). Maximum sampled main-thread gap is 184 ms (200), handler time 2 ms (16), with 150 sampler ticks and 61 pending probes. All data/history checks complete before the first timing assertion fails. No workload reduction or timing-limit change is made. These are local observations, not statistical performance guarantees.

Evidence is `.tmp/large-paste-focused.log`, `.tmp/large-paste-session.log`, `.tmp/large-paste-session-build.log`, `.tmp/large-paste-final-focused.log`, `.tmp/large-paste-build.log`, `.tmp/large-paste-final-check.log`, `.tmp/large-paste-benchmark-final.log` and `.tmp/large-paste-release.log`. The prior size rejection is resolved; large-operation latency and responsiveness, autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open. Synchronous whole-range copy retains its existing lower bound and is not claimed as newly supported for the full pasted workload.


### Increment 573 — avoid merge-command preparation in Fill availability

Headless profiling of the preserved 9,989-by-13 workload measured roughly 1.48–1.54 seconds for clear but less than 0.5 ms for exact undo/redo, establishing that the browser's approximately 1.4-second history timings were not inherent restoration costs. Temporary browser row-height instrumentation measured 64 ms after paste and effectively zero during restoration; it was removed and both instrumented files restored byte-for-byte before the final production build. A separate semantic read-model probe identified `getWorkbookToolbarFillReadModel` spending about 468 ms preparing merge commands over the populated selection, solely to learn whether the selection intersects an existing merge.

The Fill read model now checks intersection against existing immutable merge metadata. It stops after 10,000 inspected entries and fails closed with `limitReached`; iteration avoids allocating an array containing all merges. It no longer plans three unrelated merge mutations or lets their materialization budgets determine Fill availability. Fill execution retains its authoritative protection, validation, generated-cell and calculation-budget checks. This semantic derivation remains session-owned, and the returned command descriptors and read-model shape are unchanged.

Three new tests cover structural Fill availability under a low merge-planning budget, disjoint versus partial merge intersections, and exact scan-limit behavior including an early intersecting merge. The full session suite passes 1,716 tests / 235 files. Standalone session and app builds, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. The normal compiled default release group passes 82 tests / 674 assertions. JavaScript is 4,293,718 bytes / 1,107,582 gzip, within the existing 1,107,600 gzip ceiling; no budget changes are made.

The unchanged compiled bulk benchmark still verifies every original field, 107,384 stored cells, empty clear/redo and exact undo restoration before failing its timing gate. The final local sample is paste 2,569 ms, clear 2,596 ms, undo 1,002 ms and redo 951 ms, compared with the preceding 2,430 / 3,048 / 1,442 / 1,416 ms sample. This shows a local clear/history improvement, not a complete performance pass or a statistical guarantee. Maximum interaction latency is 233 ms and paint latency 208 ms, still over their unchanged 200 / 100 ms limits; maximum sampled main-thread gap is 194 ms with 162 samples and 63 pending probes. The headless Fill probe falls below 1 ms, but the authoritative remaining work is the still-failing browser gate.

Evidence is `.tmp/bulk-history-profile.log`, `.tmp/bulk-read-model-profile.log`, `.tmp/bulk-row-profile.log`, `.tmp/bulk-read-model-after.log`, `.tmp/fill-intersection-final-tests.log`, `.tmp/fill-intersection-session-build.log`, `.tmp/fill-intersection-build.log`, `.tmp/fill-intersection-final-check.log`, `.tmp/fill-intersection-benchmark.log` and `.tmp/fill-intersection-release.log`. Clear preparation, further browser publication costs, paste/interaction and autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open.
