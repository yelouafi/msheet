# Immutable Workbook Command and Transaction Refactor

Updated: 2026-08-23

Status: proposed target architecture and phased migration plan

Implementation baseline: `88e726bd` on branch `modular`

This document supersedes the recommended next scope in
[`structural-edit-hardening-handoff.md`](./structural-edit-hardening-handoff.md).
That document remains useful as a history of the completed range-mutation,
public-read, history-checkpoint, and construction-boundary work.

The companion
[`workbook-architecture-risk-assessment.md`](./workbook-architecture-risk-assessment.md)
records additional concrete risks, including a reproduced formula dependency
defect fixed in `88e726bd`. Its remaining findings are independently actionable;
this proposal explains the larger mutation architecture in which several of
them arise.

## Executive Decision

The workbook should move from a hybrid mutable/immutable document model to:

> Immutable published workbook document versions, mutated only by first-class
> semantic commands that prepare sealed final-data transactions and publish
> them through one generic atomic commit boundary.

The public mental model is React-like snapshot state:

```ts
const before = engine.getState();
engine.execute(command);
const after = engine.getState();

before !== after;
// `before` remains observably unchanged forever.
```

The analogy stops at mutation authority. There should be no public generic
`setState(arbitraryDocument)`. Public mutations remain workbook commands.
Internally, one transaction publisher is the sole equivalent of `setState`, and
it accepts only engine-issued prepared transactions.

The target applies to the whole workbook document returned by `getState()`, not
only structural edits. Formula plans, indexes, caches, listeners, and tasks are
not document state. Structural edits are the first demanding command family to
exercise the architecture, not a separate transaction system.

## Why We Are Changing Direction

The previous hardening work was productive, but repeated assessment rounds kept
finding new failures with the same shape. Fixing individual cases improved the
product while also revealing that correctness currently depends on mutation
ordering, shared mutable ownership, and disciplined cleanup across many
features.

### What the assessment sequence exposed

1. Clipboard and range mutation initially moved cell content without reliably
   moving the complete cell-owned bundle. Formatting, borders, validation,
   conditional formatting, comments, hyperlinks, spills, tables, and formulas
   could disagree about what had moved.
2. Insert-cut, insert-copy, and delete required increasingly broad rollback and
   partial-owner guards because commands mutated several subsystems in stages.
3. Delete preflight and delete commit could project structured references
   differently. A canonical delete plan was added so they shared one before
   state, but insert retained the older live-state path.
4. Even the delete plan does not yet produce a wholly final candidate. Commit
   still performs formula parsing, table calculated-column work, formula-plan
   rebuilding, Pivot runtime changes, recalculation, and filter work.
5. Public `getState()` was found to expose live mutable ownership. A compile-time
   `DeepReadonly` view and runtime membrane now stop callers from mutating it,
   but the kernel can still mutate objects shared with older views.
6. Public restoration APIs made arbitrary state replacement a convenient escape
   hatch. Engine `replaceDocument` was removed and history now uses opaque,
   runtime-owned checkpoints.
7. `fromDocument` and persistence construction were then identified as another
   path around mutation invariants. Extensive construction validation and
   mutation/construction parity checks were added.
8. The separate architecture risk assessment found further cases where mutable
   document state and derived runtime can silently diverge: duplicated reference
   resolution, caller-supplied incremental correctness hints, broad feature
   access to kernel internals, and swallowed failures.

Some structural-edit bugs are inherently semantic and will always require
feature policies and strong tests. The repeated assessments nevertheless show a
separate orchestration bug class:

- participants reasoning about different moments in a mutation;
- validation and execution independently deriving answers;
- exceptions occurring after live state has already changed;
- rollback attempting to repair rather than discard partial work;
- undo rerunning semantics instead of restoring an exact version;
- document state and derived runtime being published at different moments;
- older read views observing later internal mutation through shared objects;
- async work applying results to a workbook version it did not inspect.

More local hardening rounds can find instances of these problems, but they
cannot remove the conditions that produce them.

## Current Architecture and the Hybrid-Mutability Problem

Today the public workbook facade presents `getState()` through a lazy read-only
runtime membrane and a `DeepReadonly` TypeScript type. This is useful boundary
protection, but it is not immutable versioning.

Internally, `WorkbookKernelContext.state` is mutable. Generic
`updateDocument(...)`:

1. runs an action directly against the current state;
2. performs recalc/filter/Pivot follow-up;
3. shallow-copies top-level collections;
4. notifies;
5. persists.

An older `getState()` view can therefore retain a nested sheet, cell, table, or
rule object that the kernel later mutates before replacing the top-level state.
The caller cannot write through the view, but the snapshot is not temporally
stable.

Structural commands add another layer: several features derive new geometry and
references while the command is being applied. The delete-only planner has
improved this by binding planning to runtime identity, revision, and document
identity, but it remains an operation-specific partial solution.

## State Taxonomy

The refactor must keep four kinds of state distinct.

### 1. Immutable workbook document

This is the semantic workbook data exposed by `getState()` and represented by
the canonical format-neutral workbook model. Published versions are never
mutated.

Examples:

- sheets, order, grid dimensions, cells, formulas, and calculated cell values;
- formats, borders, merges, hyperlinks, comments, and spill topology;
- tables, filters, conditional formats, and data validation;
- named ranges;
- Pivot definitions and durable source definitions;
- chart/slicer/sheet-object definitions;
- protection, print settings, locale-sensitive workbook settings, and custom
  colors.

Whether a currently runtime-only visible result should become document data or
remain prepared semantic runtime must be decided explicitly. The rule is that a
user-observable value must either live in the immutable document or be installed
atomically with it and restored exactly when required.

### 2. Prepared semantic runtime

These structures are derived from a document but must be consistent immediately
when that document is published. They are not returned by `getState()`.

Examples:

- formula dependency/recalculation plans;
- Pivot result runtime needed for the visible committed version;
- semantic indexes whose temporary mismatch would produce wrong answers;
- generated-ID allocator state when its exact value affects future behavior.

They may be rebuilt from a detached candidate during preparation or created
incrementally. Publication installs the prepared document and its matching
semantic runtime together.

### 3. Ephemeral acceleration/runtime state

These structures do not define workbook semantics and need not be restored
exactly:

- parse/display/search caches;
- availability and lookup memoization;
- disposable indexes that can rebuild lazily without changing answers;
- listeners;
- active host tasks and task registries.

Caches should be keyed or invalidated by workbook version identity. Async work
must carry the version from which it was planned and fail closed when stale.

### 4. Session and host state

Selection, active sheet, editing state, clipboard session state, undo/redo
timeline, browser clipboard access, DOM focus, and persistence effects retain
their existing ownership under `packages/session` and `apps/msheet`.

They may dispatch workbook commands and observe committed versions, but they do
not mutate workbook document state directly.

## Target Architecture

```text
App / Session
  -> dispatches a semantic WorkbookCommand

Workbook command handler
  -> reads one immutable WorkbookVersion
  -> normalizes and validates intent
  -> plans against that exact version
  -> constructs a detached final document
  -> prepares matching semantic runtime
  -> validates the candidate pair
  -> returns a sealed PreparedWorkbookTransaction

Workbook transaction publisher
  -> verifies runtime + base version
  -> persists/prepares durability according to policy
  -> swaps the current version and semantic runtime
  -> advances revision/version
  -> notifies once
  -> schedules version-bound follow-up work
```

### Core types

Names are illustrative, but the ownership and phase boundaries are required.

```ts
type ImmutableWorkbookState = DeepReadonly<SpreadsheetDocumentState>;

interface WorkbookVersion {
  readonly id: WorkbookVersionId;
  readonly document: ImmutableWorkbookState;
}

type WorkbookCommand =
  | SetCellInputCommand
  | WriteCellsCommand
  | FormatRangeCommand
  | StructuralEditCommand
  | MoveRangeCommand
  | SortRangeCommand
  | SheetCommand
  | TableCommand
  | ObjectCommand;

type PrepareWorkbookCommandResult =
  | { readonly ok: false; readonly error: WorkbookCommandError }
  | {
      readonly ok: true;
      readonly transaction: PreparedWorkbookTransaction;
    };

interface PreparedWorkbookTransaction {
  readonly baseRuntimeIdentity: WorkbookRuntimeIdentity;
  readonly baseVersion: WorkbookVersionId;
  readonly nextDocument: ImmutableWorkbookState;
  readonly nextSemanticRuntime: PreparedSemanticRuntime;
  readonly changeSet: FinalDataChangeSet;
  readonly postCommitWork: readonly VersionedTaskDescriptor[];
}
```

`PreparedWorkbookTransaction` must be an engine-issued, process-local sealed
handle, not merely a structurally typed object. Use the same kind of private
`WeakMap` ownership used by `WorkbookHistoryCheckpoint`, bound to runtime and
base version. External or serialized data is untrusted input and must go through
document construction validation, never the trusted commit path.

### Read and mutation API

Preferred public shape:

```ts
engine.getState(): ImmutableWorkbookState;
engine.execute(command: WorkbookCommand): WorkbookCommandResult;
```

Existing ergonomic methods such as `setCellInput(...)` may remain as typed
facades that construct and dispatch commands. They should not retain separate
mutation implementations.

Do not expose:

```ts
engine.setState(arbitraryState);
engine.commit(arbitraryPatch);
```

The one internal publisher is the only state setter.

### Commands are first-class data

Commands should be plain typed descriptors where practical, not callback bags
or necessarily class instances. This makes intent inspectable and testable and
keeps spreadsheet mutations in the repo's existing ubiquitous language.

A command contains intent, not final data:

```ts
{
  kind: "insertCells",
  sheetId,
  range,
  shift: "down",
}
```

The prepared transaction contains final data, not semantic instructions:

```text
replace final affected cell chunks
replace final table records
replace final rule collections
replace final names and objects
install final semantic runtime
```

Commit must not translate a formula, resize a table, re-anchor validation,
recalculate a value, plan a Pivot change, or make any other spreadsheet policy
decision.

## Structural Edits as a Specialized Compiler

All commands use the generic command/transaction lifecycle. Structural edits
add a compiler-like planning pipeline because one geometry change crosses many
coordinate-owning features.

```text
1. Normalize typed structural command
2. Construct one coordinate/range transform
3. Preflight indivisible owners and bounds
4. Project identity-bearing structures
5. Run explicit feature rewrite policies
6. Assemble final detached document
7. Prepare formula/Pivot semantic runtime
8. Validate final invariants
9. Return generic PreparedWorkbookTransaction
```

### Shared geometry, explicit policies

The coordinate algebra describes the edit once, including:

- insert/delete/move;
- row or column axis;
- whole-axis or bounded cell lane;
- source and target sheets;
- affected corridor and limits;
- old-to-new cell position mapping;
- reference transformation context.

Each feature retains its own semantic policy:

- formulas and names rewrite parsed references;
- tables preserve shape, stable IDs, and column identity;
- conditional formats and data validation transform range sets and formula
  anchors;
- borders follow edges and seams;
- merges and spill arrays reject or transform only according to explicit rules;
- Pivot sources/tables/results preserve field identities and refresh policy;
- charts and sheet objects transform references and anchors;
- row/column metadata responds only to whole-axis edits where appropriate.

“Describe geometry once” must not become “apply one generic rectangle rule to
every feature.” The shared algebra removes duplicated coordinate mechanics; the
typed policies preserve spreadsheet semantics.

### One before coordinate space

Every participant reads the same immutable before version. When one participant
depends on another participant's projected identity—for example, a structured
reference resolving against projected table columns—that dependency is an
explicit planning phase or shared projection, not a read from partially mutated
document state.

Participant results are final replacements or final-data changes. Applying them
to the detached candidate must not rerun feature semantics.

## Immutability Enforcement

Production deep-freezing is not required. We control in-process consumers, and
future untrusted plugins should use a hard worker/serialization boundary.

The invariant should instead be enforced through several complementary layers:

1. Published document types are recursively read-only.
2. The current document is private behind `WorkbookVersion`; feature mixins do
   not receive a mutable state field.
3. Mutation planners receive a read-only before version and an explicitly owned
   draft/builder.
4. Only the generic publisher may replace the current version.
5. Mutable draft types are not exported and cannot be confused with published
   state.
6. Test and development builds deep-freeze published versions to catch illegal
   writes immediately.
7. A type-aware lint rule forbids assignment, deletion, or mutating collection
   calls rooted in published workbook state, and forbids broad mutable casts
   outside approved draft modules.
8. Architecture tests prove that an old `getState()` result is unchanged after
   every representative mutation family.

The current public runtime membrane may remain during migration as defense in
depth. Once published state is truly immutable and in-process ownership is
proven, its cost and continued value can be reassessed separately.

## Structural Sharing and Large-Document Performance

Immutability must not reintroduce full-document cloning on ordinary edits.

The current durable document uses large keyed cell records. Merely cloning the
top-level document and affected sheet still requires copying an entire populated
cell record when one cell changes. Therefore a credible immutable design needs a
structurally shareable cell store.

Candidate internal representations include:

- fixed-size spatial cell chunks;
- a persistent hash map/trie;
- a versioned copy-on-write cell store;
- another benchmark-proven persistent keyed structure.

Do not select one by aesthetics. Prototype the hot operations against existing
large-document benchmarks:

- one-cell write;
- rectangular batch write/paste;
- row/column or bounded-lane shift;
- sequential typing edits;
- formula recalculation reads;
- export/materialization;
- history retention across many versions.

The internal persistent representation does not have to be physically identical
to the portable `WorkbookDocument` representation. `createWorkbookDocument()`
and format adapters may materialize plain format-neutral records at explicit
I/O/worker boundaries. Workbook remains the semantic owner of both.

### Performance contracts

- `getState()` is O(1) and does not deep-clone.
- A one-cell edit does not copy or scan all populated cells.
- Unchanged sheets, chunks, tables, rules, and objects preserve identity across
  adjacent versions.
- Planning performs no duplicate full-document clone for availability, commit,
  and rollback.
- Export may be O(document size); ordinary editing may not.
- Bounded history shares unchanged structure and has a measurable memory cap.
- Structural planning retains or improves the indexed-owner behavior already
  added for delete availability.

Deep clones remain appropriate at explicit isolation boundaries, including
worker transfer, untrusted import validation, and deliberately owned portable
snapshots.

## Derived Runtime, Recalculation, and Async Work

Document immutability does not by itself keep derived runtime correct. The
transaction must prepare or validate the runtime that will accompany the next
document.

> An immutable document can preserve a stale wrong value perfectly.

Therefore the matching document and semantic runtime are one publication
contract even though only the document is returned by `getState()`. Every
prepared transaction must either construct or verify that its semantic runtime
describes its exact `nextDocument`; version immutability is not a substitute for
that consistency proof.

### Formula runtime

- Formula/recalc plans are derived structures, not `getState()` data.
- Structural formula rewrites and final calculated values are prepared before
  publication.
- The next formula plan is built or incrementally updated against the detached
  candidate.
- Development/test validation should compare incremental results with a clean
  rebuild, as proposed by the architecture risk assessment.
- Graph/dependent inverse invariants should be asserted in development/tests.
- Undo must not reevaluate volatile formulas merely to reconstruct the old
  visible document.

### Pivot runtime

- Pivot definitions and durable source definitions remain document data.
- A committed visible Pivot result must be paired with the version it describes.
- Async Pivot results carry their base version and are discarded or converted
  into a new command when stale.

### Caches and tasks

- Performance-only caches may start empty for a new version or reuse safe
  version-keyed entries.
- Listeners are never part of document history.
- Tasks are canceled, ignored, or rebased by explicit version policy; they are
  not patched into a document transaction.

## History, Undo, and Redo

Immutable versions make exact history the default model:

```text
undo: currentVersion = previousVersion
redo: currentVersion = nextVersion
```

The matching semantic runtime may be retained, rebuilt without changing
observable data, or prepared when the history entry is created. The choice must
preserve volatile and asynchronous visible results exactly.

Initially, bounded history should retain version references backed by structural
sharing. Final-data forward/inverse patches may later be useful for persistence,
telemetry, collaboration, or compact long-term history, but the first migration
should not simultaneously implement both a persistent version system and a
general patch algebra unless measurements require it.

The existing opaque `WorkbookHistoryCheckpoint` is a useful ownership precedent
and can remain as a compatibility layer during migration.

## Persistence and Publication

The transaction must define failure ordering explicitly. The current sequence
notifies before persistence, which permits an observer-visible commit followed
by a persistence failure.

For synchronous local persistence, the intended flow is:

```text
prepare final document and semantic runtime
prepare serialization
persist candidate
perform no-fail in-memory pointer swap
notify once
schedule versioned follow-up work
```

If persistence becomes asynchronous or externally transactional, durability and
recovery require a separate protocol. Do not pretend an in-memory pointer swap
and an external write are one atomic primitive.

“Commit is non-throwing” should mean that commit contains no expected domain or
spreadsheet-policy failure after preparation. Host I/O and catastrophic runtime
failures must still have an explicit policy.

## Immediate Safety Track

Cheap detection and reproduced-defect fixes should not wait for the architecture
migration. They run before or in parallel with Phase 0 and remain bounded work:

1. **Qualified-cell key decoding — complete in `88e726bd`.** All decode sites
   use the owned `parseSheetCellKey` helper, with regression coverage for legal
   `!` characters in sheet names and IDs. A lint restriction against future
   open-coded delimiter parsing remains optional follow-up.
2. Add development/test differential validation proving incremental
   recalculation equals a clean rebuild.
3. Assert formula graph/dependent and spill tracking invariants in development
   and tests.
4. Correct the obsolete `CLAUDE.md` package/test guidance.
5. Narrow silent catches where planner/evaluator defects currently become
   plausible disabled or error behavior.
6. Constrain `JSON.stringify` equality/cache-key uses behind named normalized
   helpers or an equivalent enforceable rule.

These controls expose silent failures during the multi-phase migration. They do
not change the target architecture and must not expand into an unbounded cleanup
prerequisite.

## Migration Strategy

This is a broad destination architecture, but it must be delivered as bounded
vertical milestones with explicit exit criteria.

### Phase 0: Contract and mutation inventory

Deliverables:

- enumerate every public workbook mutation and every internal direct document
  write;
- consume and refresh the existing architecture risk inventory rather than
  repeating it;
- classify document, prepared semantic runtime, cache, task, and session state;
- record current notification, persistence, recalc, Pivot, and history behavior;
- capture large-document CPU/allocation/memory baselines;
- decide the internal persistent cell-store prototype to benchmark;
- write architecture contract tests that initially demonstrate current failures.

Exit criteria:

- no mutation entry point is unclassified;
- the performance budget and correctness invariants are written before storage
  changes begin;
- open semantic classification decisions are explicit rather than hidden in
  implementation.

### Phase 1: Immutable version and storage substrate

Deliverables:

- introduce `WorkbookVersion` and a private current-version pointer;
- introduce a benchmark-proven persistent/copy-on-write document builder,
  including the cell hot path;
- distinguish immutable published state from mutable owned draft types;
- keep portable `WorkbookDocument` materialization at explicit boundaries;
- add development/test freezing and the initial lint enforcement.

Exit criteria:

- old published versions survive representative writes unchanged;
- one-cell and batch-write performance stay within the agreed budget;
- no ordinary write requires `cloneDocument()` of the full workbook.

### Phase 2: Generic command and transaction spine

Deliverables:

- introduce first-class command descriptors and handlers;
- introduce sealed `PreparedWorkbookTransaction` ownership;
- implement one base-version-checked publisher;
- install document and semantic runtime together;
- publish one coherent notification;
- version-gate async work;
- route existing ergonomic APIs through commands as they migrate.

Start with simple and performance-sensitive representatives such as a single
cell write and a rectangular batch write before structural edits.

Exit criteria:

- prepared transactions cannot be forged, reused, or committed to a foreign or
  stale runtime;
- failed preparation and stale commit leave version, runtime, history,
  persistence, and notifications unchanged;
- commit invokes no command-specific spreadsheet semantics.

### Phase 3: Structural-edit compiler migration

Deliverables:

- normalize insert/delete/move geometry through one structural algebra;
- convert the delete-only planner into a structural command planner that emits
  the generic prepared transaction;
- migrate direct insert/delete, insert-copy, insert-cut, and range move;
- make feature participants explicit and exhaustive;
- remove commit-time formula/table/CF/DV/Pivot/object rewriting;
- reuse the existing structural invariant, metamorphic, persistence-round-trip,
  and webview suites.

Exit criteria:

- every bounded cell-lane structural operation plans against one before version;
- insert and delete share the same correctness model;
- no structural observer can see a partial document;
- undo/redo restores exact versions;
- structural performance satisfies the recorded budgets.

Whole-axis row/column operations may be a following bounded sub-phase if needed,
but they must target the same generic architecture.

### Phase 4: Remaining workbook commands

Migrate sheet, table, object, formatting, validation, conditional-format,
filter, Pivot, settings, and other mutation families. Delete their independent
live-state mutation implementations as each family moves.

Exit criteria:

- all public document mutations dispatch commands;
- no feature can mutate a published document or directly replace current state;
- legacy `updateDocument` no longer exists as a live-state mutation escape
  hatch;
- package boundary checks and lint enforce the invariant.

### Phase 5: Simplification and optional optimization

After migration:

- simplify or reassess the public readonly runtime membrane;
- simplify history around shared immutable versions;
- consider compact final-data patches for persistence or collaboration;
- compact/version caches based on measurements;
- narrow feature capability interfaces now that mutation authority is explicit.

Do not pull these optimizations into earlier phases without evidence.

## Cross-Cutting Contract Tests

The refactor is not complete without reusable architecture-level tests.

### Immutable snapshot contracts

- capture `before = getState()`, run each representative command, and prove every
  branch reachable from `before` is unchanged;
- prove unchanged branches preserve identity in `after`;
- deep-freeze published test state and run mutation suites;
- prove no public read can mutate engine-owned state.

### Transaction contracts

- invalid command: no new version, persistence, history, task, or notification;
- planner throw: same guarantee;
- stale/foreign/forged transaction: rejected without effects;
- persistence failure: no observer-visible in-memory publication;
- successful transaction: one version advance and one coherent notification;
- commit path does not invoke semantic planning helpers;
- undo/redo restores exact document values, including volatile results.

### Derived-runtime contracts

- installed formula plan describes the installed document;
- incremental recalculation equals a clean rebuild in development/tests;
- graph/dependent maps satisfy inverse invariants;
- Pivot runtime is associated with the correct document version;
- stale async results cannot publish.

### Structural-edit contracts

- formulas, names, tables, borders, CF/DV, merges, spills, Pivots, charts, and
  sheet objects plan from the same before coordinate space;
- unsupported partial-owner edits fail during preparation;
- command followed by undo restores the exact prior version;
- format export/import round trips preserve the committed document;
- seeded metamorphic and differential cases continue to pass.

### Performance contracts

- one-cell edits are not O(total populated cells);
- availability queries do not repeatedly clone or scan the full document;
- version history shares unchanged structure;
- export-only materialization cost does not leak into ordinary edits;
- large-document edit/recalc benchmarks do not regress beyond the agreed budget.

## Relationship to Known Risk-Assessment Findings

This refactor reduces several systemic risks but does not replace targeted fixes.

- The unescaped `!` composite-key defect was fixed directly in `88e726bd`; the
  architecture work must preserve its regression coverage.
- Duplicated graph/evaluation resolution should receive differential checks even
  before the refactor completes.
- Caller-supplied incremental correctness becomes planner-owned prepared runtime,
  reducing—but not automatically proving—correctness.
- Feature-wide access to mutable kernel state is structurally removed as
  published state and commit authority become private.
- Insert/delete planning asymmetry is resolved by the structural command
  compiler.
- Silent catches and bounded non-convergence require explicit development-mode
  failure/reporting policies.
- `JSON.stringify` key/equality fragility remains a targeted cleanup.

Architecture migration must not become an excuse to postpone reproduced defects
or cheap invariant checks.

## Explicit Non-Goals

The initial refactor does not include:

- CRDTs, multiplayer collaboration, or distributed transactions;
- a public plugin mutation API;
- exposing arbitrary `setState` or patch commit;
- changing browser clipboard, DOM focus, or app/session ownership;
- changing XLSX/OOXML/native-format feature semantics;
- serializing a universal command log;
- production deep-freezing of the entire document;
- retaining every performance cache in history;
- rewriting renderer/session architecture;
- adopting a persistent-data library without representative benchmarks.

Future untrusted plugins should operate across a worker/serialization boundary
and submit validated commands, not receive internal document or transaction
authority.

## Risks and Controls

### Performance regression

Control: choose the cell-storage substrate through measured prototypes; make
large-document edit and history budgets phase gates.

### Long-lived dual mutation architectures

Control: maintain a complete migration inventory, prohibit new legacy
`updateDocument` call sites, and delete old implementations family by family.

### False immutability through shared mutable branches

Control: separate published and draft types, test-freeze versions, assert old
snapshot stability, and lint mutable casts/writes.

### Generic framework swallowing feature semantics

Control: the transaction layer owns publication only. Command handlers and
structural participants retain explicit feature policies.

### Scope expansion through assessment

Control: assess each phase against its written exit criteria and record adjacent
findings separately unless they violate those criteria.

### Memory growth from history

Control: persistent structural sharing, bounded session history, memory
benchmarks, and later compaction only if measurements require it.

## Validation Baseline

Each implementation phase runs focused tests for the changed layer. Boundary-
touching milestones should also run:

```sh
npm --workspace @msheet/core run build
npm --workspace @msheet/core run test
npm --workspace @msheet/workbook run build
npm --workspace @msheet/workbook run test
npm --workspace @msheet/session run build
npm --workspace @msheet/session run test
npm --workspace @msheet/workbook-xlsx run test
npm --workspace @msheet/msheet-format run test
npm run check
git diff --check
```

Run the repo-local Bun.WebView range-mutation suites when session/app behavior
changes. Benchmark commands and acceptable thresholds must be recorded during
Phase 0 rather than inferred after implementation.

## Working Agreement

- Treat this as a phased architecture migration, not an invitation to rewrite
  unrelated layers.
- Complete implementation and validation for a phase before assessment.
- Only the root/orchestrating agent may use the `assess` skill; subagents must be
  explicitly told not to use it.
- Use fresh, relevant agents only for independent bounded work; do not reuse
  agents with noisy or unrelated context.
- Assessment findings outside a phase's contracts are recorded separately unless
  they demonstrate that the phase has not achieved its stated invariant.
- Do not claim document immutability while any migrated path can mutate an older
  published version through shared branches.

## Recommended Next Session

The next session should not immediately generalize the delete planner. Start
with Phase 0 and the performance-sensitive design decisions that make global
immutability credible:

1. map every mutation and direct write;
2. classify current document versus derived runtime ownership;
3. identify every consumer that depends on the current plain cell-record shape;
4. benchmark persistent/chunked cell-store candidates against real edit and
   recalc workloads;
5. specify the immutable-version and sealed-transaction contracts and their
   failing architecture tests.

Only then choose the Phase 1 storage substrate and begin implementation.

The remaining Immediate Safety Track items should be sequenced as separate,
bounded work before or alongside the migration. Do not silently fold all of
them into the Phase 0 investigation or postpone reproduced defects behind the
larger refactor.

Restart prompt:

> Read `docs/immutable-workbook-command-transaction-refactor.md` and the current
> workbook risk assessment. Execute Phase 0 as a bounded architecture and
> performance investigation: produce the complete mutation/ownership inventory,
> benchmark viable persistent cell-storage strategies, and specify failing
> immutable-version/transaction contract tests. Record the remaining Immediate
> Safety Track items as separate bounded scopes; do not absorb them into Phase 0
> or postpone them behind the refactor. Do not modify behavior beyond narrowly
> required benchmark/probe scaffolding, do not use the assess skill during
> implementation, and do not allow subagents to invoke assess.
