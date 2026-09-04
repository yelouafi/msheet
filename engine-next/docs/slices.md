# Engine Next Slice History

Status: historical, non-normative, append-only

This file is the concise chronological record of the design and implementation
slices that produced the current engine. Current behavior belongs only to
[`NORTH_STAR.md`](../NORTH_STAR.md), the routed
[`architecture`](architecture/README.md) documents, and the
[`delivery plan`](phases/delivery-plan.md).

These entries preserve why and when a slice landed without asking readers to
resolve a chain of historical documents. An entry never overrides the current
specification. When a later slice changes an earlier choice, append the new
outcome here and update the one normative owner. The immutable
[`decision archive`](decisions/README.md) retains deeper rationale, evidence,
and rejected alternatives when needed.

## Phase 0 — Constitution and scaffolding

<a id="slice-0001"></a>
### Slice 0001 — Canonical formula IR boundary

Date: 2026-08-24

Selected durable, versioned semantic formula IR as canonical meaning. Authored
source and placement-specific executable state remain outside canonical formula
identity. Later slices refined the parsed/stored boundary and removed retained
formula presentation.

<a id="slice-0002"></a>
### Slice 0002 — Rust kernel and Wasm boundary

Date: 2026-08-24

Selected a safe-Rust semantic kernel that publishes immutable workbook versions
through sealed transactions. A future Wasm adapter uses opaque validated handles
and coarse copied read models; JavaScript never observes canonical Rust memory.

<a id="slice-0003"></a>
### Slice 0003 — Unresolved formula symbol ownership

Date: 2026-08-24

Explored retained identities for unresolved symbols. Slices 0011 and 0012
replaced that design with rebuild-local bindings, durable broken explicit sheet
targets, and deliberately contextual lookup where spreadsheet semantics require
rebinding.

<a id="slice-0004"></a>
### Slice 0004 — Formula presentation preservation prototype

Date: 2026-08-24

Explored cell-owned lexical presentation beside semantic IR. Slice 0021 removed
that companion from canonical state in favor of deterministic on-demand
printing; lossless authored source remains a future adapter concern.

<a id="slice-0005"></a>
### Slice 0005 — Owned formula AST and occurrence identity

Date: 2026-08-24

Selected an owned generic AST whose nodes are distinct semantic occurrences with
dense formula-local IDs. Stored trees are not DAGs, and equivalent formulas do
not share mutable or placement-specific state.

<a id="slice-0006"></a>
### Slice 0006 — Prepared-formula overlay prototype

Date: 2026-08-24

Explored retaining placement-bound prepared formulas. Slice 0011 replaced the
overlay with rebuild-local reference occurrence tables so published formulas
remain ordinary placement-neutral canonical values.

## Phase 1 — Reference kernel

<a id="slice-0007"></a>
### Slice 0007 — Sheet lifecycle command vertical

Date: 2026-08-24

Added typed sheet add, rename, and delete commands through the sealed
prepare/publish spine. Stable `SheetId` identity survives presentation rename,
and the workbook retains at least one sheet.

<a id="slice-0008"></a>
### Slice 0008 — Sparse typed-literal cells

Date: 2026-08-25

Added sparse canonical literal cells, calculated values, atomic cell commands,
coalesced change reporting, and retained-version isolation.

<a id="slice-0009"></a>
### Slice 0009 — Reference-free canonical formulas

Date: 2026-08-25

Added semantic formula commands, arithmetic evaluation, deterministic formula
handling, batching, and retained-version coverage. Slices 0012 and 0021 later
settled the final entry and presentation boundaries.

<a id="slice-0010"></a>
### Slice 0010 — Direct-cell references and dependencies

Date: 2026-08-25

Added direct-cell references, full dependency rebuilding, deterministic
evaluation, cycle handling, and dependency queries. Later slices settled final
sheet and defined-name binding behavior.

<a id="slice-0011"></a>
### Slice 0011 — Minimal rebuild-local reference state

Date: 2026-08-25

Removed retained prepared-formula and unresolved-symbol runtime graphs.
Placement-specific resolution, dependency emission, and evaluation bindings now
exist only during one rebuild.

<a id="slice-0012"></a>
### Slice 0012 — Sheet-name resolution and lifecycle

Date: 2026-08-25

Separated immutable parsed input from stored formula meaning. Explicit sheet
names resolve once to stable identity or a durable broken target when the
formula command executes; current-sheet references remain contextual.

<a id="slice-0013"></a>
### Slice 0013 — Defined names and contextual resolution

Date: 2026-08-26

Added stable defined-name identities, workbook and worksheet scope, explicit
non-rebinding references, and live worksheet-first contextual lookup.

<a id="slice-0014"></a>
### Slice 0014 — Exact retained-version restoration

Date: 2026-08-26

Added runtime-bound restoration capabilities that reinstall exact retained
canonical, calculated, dependency, and epoch state. A monotonic publication
revision prevents ABA stale work, and identity high-water marks never rewind.

<a id="slice-0015"></a>
### Slice 0015 — Deterministic `RAND` vertical

Date: 2026-08-26

Added zero-argument `RAND`, explicit epoch randomness, stable function identity,
arity validation, and reproducible results. Its original global allocation
order was replaced by slice 0016.

<a id="slice-0016"></a>
### Slice 0016 — Occurrence-keyed randomness

Date: 2026-08-26

Replaced global random-stream allocation with lazy values keyed by epoch seed,
function domain, cell address, formula-local occurrence, and draw index.
Scheduling and unrelated formulas cannot shift an existing result.

<a id="slice-0017"></a>
### Slice 0017 — Initial atomic spill projection

Date: 2026-08-27

Established array anchors, atomic footprints, blockers, and derived spill
children. Its order-independent conflict policy was replaced by the
Excel-compatible incumbent policy in slice 0019.

<a id="slice-0018"></a>
### Slice 0018 — Reject nested batches

Date: 2026-08-27

Kept batches one level deep and rejected nested command trees at the typed
boundary. Rejected deep trees are dismantled iteratively, preserving stack
safety and one-rebuild batch semantics.

<a id="slice-0019"></a>
### Slice 0019 — Incumbent spill claims

Date: 2026-08-27

Replaced order-independent overlap failure with retained successful-claim
priority. Writes to an incumbent anchor or child invalidate that claim, clears
of untouched derived children are no-ops, and claim order is explicit retained
calculation input. The policy was established from repeatable Excel behavior and
frozen in focused projection tests.

## Phase 2 — Structural compiler

<a id="slice-0020"></a>
### Slice 0020 — Whole-row insertion

Date: 2026-08-27

Added normalized row insertion using one before-state transform for sparse
cells, formula placements and targets, defined names, and retained spill claims.
Ordered batches continue in post-insertion coordinates.

<a id="slice-0021"></a>
### Slice 0021 — Semantic-only formula cells

Date: 2026-08-28

Removed retained formula presentation from canonical cells and commands.
Formula text is now a deterministic pure read derived from stored meaning and
one exact workbook snapshot.

<a id="slice-0022"></a>
### Slice 0022 — Whole-row deletion and tombstones

Date: 2026-08-28

Added row deletion and payload-free `DeletedCell` states for once-valid formula
and defined-name targets removed by the edit. Tombstones never rebind; exact
undo restores the retained earlier version.

<a id="slice-0023"></a>
### Slice 0023 — Whole-column insertion

Date: 2026-08-28

Extended the fixed before-state insertion contract to columns while preserving
distinct command identity, reference-axis modes, defined names, and indivisible
spill footprints.

<a id="slice-0024"></a>
### Slice 0024 — Whole-column deletion

Date: 2026-08-28

Extended deletion, permanent target invalidation, and anchor-owned spill policy
to columns without collapsing row and column commands into a generic shift.

<a id="slice-0025"></a>
### Slice 0025 — Bounded insert cells down

Date: 2026-08-28

Added finite column-lane insertion with widened interval arithmetic,
placement/target-independent formula transformation, name projection, overflow
failure, and partial-spill rejection.

<a id="slice-0026"></a>
### Slice 0026 — Bounded insert cells right

Date: 2026-08-28

Added the row-lane horizontal insertion counterpart with the same fixed-transform
discipline and explicit command-specific geometry.

<a id="slice-0027"></a>
### Slice 0027 — Bounded delete cells up

Date: 2026-08-28

Added finite column-lane deletion, permanent target tombstones, anchor-owned
spill removal, and rejection when a surviving footprint would be split.

<a id="slice-0028"></a>
### Slice 0028 — Bounded delete cells left

Date: 2026-08-28

Added the row-lane horizontal deletion counterpart with matching permanent
target and spill-owner semantics.

<a id="slice-0029"></a>
### Slice 0029 — Range move

Date: 2026-08-29

Added same- and cross-sheet rectangular move with full before-state overlap,
canonical destination overwrite, source-following and destination-invalidating
targets, contextual-name freezing, and anchor-owned spill handling. The contract
was checked against Microsoft Excel desktop 16.111.3 on 2026-08-29 using native
cut/paste across ordinary, overlap, blank, reference, name, and spill cases.

<a id="slice-0030"></a>
### Slice 0030 — Range copy

Date: 2026-08-29

Added source-retaining range copy with relative formula rebasing, fixed external
targets, spill-owner handling, target-local name cloning, and explicit
use-destination or rename-copied conflict choices. Microsoft Excel desktop
16.111.3 compatibility probes on 2026-08-29 covered overlap, cross-sheet names,
references, blanks, and source/destination spills.

<a id="slice-0031"></a>
### Slice 0031 — Durable invalid-cell markers and Phase 2 exit review

Date: 2026-08-29

Added payload-free V1 `InvalidCell` for an already-invalid relative target whose
owner moves under meaning-preserving structural semantics. Raw invalid relative
encoding remains copy-rebasable; `InvalidCell` and `DeletedCell` never heal.
The exit review also preserved retained spill priority across pre-rebuild move
overlaps, completed raw-versus-durable copy/restoration fixtures, and guarded
the independent oracle from every production structural transform. Phase 2
passed after two consecutive fresh assessments and the complete verification
entrypoint.

## Cross-phase maintenance

<a id="slice-0032"></a>
### Slice 0032 — Current-spec documentation consolidation

Date: 2026-08-30

Consolidated the chronology of 31 long-form decision records into this single
append-only history. The master, five routed architecture owners, and delivery
plan now contain the complete current contract without requiring supersession
archaeology. The original records remain unchanged in the non-normative decision
archive for deeper consultation.

## Phase 3 — Formula surface migration

<a id="slice-0033"></a>
### Slice 0033 — Scalar function metadata and math vertical

Date: 2026-08-30

Introduced one stable dense registry that co-locates function identity, names,
exact arity, eager evaluation, scalar coercion/shape, return category,
volatility, declared reads, and implementation dispatch. Migrated `ABS`,
`SIGN`, `SQRT`, and strict two-argument
`ROUND` with audited Microsoft Support fixtures and an independent oracle.
Registry metadata stays borrowed and the active scalar family evaluates through
inline argument storage without per-cell heap allocation.
Function arguments now participate in reference resolution and dependency
rebuilding. A reproducible 10,000-formula structural benchmark records the
current full-rebuild/COW baseline without selecting a Phase 4 storage design.

<a id="slice-0034"></a>
### Slice 0034 — Optional arity and scalar integer/power family

Date: 2026-08-30

Extended the borrowed dense registry with inclusive arity and optional default
coercion, then migrated `INT`, `TRUNC`, `MOD`, and `POWER` from audited Microsoft
Support contracts. `TRUNC` accepts absent or explicitly omitted `num_digits`,
`MOD` preserves divisor-sign and division-by-zero behavior, and invalid or
overflowing `POWER` results publish `#NUM!`. Independent eager-oracle sequences
cover the new family. A release benchmark now measures five warmed full rebuilds
of 10,000 formulas across ten scalar function shapes; two recorded median
preparation times were 13,437 and 13,764 microseconds on the development host.

<a id="slice-0035"></a>
### Slice 0035 — Scalar exponential and logarithm family

Date: 2026-08-30

Migrated `PI`, `EXP`, `LN`, `LOG10`, and optional-base `LOG` from the audited
Microsoft Support contracts. The shared coercion layer now represents optional
numeric defaults; an absent or explicitly omitted `LOG` base becomes ten, and
the exact base-ten path shares `LOG10`'s numeric primitive. Non-positive
logarithm domains and exponential overflow publish `#NUM!`, while base one
publishes `#DIV/0!`. The independent eager oracle and generated formula
sequences cover the family. The expanded release baseline measures 10,000
formulas across sixteen scalar shapes; two recorded median recalculation
preparation times were 12,831 and 12,823 microseconds on the development host.

<a id="slice-0036"></a>
### Slice 0036 — Bounded range references and sparse `SUM`

Date: 2026-08-30

Added durable single-sheet bounded ranges as two inclusive absolute/relative
endpoint encodings, with rebuild-local normalization to one `CellRange`.
Canonical formulas and the dependency index retain geometry rather than
expanded cells or values. Scheduling discovers only contained formula cells,
and `SUM` streams populated values through a read-only reference boundary.
Whole-axis structural edits transform range intervals; fully covering lane
edits and fully contained moves remain rectangular, while partial intersections
reject atomically instead of silently inventing multi-area meaning. Focused
production contracts and an independent eager oracle cover sparse aggregation,
cycles, dependency descriptors, printing, validation, and structural policy.
Seeded mixed sequences independently transform range formulas through every
structural command and compare canonical, calculated, and dependency outcomes.
The release baseline retains 1,000 descriptors for 1,000 formulas over a
one-million-row range with 10,000 populated values; two warmed five-sample runs
recorded median full-rebuild times of 527,594 and 527,853 microseconds.

<a id="slice-0037"></a>
### Slice 0037 — Real-Excel function witness and compatibility corrections

Date: 2026-08-30

Recorded a provisional 44-case recalculation witness from Microsoft Excel
desktop 16.111.3 across the migrated scalar functions and bounded-reference
`SUM`. The witness corrected three contracts: zero to a negative power returns
`#DIV/0!`, an explicitly omitted `LOG` base is distinct from an absent base and
returns `#NUM!`, and zero-argument `SUM` returns zero. Scalar dispatch now
preserves absent versus explicitly omitted positions generically. Excel's
numeric-text coercion remains an explicit intentional divergence from the
locale-neutral engine policy. The run is provisional because Excel repaired
the generated, Open-XML-valid disposable workbook before calculation.

<a id="slice-0038"></a>
### Slice 0038 — Origin-sensitive aggregate family

Date: 2026-08-31

Extended the borrowed dense registry and streaming reference reader with
`COUNT`, `COUNTA`, `MIN`, `MAX`, and `AVERAGE`. One shared aggregate evaluator
retains direct-versus-referenced origin while consuming scalars, cells, and
bounded ranges, so each function can apply its own Boolean, text, blank, and
error rules without materializing range matrices. The independent oracle uses
the deliberately different eager strategy: it expands references, tags origin,
collects values, and then folds them. Focused contracts cover sparse ranges,
errors, empty text, no-numeric-candidate results, deterministic names, and
missing required arguments. Microsoft Support evidence fixes arity at 1–255;
a disposable Excel UI probe rejected the combined zero-argument workbook while
the otherwise identical one-argument control opened cleanly. Locale-sensitive
numeric-text translation remains an explicit divergence.

<a id="slice-0039"></a>
### Slice 0039 — Reference-form `INDEX` and exact traced dependencies

Date: 2026-08-31

Added the first bounded reference-returning function vertical. `INDEX` accepts
one direct cell/range source plus row and optional column selectors, returns an
opaque cell or range handle, and leaves dereferencing to its scalar or
reference-aware consumer. Explicit zero selects a whole row, column, or source;
computed arrays, multi-area sources, omitted required rows, and top-level
spilling remain outside the slice. Dependency rebuild seeds selector reads but
not the opaque source, evaluates while tracing only consumed selected
references, and repeats deterministic SCC scheduling until the exact graph
stabilizes. Focused contracts cover dynamic selector replacement and the false
cycle where a formula lies inside an unselected part of its source. A separate
bounded-selection oracle independently computes results and exact dependency
meaning for cell, row, column, whole-source, and error cases.

<a id="slice-0040"></a>
### Slice 0040 — Literal exact `MATCH` and `INDEX` composition

Date: 2026-08-31

Added a bounded lookup-selector vertical with explicit three-argument exact
mode. `MATCH` accepts a direct cell or one-dimensional bounded range, compares
same-type values with case-insensitive locale-neutral text equality, returns the
first one-based position, and counts absent sparse positions without treating
them as exact-match candidates. Its entire lookup range remains a semantic
descriptor dependency even after an early match. Composing it with
reference-form `INDEX` therefore retains the
lookup value and full lookup vector while dynamically replacing only the exact
selected value dependency. Focused contracts cover vertical and horizontal
vectors, duplicates, blanks, `#N/A`, unsupported modes/shapes, exact arity,
composition, dependency replacement, and lookup-range cycles. A separate eager
positional oracle computes values and dependency meaning independently.
Omitted/default and approximate modes, wildcard matching, computed arrays, and
locale-sensitive comparison remain outside the slice. A subsequent 25-case
Excel witness corrected blank matching and established that fractional modes
must not be truncated into the supported exact mode.

<a id="slice-0041"></a>
### Slice 0041 — Wildcard exact `MATCH`

Date: 2026-08-31

Extended exact-mode text lookup with case-insensitive `*` and `?` wildcards and
`~` escaping for `*`, `?`, and `~`. Production compiles each lookup pattern
once, reuses candidate storage, and uses non-recursive greedy matching. The
independent oracle instead uses dynamic programming. Focused contracts cover
wildcard width, zero-length matches, escaped metacharacters, escaped tilde, and
the distinction between absent blanks and empty text. The complete lookup
vector remains a semantic dependency. The existing Excel witness now anchors
the four wildcard and escape cases; approximate/default modes, two-dimensional
sources, computed arrays, and locale-sensitive comparison remain deferred.

<a id="slice-0042"></a>
### Slice 0042 — Stable table and structured-reference foundation

Date: 2026-08-31

Added the first bounded table vertical before continuing broad function
migration. Canonical state now owns non-overlapping header-plus-data table
footprints, workbook-wide table names, stable table/column identities, and
create, rename, row-only resize, and delete commands. `Table[Column]` binds to a
stable data-column identity while `[@Column]` binds contextually from a formula
inside the data body; rebuild resolves both through the existing range/cell
reader and dependency contracts. Rename changes printed text without rebinding,
resize changes the bounded range without rewriting formula IR, and deletion
leaves old formulas durably invalid. Slice 0044 supersedes that temporary
deletion policy with an explicit convert-to-range rewrite.

Structural edits translate a table only when the complete footprint moves by
one uniform offset. Footprint splits, implicit table-column insertion/deletion,
and intersecting range move/copy are typed unsupported cases. Focused workbook
contracts and an independent eager model cover identity continuity,
calculation, dependency meaning, structural translation, and rejection. Full
table behavior—header synchronization, computed columns, totals, filters,
styles, richer selectors, and file-format mapping—remains deferred.

<a id="slice-0043"></a>
### Slice 0043 — Real-Excel table-foundation witness

Date: 2026-08-31

Recorded a focused 25-case witness from Microsoft Excel 16.111.3 using native
tables in disposable unsaved workbooks driven through AppleScript. Data-column
and current-row boundaries, stable formula meaning across table/column rename,
row-only expansion/shrink, the empty-table placeholder, and uniform structural
translation align with the initial model. Excel also rejected partial
single-cell insertion inside a table.

The witness exposes two foundation gaps for the next slice. Editing a header
cell synchronizes table-column metadata and rewrites dependent formulas, while
converting a table to a range freezes structured references as ordinary final
cell ranges. Slice 0044 implements both rewrites. Whole
worksheet-row/column edits inside a table and ordinary copy/move to or from data
cells are recorded as deferred evidence for later explicit table-aware command
policies.

<a id="slice-0044"></a>
### Slice 0044 — Table header invariant and convert-to-range rewrite

Date: 2026-09-01

Made the table header cell and its stable column metadata one atomic canonical
invariant. Table creation and explicit column rename write literal header cells.
Direct literal edits update column metadata; blanks generate `ColumnN`, duplicate
names gain the first available numeric suffix, and non-text scalar headers are
stored as text. Formula entry into a header is rejected as a typed preparation
error, including inside a batch, so a failed command cannot publish a half-
synchronized table.

Deleting table metadata now freezes every bound full-column reference to the
final explicit worksheet range and every current-row reference to the final
explicit worksheet cell. Grid content and calculated results remain intact,
formula occurrence identity is preserved, and retained workbook versions keep
their original structured formulas. A separate eager oracle implements the
normalization and rewrite independently. Focused workbook contracts cover
creation, both rename paths, blank/duplicate/numeric headers, failed-batch
atomicity, deletion, calculation/dependency continuity, and retained-version
isolation. A Microsoft Excel 16.112.2 edge witness records the corresponding
observable behavior.

<a id="slice-0045"></a>
### Slice 0045 — Before-state table structural planner

Date: 2026-09-01

Split header synchronization and structural policy out of the canonical table
model, then introduced a detached `TableEditPlan` derived from the same
immutable before-state as the generic worksheet transform. Applying a plan
replaces complete table values and writes generated headers only after cells,
formulas, names, and spill claims have projected, so no participant observes a
partially edited table.

Whole-row insertion inside a data body expands its positional rows; contained
deletion shrinks them while preserving at least one data row. Whole-column
insertion allocates fresh stable column identities and unique `ColumnN` headers.
Contained deletion removes the selected identities, makes formulas bound to
them durably `#REF!`, and leaves surviving column references attached to their
original identities. Complete-owner translations remain supported. Header-
crossing edits, complete data-row/column removal, partial cell shifts inside a
table, and intersecting range copy/move remain typed rejections.

Focused black-box contracts cover row-relative formulas, generated headers,
identity continuity/removal, calculation, rejection atomicity, and retained
versions. The eager oracle performs its own absolute-interval projection and
identity allocation. The four corresponding Excel 16.111.3 witness cases are
now marked as matching the implemented contract.

<a id="slice-0046"></a>
### Slice 0046 — Bounded table data-cell range transfer

Date: 2026-09-02

Replaced the broad table-intersection rejection for range copy/move with a
bounded data-body policy. A source or destination rectangle may intersect a
table only when the complete rectangle is contained in that table's data body.
The existing ordinary transfer then owns values, formulas, destination
overwrite, source clearing for move, formula rebasing, spills, names, batches,
and change reporting; table identity, column identity, spelling, headers, and
geometry remain unchanged. Header-touching and boundary-crossing rectangles
still fail atomically with `StructuralEditTouchesTable`.

Focused black-box contracts cover the four Excel-observed directions, formula
transfer, metadata preservation, retained-version isolation, exact restoration,
and failed-batch atomicity. The eager oracle applies an independent rectangle-
containment rule before its own copy/move implementation and compares canonical
cells, calculation, command results, and tables. The four data-cell transfer
rows in the Excel 16.111.3 witness are now marked as matching, completing the
bounded table-foundation interoperability slice.
