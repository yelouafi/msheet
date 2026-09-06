# Workbook runtime replacement

Status: implementation in progress; not a production replacement yet.

The package now exposes a development semantic facade through
`createWorkbookRuntime`; public exposure does not imply feature or migration parity.

Scope: replace the current workbook execution model and migrate its consumers
end to end. `engine-next` is excluded. The parallel package is
`@msheet/workbook-runtime`. It must not depend on the old workbook package.
Existing independent domain algorithms may be reused or extracted.

## Decisions

- Published versions are owned, deeply immutable data. Old reads remain valid
  across success, rejection, undo and asynchronous publication.
- A version includes authored document data and its matching prepared semantic
  results. Settings and custom colors are part of the durable aggregate.
- The public mutation interface consists of semantic commands, never generic
  state replacement, mutation callbacks, preparation handles or recalc flags.
- Only the command coordinator receives the internal version store. Feature
  contracts expose narrow queries and scoped operations, never a mutable kernel
  context or a general transaction object granting access to all stores.
- Preparation performs semantic work on detached state. Publication only checks
  provenance/base identity and installs one version. Rejection discards work.
- Public command dispatch queues observer-triggered commands after publication.
  The internal publisher rejects reentrant publication as a defense in depth.
- Session owns the history timeline and uses reversible commits from workbook.
  Restoration is exact, without rerunning formula or pivot semantics.
- Persistence is a host consumer of immutable committed versions. Save errors
  are save errors; they do not retroactively reject workbook commands.
- Async work carries its input version and cannot publish stale results.
- Actual writes generate changes used for history and invalidation. Explicit
  semantic dependencies supplement these changes, not duplicate write lists.

## Completion gates (all required)

- [ ] Complete authored-state schema and matching semantic runtime, with domain
  validation, import ownership, numeric values and formula extension ownership.
- [ ] Stable versions; atomic commit; stale/foreign/reused plan rejection;
  observer isolation; public reentrant command queue; no partial notifications.
- [ ] Scoped feature capabilities and transaction composition; exact write
  effects; incremental derivation equivalent to rebuilding from authored state.
- [ ] Cells, formulas/recalculation/spills, formats/borders, validation,
  conditional formats, merges, sheet metadata/structure, names and settings.
- [ ] Tables, calculated columns, totals, sorting, filters and outline groups.
- [ ] Copy/cut/paste/fill/structural transfers preserving every applicable owner
  and reference, including comments, hyperlinks and sheet objects.
- [ ] Charts, pivots, slicers/timelines, async computation and refresh lifecycle.
- [ ] Exact undo/redo, stale-history rejection and async history integration.
- [ ] Session/renderer/app migration and host persistence failure handling.
- [ ] Native and XLSX adapter migration with full existing supported behavior.
- [ ] Existing semantic tests ported; construction/command parity, differential,
  metamorphic and seeded tests; injected failures at preparation boundaries.
- [ ] Full builds, boundary checks, tests, representative UI smoke checks and
  scale/performance benchmarks. No legacy kernel behind a compatibility facade.
- [ ] Retire old workbook implementation after consumer and behavior parity.

## Current implementation status

The private replacement package exposes a development factory with immutable
snapshots, command execution, opaque history restoration, and commit subscriptions.
Internal storage and preparation capabilities remain inaccessible through that API.
It supports blank construction, format-neutral document export and validated public
document loading. Feature parity and production consumer migration remain unfinished.

Verification currently covers 1903 runtime tests and both runtime TypeScript checks.

The following implementation milestones are chronological; later entries supersede
earlier milestone limitations. The completion gates above remain authoritative.

The document-loading participants now strictly decode persisted range filters,
including region identities, header/totals flags, criteria and sort metadata. They
reject unordered/out-of-grid ranges, unknown variant fields, invalid columns,
sparse/accessor-backed lists and resource exhaustion. Filter visibility remains a
separate reconstruction responsibility. These participants do not yet constitute a
complete document loader: remaining owner payloads, cross-owner validation and
calculation reconstruction must be assembled before exposing loading publicly.

Persisted data-validation rules now have a strict decoder covering boolean, list,
numeric and custom-formula conditions, messages and checkbox presentation. Formula
anchors and implicit anchors survive unchanged, including anchors outside current
coverage after sorting. Literal list order/duplicates/text, source ranges and
explicit deleted-source markers are retained. Conflicting deprecated list aliases,
invalid variants, duplicate IDs, accessors and resource exhaustion reject. Live
range/named-source resolution still belongs to whole-document validation.

Conditional-format document decoding now covers every condition family and saved
rule metadata. It preserves priority ties in storage order, formula anchors (or
absence), explicit visual flags, formula operands and scope-only Pivot rules.
Unlike authoring normalization, it does not reorder operands or reparse formulas.
Strict variant validation rejects unknown fields, invalid thresholds/colors,
duplicate rule IDs, derived cell formats, accessors and exhausted coverage budgets.
Exported rules across all condition families round-trip through JSON decoding.
Pivot ownership and concrete coverage verification remain whole-document work.

Worksheet protection decoding now requires complete boolean permissions and exact
access-policy variants. Legacy/modern verifier metadata and editable ranges are
owned and preserved; invalid verifiers reject instead of disappearing or making
ranges open. Tests cover normalized-policy JSON round trips, every permission,
Unicode-equivalent duplicate names, malformed access/ranges, nested getters and
resource exhaustion.

Print-settings decoding now covers presets/custom paper and margins, all scaling
modes, print areas, manual breaks, repeated titles and header/footer fields. Saved
values are validated without clamping dimensions or truncating text. Tests cover
full normalized-settings JSON round trips, exact optional metadata, malformed
variants, ownership, getters and sparse allocation bounds. All worksheet payloads
now have individual decoders. Private root-level worksheet composition runs them
under one shared budget, returns owned authored sheets only after all payloads
succeed, restores border precedence above all sheets, and enforces sheet-wide
comment counts. Features cannot import the composition module. Tests cover actual
multi-sheet exports, every optional field, late-sheet rejection, shared resource
limits, and comment counts across cells and sheets. Cross-owner validation and
calculation reconstruction remain outstanding before public loading.

Workbook metadata decoding now validates complete semantic settings using shared
command validation, positive safe default-grid dimensions, and ordered bounded
custom colors without duplicate dropping. Retained calculation timestamps and
32-bit random seeds have a separate strict decoder that does not acquire host
clock/random inputs. Exported metadata/evaluation JSON round trips, invalid fields,
ownership and resource bounds are tested. Named owners, tables, Pivot metadata and
retained results still need whole-document composition and relationship checks.

Defined-name decoding now validates canonical storage keys, worksheet scope and
live target grids while preserving omitted workbook scope, formula bases, comments,
deleted-reference markers and Pivot result identities. Exported local/global names
round-trip without changing shadowing or relative formulas. Invalid scopes/keys,
unknown fields, getters and allocation exhaustion reject. Name/table collisions
and Pivot ownership remain checks against their complete decoded catalogs.

Table-column decoding now preserves table-local stable IDs, ordered indexes,
calculated formulas, absolute-row overrides and totals. It rejects duplicate IDs
or names, width/index mismatch, overrides outside the validated data body, malformed
formula/total fields and accessor-backed data. A command-driven export round trip
covers a calculated column, subsequent cell override and custom total together.
Table catalog decoding now composes geometry, complete style flags, columns and
filter/sort metadata against existing worksheet grids and defined-name identities.
It rejects namespace conflicts, malformed table owners, table overlaps and merge
collisions under a shared comparison budget. Same coordinates on distinct sheets
and table-local repeated column IDs remain valid. A command-driven export test
covers formulas, visible totals and table filters together. Pivot/spill placement
and materialized header/formula/total agreement remain whole-document checks.

Pivot source catalog decoding now handles range/table/explicit-region definitions
without cell readers. Revisions, refresh policies, stable field order, empty bodies
and headerless regions are retained. Sheet/table ownership, range widths, schema
uniqueness and exact variant fields are validated under allocation budgets. A real
manual-Pivot export test keeps its older retained source result after authored cells
change. Pivot definitions/results and their full relationship validation remain
unfinished; decoding source metadata does not refresh or rebuild calculations.

Persisted Pivot measure decoding now covers every aggregation and value-calculation
variant, preserving omitted versus explicit normal mode, format strings and typed
base-item values. Duplicate identities/captions, unknown variant fields, malformed
base items and accessor-backed lists reject. Tests cover all modes, stored numeric
and error items, ownership and resource bounds. Full definition assembly must still
validate source/base-field relationships, axes, filters, grouping and presentation.

Pivot filter decoding now preserves report/axis/slicer ownership, typed member
selections, label operators, numeric bounds and ranks. It rejects duplicate IDs,
malformed variants, missing slicer identity, invalid second thresholds, raw numeric
values, getters and resource exhaustion. Complete-definition field/measure links
and slicer-object ownership still require validation after catalog assembly.

Grouping decoding now preserves supported date hierarchies, numeric interval
precision and typed manual membership, rejecting competing groups and repeated
members using the shared Pivot value-key semantics. Complete saved-definition
assembly composes measures, filters and grouping with explicit axes, collapsed
members, subtotals, sorting, totals/layout flags and style. It requires normalized
fields instead of silently supplying authoring defaults. Tests cover all grouping
families, presentation ownership, malformed definitions and an actual Pivot export.
Source-dependent grouping/axis/measure validation and retained-result reconstruction
remain outstanding before these decoded definitions can be published.

Pivot catalog decoding now composes complete saved definitions with stable IDs,
unique names, source links and in-grid destination anchors. Multiple Pivots may
retain a shared source. Tests include a command-created catalog JSON round trip,
nested ownership, missing sources/sheets, malformed anchors, duplicate names and
late definition budget failures. Retained result/layout decoding must still prove
source coherence, extents, placement collisions and derived ownership before load.

Retained Pivot record decoding now validates dense schema coverage and exact
captured source-row correspondence, with allocation reserved before decoding and
cell-read budgets shared across records. Missing/extra fields, displaced rows,
accessors and raw numeric payloads reject instead of becoming blank or reordered.
A real manual-Pivot test decodes the saved older records after source cells change.
Retained original-source field decoding now preserves IDs, names, temporal kinds,
format text and source-column order while rejecting duplicate ownership and derived
grouping metadata. Tests include a live-source export round trip, all captured field
kinds, immutable ownership, malformed fields, getters and allocation limits.
Retained snapshot assembly now cross-validates historical source metadata, original
field schema, source rows and records without current worksheet/table readers.
Range/region geometry must agree with captured metadata; table captures retain
contiguous column ownership even after their table retires. Record values must
agree with the saved field kinds. Tests cover an actual manual-Pivot capture after
new edits, retired table owners, empty/headerless regions, inconsistent geometry,
field/type conflicts, ownership and budgets. Result/layout reconstruction and
current-owner/source-revision compatibility remain unfinished.

Retained Pivot hierarchy decoding now uses iterative postorder traversal with
axis-depth, member-ID and parent/sibling count checks. Nodes are sealed bottom-up,
so deeply nested saved trees do not require recursive traversal through unowned
children. Tests cover a computed two-level hierarchy, 2,000 nested levels, typed
values, zero-record members, cycles/getters and resource exhaustion. Canonical
member-key derivation and result/layout cross-references remain assembly checks.

Retained result-cell decoding now resolves each semantic member path against its
owned hierarchy, checks field/key/value agreement, validates measure ownership and
ordered record counts, and rejects duplicate semantic cells. Computed result and
group-aggregate cells round-trip through decoding; tampered paths, values, measures
and counts reject. Aggregate correctness, complete result coverage, canonical
member-key derivation and layout consistency remain reconstruction checks.

Complete retained result assembly now connects measures to the saved effective
definition and source counts to the retained capture, then decodes both hierarchies,
ordinary cells and group aggregates under one budget. Computed plain and rank-filtered
results round-trip; count/measure mismatches and late group-cell corruption reject.
This establishes structural result consistency, not aggregate correctness or full
coverage. A saved-layout validator now compares untrusted presentation data against
an independently derived owned layout, rejecting changed dimensions, offsets,
roles, values, expansion metadata, unexpected fields, accessors and sparse arrays.
Comparison is iterative and budgeted; only the derived layout is retained. Tests
cover compact, outline and tabular modes plus tampering and resource exhaustion.
The retained-output decoder now invokes this layout validation after assembling
the decoded effective fields, definition and result.

Effective-field decoding now preserves original and derived grouping schemas,
including shared source columns/names, locale-specific month labels, numeric
intervals and manual group identities. Unlike captured source schemas, effective
schemas require unique IDs but may share source columns and display names. Tests
round-trip computed date/numeric/manual grouping output and reject malformed
metadata, duplicate IDs, getters and resource exhaustion. Relationships to captured
source fields and effective definitions remain retained-output assembly checks.

Retained Pivot reconstruction now verifies derived data against an independent
calculation from the retained source records. Calculated results also retain their
original normalized authoring definition and semantic locale: records alone cannot
reproduce locale-sensitive filtering/sorting or recover materialized groupings.
The private decoder strictly reads those inputs, recomputes the complete output,
and iteratively compares the saved effective definition, fields, source members,
member trees, aggregates and layout under the shared budget. Only reconstructed
owned output survives. This supersedes the structural-only output assembly above;
its separate structural decoders are no longer on the reconstruction path.

Tests preserve older manual captures after source edits and French grouped month
labels, and distinguish Turkish from English label filtering. Forged aggregates
reject even with matching forged layouts; altered member catalogs, missing cells,
changed captured values, invalid input metadata and accessors also reject. The
new development document contract requires the retained definition and locale;
loading does not guess missing historical inputs from current workbook settings.
The calculation-catalog decoder now requires exactly one result per authored
Pivot, verifies its original definition against its owner, and checks source
metadata at equal revisions. Automatic results must match the current source
revision and semantic locale; older manual captures remain valid. Tests cover
shared sources, missing/orphaned results, altered definitions, stale automatic
results, hidden source metadata changes, accessors and budget exhaustion after a
first owner succeeds. Agreement with reconstructed worksheet source records
and whole-document composition remain required before public loading.

Document Pivot placement now reuses command collision semantics across all final
sibling destinations, rejecting source/merge/table/Pivot/content/spill overlaps.
Unlike authoring, loading requires nonempty footprints to fit the saved grid and
never grows it. Empty footprints and formatted authored blanks remain valid.
Collision traversal accepts a shared read budget. Tests include simultaneous
placements, out-of-grid results, missing owners, sparse cells and crossing spills;
an exported workbook composes sheet, source, owner, calculation and cell decoders
before successful placement validation.

Private document Pivot reconstruction now composes calculation validation,
placement checks, generated projections and source-record agreement. It builds
all generated providers before reading sources, allowing downstream Pivots to
read upstream generated values. Captures are shared by source ID. Automatic and
same-revision manual captures must agree with decoded worksheet values; older
manual captures deliberately remain historical. Tests reconstruct a chained
Pivot pair, reject changed source values, preserve stale manual providers and
verify budget failure returns no partial result. Features cannot import this
composition module, enforced by the boundary checker. Formula/cache reconstruction
and dependency-cycle validation remain necessary before publication.

Formula calculation now retains sparse per-formula evaluation inputs separately
from the latest workbook evaluation stamp. A metadata-only commit can advance the
workbook stamp while leaving an older RAND/NOW result intact, so the latter cannot
be replayed using the newest stamp. Evaluation records change only when the formula
actually evaluates, are removed with formula/sheet ownership, survive exact history
restoration and export as logical coordinate records. Tests cover reproducible RAND
inputs, retained RAND/NOW stamps across metadata commits, explicit recalculation,
undo and deletion. The workbook-wide stamp still serves derived reads such as
conditional formatting.

Per-sheet evaluation-record decoding now requires exact authored formula coverage,
rejecting missing/orphaned records, duplicates, malformed inputs and accessors.
Private formula reconstruction compiles authored cells from an empty program/index
state, then uses retained per-formula time and random streams while rebuilding
results, spills, dependencies and reverse indexes. Ordinary full recalculation
alone was insufficient because it expects already compiled programs. Replay tests
cover RAND/NOW, arrays, dependent formulas, invalid expressions, arithmetic errors
and cycles, prohibit ambient randomness and reject missing retained inputs. The
boundary checker prevents feature access to this reconstruction coordinator.
Formula reconstruction now compares rebuilt results with saved logical cell
caches, requiring complete formula/spill coverage and rejecting changed values,
extra results and implicit grid growth. Literal caches remain optional because
their canonical values already belong to authored cells; present caches must agree.
The reconstructed dependency graph also rejects automatic Pivot cycles, including
a tested numeric fixed point whose saved and rebuilt values agree. Formula-only
cycles retain their spreadsheet error results, and manual historical providers
remain outside automatic-refresh dependencies. Tests cover missing/tampered spill
cells, optional literal caches, grid limits and the combined formula/Pivot cycle.
Saved filtered-row catalogs now decode with exact sheet coverage, bounded row
indices and true-only exclusion entries, separately from authored hidden rows.
Private visibility reconstruction derives filters from reconstructed values,
Pivot providers and effective conditional/table formatting using the captured
workbook evaluation inputs. The saved exclusion map must already be a fixed point;
loading never silently settles it to different results. Tests compose formula
replay with SUBTOTAL-sensitive filtering, reject forged visibility on both paths,
and verify conditional-color filtering, ownership and budget failures.
Remaining document owners, cross-owner invariants and assembling these independent
reconstruction participants into the public loader remain open.

A private result-reconstruction coordinator now assembles the complete calculation
from validated authored owners and raw saved results. It requires exact sheet
catalogs, decodes cells/evaluation inputs/visibility, reconstructs Pivot providers,
checks authored/spill/generated ownership, replays formulas, validates caches and
automatic dependency cycles, and verifies the visibility fixed point before
returning one owned candidate. It shares a single budget and never constructs or
publishes a runtime. Integration tests cover an exported RAND/SUBTOTAL/filter/Pivot
workbook, missing catalogs, late cross-part corruption, getters, ownership, budgets
and empty workbooks. This completes result-participant composition, not full loading:
authored sheet objects, remaining cross-owner invariants, identity restoration and
the public construction contract still need implementation and validation.

Private identity restoration now derives generated-ID cursors from validated
owners, table columns, rules, objects and retained Pivot captures, including
historical source/sheet/table identities. Pivot and Pivot-source IDs share one
cursor. Noncanonical imported IDs remain distinct; unsafe/high numeric suffixes
saturate to the exhausted safe-integer cursor instead of wrapping. Border ordering
uses the maximum already established by sheet decoding. Tests cover subsequent
sheet creation, sparse IDs, imported column IDs, retained historical sources,
canonical parsing, exhaustion and budget failure. This cannot recover IDs deleted
without any retained reference; integrating the cursor derivation into the complete
authored-document loader remains necessary.

Sheet-object header decoding now checks catalog/owner identity, supported kinds,
nonblank names, safe nonnegative stacking order, in-grid anchors, signed integer
offsets and dimensions of at least 24 units. It preserves stored text/geometry,
permits equal stacking orders and rejects mixed payload kinds/accessors without
invoking caller code. Payloads are not retained by the header decoder; dedicated
chart, image and slicer decoders remain required. Legacy objects use sheet-object-
IDs, so identity restoration now reserves that prefix as well as object-. Tests
cover geometry, ownership, immutable output, exhausted budgets and legacy cursors.

Slicer payload decoding now validates source fields, nonempty unique compatible
Pivot connections, list/timeline presentation and timeline levels. It preserves
connection order, absent versus empty selection and retained selected member keys
without requiring those members to remain in current source data. Unknown fields,
duplicate keys, sparse/accessor lists and resource exhaustion reject. Connection
metadata receives only explicit source-field/Pivot ownership catalogs. Verifying
slicer-owned filters and integrating object payloads into full loading remain open.

Image payload decoding now enforces the supported PNG/JPEG/GIF media-type labels,
canonical nonempty base64 (including padding bits), and optional string metadata.
It preserves the opaque byte envelope without pixel decoding, host codecs or
fetches. Byte-retention and scan budgets are reserved before validation. Tests
cover padding variants, malformed/data-URL encodings, metadata ownership, getters
and resource limits. This validates the durable envelope, not image bitstream
correctness; full sheet-object composition still needs chart payload decoding.

Chart source decoding now validates ordered in-grid range references, table
ownership/column membership, orientation and optional totals metadata. Named
sources resolve with worksheet precedence and reject formula/deleted targets.
Ordinary charts retain unresolved Pivot-result sources; PivotCharts require a
live Pivot owner. Table column order, repeated columns and explicit empty lists
survive unchanged. Tests cover these distinctions, scoped-name precedence,
geometry, variant fields, accessors and resource budgets. Series and chart
presentation payloads still require decoding before object composition.

Chart style decoding now covers fills, lines, markers, series/text/area styles and
palettes with exact optional-field schemas. It preserves fractional positive sizes,
explicit booleans, transparency endpoints, text and repeated palette colors while
rejecting invalid variants and nested accessors. Series decoding composes those
styles with source indexes, axis groups, chart-type overrides, semantic keys,
cell labels and value/x-value/bubble-size ranges. Authored series order and empty
specifications survive without defaults. Tests cover every marker/dash/chart type,
reference ownership, malformed nested metadata and shared budgets. Axis, legend,
title/data-label metadata and complete chart/object assembly remain unfinished.

Complete chart payload decoding now composes source, series and style decoders
with all axis/title/legend/data-label/data-visibility settings. Optional-field
schemas are checked against the domain types. It preserves explicit false flags,
text, empty specs, finite bounds and supported fractional intervals, rejecting
invalid rotation/logarithm/interval values rather than clamping them. PivotChart
sources are mandatory and must resolve to a live Pivot. Whole-payload tests cover
rich scatter metadata, references, unsupported variants, accessors, sparse lists,
resource limits and unresolved ordinary Pivot sources. Sheet-object composition
and remaining workbook-wide reference invariants are the next loading work.

Private sheet-object loading now composes header, chart, image and slicer decoding
into one owned catalog under a shared budget. Slicer fields resolve from decoded
range, region or table source metadata; loading does not recapture cells or refresh
retained Pivot results. Mixed-object tests cover payload ownership, invalid links,
accessors, late failure isolation and shared resource limits. The composition is
excluded from feature imports. Public loading remains outstanding.

Private authored-document assembly now decodes complete metadata, sheets, names,
tables, Pivot sources/owners and sheet objects in dependency order under one
budget. It returns an owned authored aggregate and the restored border cursor;
features receive only explicit catalog dependencies. Integration tests reconstruct
an exported workbook with tables, names, formulas, a volatile result and a manual
Pivot from this decoded aggregate, then compare the complete re-export. That test
exposed and fixed synthesized frozen-pane defaults; absent worksheet presentation
fields now remain absent while explicit defaults survive. Missing catalogs,
cross-catalog ownership corruption, accessors and exhausted budgets reject.
This remains a private decoding stage, not authorization to publish: retained
identity reservation, remaining semantic consistency checks and public loading
still need integration.

Authored loading now verifies slicer/filter coherence before returning its private
aggregate. Every selected slicer requires one matching include filter on each
connected Pivot; orphaned filters, wrong fields/owners, duplicate filter values,
missing connections and differing selected value identities reject. An absent
selection requires no slicer filter, while an explicit empty selection requires
an empty include filter. Comparison uses retained filter values, so retired
members remain representable without reading or refreshing current sources.
This is deliberately stricter than legacy loading, which could accept divergent
displayed selections and calculation filters; no silent repair is performed.
Focused tests cover independent connected Pivots and resource limits, with an
authored-loader integration regression for the missing-filter case.

Result reconstruction now checks Pivot-backed names and conditional-format scopes
against independently reconstructed retained layouts before formula replay can
synchronize their materialized references. Missing owners, wrong-sheet scopes,
divergent named rectangles and forged conditional-format coverage reject. Removed
measures retain rules only with empty coverage; an empty Pivot result preserves
its last named rectangle, matching the existing consumer lifecycle. Integration
tests cover manual results after source edits, corrupt consumers and resource
limits. Public loading and downstream migration remain incomplete.

Pivot-backed names now have an explicit `name.setPivotResult` command. The
command resolves the retained result rectangle and applies ordinary name/scope
validation; an empty result cannot create a new name. Calculation preparation
synchronizes existing Pivot-backed names before formula resolution, following
refreshes and moves, retaining the last rectangle for empty results, and removing
names with deleted Pivot owners. Changed names trigger formula reevaluation within
the same private candidate. A narrow feature participant owns no workbook or
publication capability and copies the name catalog only on change. Command tests
cover manual/automatic refresh, dependent formula observations at publication,
cross-sheet movement, Pivot/report-sheet deletion, scope validation, explicit
detachment through range editing, failed batches and exact undo/redo. Document
consumer tests now use the real creation command rather than injected metadata.

Authored loading now verifies table header cells against their column names and
calculated-column cells against the correctly translated column formula. Missing
or divergent materializations reject unless a body row has an explicit override.
Overrides preserve literal edits, custom formulas and cleared cells. The checks
are read-only and charge body traversal/translation against the shared loading
budget. Integration tests use real table commands and corrupted exports.

Runtime-owned authored tables now record direct totals-cell edits as a column's
`totalOverride`, containing owned authored content. The configured aggregate or
custom formula remains available underneath; explicitly setting a total definition
clears the override even if that definition is unchanged. Overrides survive row
resizing and hiding/showing totals, including explicit clears, and formula rewrites
update retained override formulas alongside visible cells. The format-neutral
document and public snapshots expose this metadata without changing core table
types or adding a mutable feature context. Loading decodes override content and
rejects visible totals that disagree with their definition or override. Tests cover
text/number/formula/empty overrides, retained hidden state, reference renames,
explicit resets, exact history, failed batches and forged documents. Format
adapter migration must preserve or explicitly map this new authored field.

A private `prepareWorkbookDocument` path now composes authored decoding, retained
result reconstruction and allocator restoration under one host-selected budget
and formula registry. Historical Pivot captures are validated before their IDs
reserve allocator cursors; no placeholder identities are needed during loading.
Malformed documents and calculation-limit failures return explicit rejections.
Tests compare complete re-exports, execute subsequent commands through a fresh
coordinator, exercise its history, reserve a historical-only sheet ID, and reject
late corruption/accessors without changing the source runtime. This prepares
owned state only: public construction from documents, remaining reference/lifecycle
validation and adapter migration are still completion gates.

Explicit data-validation list ranges now require a live target worksheet with
in-grid endpoints unless they carry the existing deleted-range tombstone. Sheet
deletion marks dependent validation sources broken in the same private command,
preserving the authored rule and source identity. Tests cover reload after deletion,
exact history, missing/out-of-grid references, endpoint-order preservation and
resource limits. Named validation sources remain resolvable at use time, so missing
names are representable. Hyperlinks are inert authored navigation data and may
retain unresolved names/sheets or safe logical addresses beyond the current grid;
loading does not navigate, fetch or invent target owners.

Public `loadWorkbookRuntime` now exposes validated document construction through
the same frozen four-method facade as blank creation. A successful load returns a
new runtime only after complete private preparation; invalid documents or budget
exhaustion return frozen rejections without a runtime. Host function packs, limits
and observer callbacks remain outside persisted data. Each loaded runtime starts
with fresh local history and rejects handles from the source runtime. Public tests
cover exact retained formula/manual-Pivot values, detached input ownership,
subsequent identity allocation, observer failure isolation, undo/redo, malformed
documents/accessors and loading budgets. Existing format adapters and application
consumers still use the legacy engine; their migration and remaining command
parity are not implied by this construction API.

The native format package now exposes `@msheet/msheet-format/runtime`, a native
version-2 adapter over the replacement document. It validates imports/exports
through the public runtime loader, preserves retained calculation inputs/results
and totals overrides, bounds file bytes, rejects invalid UTF-8/envelopes, and
validates ownership before JSON serialization can invoke caller hooks. The I/O
adapter contract accepts a document type parameter while retaining legacy defaults
during migration. The separate entry point keeps existing app imports on version
1. Adapter integration exposed ambient legacy formula defaults leaking into the
replacement registry; runtime registry creation now explicitly excludes them.
Validation passes 39 native-format tests, 1269 runtime tests, the I/O contract test,
and relevant builds/checks. Version 0/1 document conversion into the new schema,
XLSX bridging and app adapter selection remain outstanding; v2 support does not
claim migration of existing user files.

Seeded row-resize, column-resize, sorting and Pivot-lifecycle suites now load a
JSON-serialized export after each tested transition and compare the complete
re-export. Existing independent cell/record/Pivot models and exact history checks
remain in place, so these checks cover both expected behavior and reconstructible
authored/retained state across hundreds of intermediate versions. Cases include
calculated-column overrides, released formulas, empty bodies, collisions, filters,
manual/automatic Pivot policy changes and undo/redo. The expanded 1269-test suite
and both runtime builds pass; no additional reconstruction mismatch was found in
these seeded sequences. This evidence does not cover the remaining unimplemented
features or substitute for adapter/application migration.

Data-validation rules now have explicit create/update/remove commands over complete
rule definitions. Root orchestration owns provisional shared rule IDs and ordered
replacement; scoped participants validate rule data, geometry and source ownership.
Updates retain identity/order, unchanged definitions preserve the current version,
and failures discard metadata and allocations. Tests cover boolean/list/numeric/
custom-formula definitions, scopes, malformed requests, budgets, shared IDs with
conditional formatting, failed batches, persistence and exact history. Source
deletion tests now author rules through these commands. This completes rule
authorship only: prospective cell-input checks, warnings/rejections and rule
enforcement across compound commands are still required for validation parity.

Validation now has a pure decision layer over parsed input, calculated values and
narrow query ports. It distinguishes invalid values, unresolved list sources and
custom-formula errors; resource failures propagate instead of disabling a rule.
A root-owned list reader captures one candidate and supplies scoped name lookup,
sheet dimensions and formatted cell reads. Literal/range lists trim and deduplicate
using workbook locale, preserve first display spelling, and reserve traversal
before reading source cells. Tests cover prospective formula/format results without
publication, captured-version stability, name shadowing, source errors, ownership,
Unicode text length and sticky resource limits, including unsafe range products.
The suite has 1284 passing tests; both runtime TypeScript checks and repository
checks pass. These are internal prerequisites: command rejection/warning feedback
and compound-write enforcement are not connected yet. Formula-defined list names
explicitly remain unresolved until reference evaluation is implemented; their base
cell is never substituted for their result.

Validation formula evaluation now has a root-only host over a captured, settled
candidate. It returns numeric-operand and custom-rule decisions without changing
the validated cell or publishing any state. Relative/absolute references, display
sheet names, scoped and formula-defined names, structured references, captured
time and per-rule deterministic entropy use the candidate's own settings and
explicit function registry. Host exceptions remain fatal even when the domain
evaluator converts them to spreadsheet errors; name recursion, expression work,
range allocation and reads share command limits. Five additional tests cover these
paths and prospective-value isolation, bringing the suite to 1289 passing tests.
Both runtime TypeScript checks pass. This reader is not yet connected to command
enforcement or formula-defined list-source resolution.

Explicit cell writes now enforce validation after the outer candidate settles.
Flat batches check final values, calculated dependencies, list sources and rule
definitions once per written coordinate; intermediate invalid inputs can be
replaced, removed sheets are skipped, and no-op input submissions are still
checked. Reject violations discard the complete candidate without publication or
history. Warn/allow violations commit with an owned transient validation array on
the public outcome; history and workbook state do not retain that feedback.
Rule authoring and unrelated recalculation do not retroactively validate existing
input. Six public integration tests cover rollback, queue recovery, history,
final-state batch semantics, prospective list/formula reads, ownership, reload,
and resource-error rejection. All 1295 runtime tests, both runtime TypeScript
checks and repository checks pass. Transfer/structural command parity,
formula-defined list sources, and session warning presentation remain open.

Formula-defined validation list sources now resolve single-cell and rectangular
reference results at the validated coordinate. Relative/nested names use the
captured candidate, and resolved source cells retain their display formatting.
The formula host exposes only an owned range descriptor to the list reader.
Scalar, array, noncontiguous and error results remain explicitly unresolved;
there is no fallback to the name's base cell. Four public integration tests cover
formatted references, relative single-cell names, nested/prospective sources and
unresolved-result rollback. The 1299-test suite passes.

An audit of validation integration removed a domain dependency introduced into
the generic command coordinator: it now transports an owned generic feedback
payload, while workbook orchestration and the public facade alone interpret
validation issues. The public validation outcome remains unchanged. Feedback is
owned before publication, so observers cannot change the command result; invalid
feedback prevents publication, and restoration never replays it. Two coordinator
tests verify those properties with a non-workbook payload. All 1301 runtime tests
and both TypeScript checks pass; repository checks remain green.

A formula-semantics audit found and fixed an enforcement bug: multi-cell custom
formula results were materialized as scalar errors, incorrectly disabling rules
whose first value was false. Custom validation now uses the first array/reference
value, matching the established truthiness semantics; numeric operands continue
to require a scalar. Actual first-value spreadsheet errors still disable custom
validation, while resource failures propagate. Two regressions cover arrays,
references, numeric/custom distinctions and final-candidate batch rejection.
All 1303 runtime tests, both TypeScript checks and repository checks pass.

Cell annotation authoring now uses an explicit `cells.annotate` command. Its
scoped feature receives only cell storage, grid dimensions, writes and a budget;
it can replace/clear notes, hyperlinks and complete comment threads without
authoring content or formats. Existing strict document validators check the
metadata and thread relationships. Omitted fields are preserved, null clears a
field, and otherwise empty annotation cells are removed. Five public tests cover
queued ownership, preserved formula values/evaluation stamps, exact history,
reload, no-ops, field clearing, malformed-late-write rollback, thread identities,
and resource exhaustion. All 1308 runtime tests, both TypeScript checks and
repository checks pass. Semantic reply/resolution commands, protection enforcement
and annotation-aware transfer commands remain part of broader parity work.

Loaded worksheet protection now constrains direct cell input, formatting, borders
and annotation commands before each private batch member executes. A scoped
feature receives one sheet's protection and cell storage; default-locked cells
require explicit unlocking or open editable-range coverage. Password ranges do
not implicitly grant access. Formatting permission does not permit rewriting
locked/hidden-formula policy, and annotation permissions distinguish objects from
hyperlinks (which additionally require an editable target). Four public tests
cover protected-document loading, batch rollback, editable-range policy and
format/annotation permissions. All 1312 runtime tests, both TypeScript checks and
repository checks pass. This is not complete protection enforcement: sorting,
tables, filters, Pivot commands, sheet/structural commands, password grants and
protection authoring still need explicit policies and integration.

Protection now covers range/table sorting and row/column dimensions/visibility.
Sort preparation requires the sort permission and verifies each participating data
cell with the same budgeted editable-cell policy used by direct writes. Locked
headers outside the permutation do not prevent sorting an editable body. Axis
presentation uses formatRows/formatColumns before preparing each batch member.
Three public tests cover denied/allowed body permutations, exact history, table
sorting and cross-axis batch rollback. All 1315 runtime tests, both TypeScript
checks and repository checks pass. Other table mutations, filters, Pivot and
structural operations, protection authoring and verified grants remain open.

Protected range/table filters now distinguish permitted criteria changes from
filter ownership changes. AutoFilter permission allows updating an existing
filter's criteria; it does not allow creation, removal, resizing or changing
header/totals ownership. Removing an absent filter remains unchanged. A narrow
policy feature receives only protection, existence and optional geometry. Three
public tests cover both filter kinds, visibility results, exact history, denied
geometry changes and rollback after a later rejected batch member. All 1318
runtime tests, both TypeScript checks and repository checks pass. Other table,
Pivot and structural protection policies and verified grants remain unfinished.

Protected sheets now reject table definition commands and validation/conditional
format rule authoring, even when presentation, sorting and filtering permissions
are enabled. The policy feature receives owner/protection queries only. Direct
unlocked table-header edits are also checked after header preparation, closing an
indirect column-rename path; unlocked body input remains editable. Three public
tests cover table definition families, rule authoring and whole-batch rollback
through the header path. All 1321 runtime tests, both TypeScript checks and
repository checks pass. Pivot, structural and workbook-wide reference effects,
protection authoring and verified grants remain open protection work.

Explicit Pivot commands now check worksheet Pivot permission through narrow
owner queries. Creation checks the destination, movement checks current and
destination owners, and shared-source edits check every dependent Pivot owner
with bounded traversal. Rename, definition edits, refresh and deletion also use
the owner policy. Automatic derived recalculation remains distinct from explicit
Pivot commands. Four public tests cover owner/destination denial, shared-source
coverage, allowed operations, exact history and whole-batch rollback. All 1325
runtime tests, both TypeScript checks and repository checks pass. Structural and
workbook-wide effects, protection authoring and verified grants remain unfinished.

Password-free protection authoring now uses explicit `sheet.protect` and
`sheet.unprotect` commands with strict complete-policy validation. Changing an
existing policy requires explicit removal; identical policies are unchanged.
Unprotect/edit/protect sequences compose atomically, with exact history and
rollback. Imported legacy/modern verifiers cannot be discarded by removal or
policy replacement: removal returns `protectionVerificationRequired` until
verification support exists. Four public tests cover ownership, enforcement,
history/reload, batch restoration, verifier preservation and editable ranges.
All 1329 runtime tests, both TypeScript checks and repository checks pass.
Password-backed authoring/removal, verified editable-range grants, structural
effects and consumer integration remain unfinished.

Merge authoring now uses explicit `cells.merge`/`cells.unmerge` commands. Merge
supports all/horizontal/vertical modes and requires a reject/discard policy for
covered cell data, including annotations. A scoped feature checks existing merge,
table, generated-region and spill ownership; sparse cell deletion preserves the
anchor and exact history. Unmerge removes intersecting merge owners and rebuilds
calculation, allowing formerly blocked spills to expand. Covered-cell input writes
reject in favor of explicit anchor writes. Protected sheets reject merge changes.
Five public tests cover covered-data restoration, formula effects, modes/no-ops,
reload, overlap/table/spill rejection, batch rollback, unmerge spill retry and
resource/protection limits. All 1334 runtime tests, both TypeScript checks and
repository checks pass. Merge-aware transfer/structural parity and consumer
migration remain unfinished.

A merge/batch audit fixed stale validation intent: writes explicitly discarded by
a later successful merge no longer participate in final input validation. Anchor
writes survive according to all/horizontal/vertical mode, unmerge does not revive
discarded input, and subsequent writes are validated normally. Two public
composition regressions cover these cases and rejection rollback. All 1336
runtime tests, both TypeScript checks and repository checks pass. This validates
merge composition specifically; validation intent across sorting and future
structural/transfer operations still requires its own audit.

Validation composition now consumes owned preparation steps rather than solely
reconstructing intent from command descriptors. Sort preparation returns its
actual row permutation as private result data; root batch composition preserves
the ordered steps, and validation moves pending written coordinates through that
permutation. No sort is rerun and no mutable ledger is exposed to a feature.
This fixes both an invalid write escaping after movement and false rejection of
an untouched invalid cell moved into the original coordinate. Three public tests
cover those failures, repeated sorts, subsequent writes and merge-discard
composition. Preparation steps stay outside public outcomes, workbook state and
history. All 1339 runtime tests, both TypeScript checks and repository checks pass.
Future transfer/structural operations must contribute their actual transformations
to this preparation contract; they remain unfinished parity work.

Outline preparation exposed a formula inconsistency: ordinary calculation checked
manual row flags but ignored collapsed outline groups, unlike conditional-format
and validation readers. The calculation sheet read contract now includes owned
row groups, and hidden-row queries combine manual flags with budgeted collapse
coverage. Two regressions verify nested groups, manual hiding, hidden-aware versus
ordinary SUBTOTAL, and public document reload of corrected results. All 1341
runtime tests, both TypeScript checks and repository checks pass. Outline
authoring/collapse commands and their incremental visibility integration remain
unfinished; this change establishes consistent loaded-document calculation.

Outline authoring now exposes create, setCollapsed and remove commands for both
axes. Strict nesting/identity validation precedes publication; generated outline
IDs share the root object allocator and are reserved on document reload. Row
changes invalidate visibility-dependent formulas in the same candidate, while
column groups remain presentation metadata. Manual hiding is independent of
collapse state. Protected sheets reject outline edits. Four public tests cover
nested collapse, observer-visible formula consistency, exact history/no-ops,
overlap rejection, allocator rollback, reload, axis ownership and manual hiding.
All 1345 runtime tests, both TypeScript checks and repository checks pass.
Outline-aware structural transfers and session/renderer integration remain open.

Print metadata now has an explicit `sheet.setPrintSettings` command using the
existing strict format-neutral schema. Complete replacement preserves supplied
paper, margins, scaling, areas, breaks, titles and header/footer fields; null
removes settings. Invalid geometry rejects instead of clamping or dropping data,
and protected sheets reject changes. Four public tests cover queued ownership,
unchanged formula values/evaluation stamps, exact history/reload, optional-field
replacement/reset, malformed input, batch rollback and resource limits. All 1349
runtime tests, both TypeScript checks and repository checks pass. Printing effects
remain host-owned; structural remapping and consumer integration remain unfinished.

Merge catalog resource accounting now checks budgets before reading each entry
or copying it into a detached catalog. Merge overlap and unmerge scans no longer
materialize full catalog arrays before their first resource check; overlap checks
also avoid repeating those arrays for each merge target. Instrumented regressions
verify that traversal and copying stop at exhaustion and leave the source catalog
intact. All 1351 runtime tests, both TypeScript checks and repository checks pass.
This bounds explicit catalog work; it does not establish whole-engine performance
or complete the remaining structural and consumer migration gates.

Array spill occupancy now charges each merge, generated-region and table
intersection check, and each destination cell read. Catalog scans avoid eager
value arrays and stop on the first blocker. Resource exhaustion remains fatal to
preparation and cannot become a published formula error or partial spill. New
regressions cover merge catalog exhaustion and public-command destination read
exhaustion, including unchanged publication and subsequent command recovery.
Removing the new charges makes both regressions fail. All 1353 runtime tests,
both TypeScript checks and repository checks pass with the charges installed.

Embedded images now have semantic `image.create`, `image.update` and
`image.delete` commands. Definitions contain the complete name, worksheet owner,
anchor, stacking order and embedded payload; update replaces these fields while
preserving identity. Root preparation composes strict object-header/image
validation and detached catalog replacement. Source and destination protection
both require object-edit permission for moves. Commands do not decode pixels or
perform host I/O. Creation reserves the existing shared object identity cursor;
failed batches publish neither catalog changes nor identity consumption.

Image command tests cover queued input ownership, full replacement and no-ops,
unchanged formula results, exact history, reload and subsequent allocation,
deletion, failed batches, source/destination protection, malformed geometry and
base64, injected ownership fields and resource limits. All 1357 runtime tests,
both TypeScript checks and repository checks pass. Chart/slicer authoring,
structural anchor transformations and consumer integration remain open.

Chart objects now have semantic `chart.create`, `chart.update` and
`chart.delete` commands. Image and chart commands share a root-owned catalog
replacement pipeline with kind-specific payload validation. Chart definitions
replace the complete saved specification, preserving authored option values,
object identity and existing calculated results. Source decoding uses current
candidate owners, so a preceding batch member can create a referenced table;
invalid later source edits discard the complete candidate. Ordinary unresolved
Pivot-result sources retain the document policy, while PivotCharts require a
live Pivot owner. Both source and destination worksheet protection apply to
object moves. No drawing or host effects occur in these commands.

Command tests cover nested input ownership, replacement/no-op semantics, history,
reload/allocation, deletion, table source lifecycle and batch rollback, invalid
sources/payloads, cross-kind rejection, resource limits and protected moves.
All 1361 runtime tests, both TypeScript checks and repository checks pass.
Slicer authoring, structural transformations and chart consumer migration remain
open; persisted chart commands alone do not establish rendering parity.

Table column shrink now updates explicit chart column selections in the same
candidate. Removed identities are filtered while retained ordering and chart
options remain intact; an emptied explicit selection stays empty instead of
becoming an implicit all-column selection. Charts with implicit selections are
unchanged. A narrow feature receives the object catalog, table identity, removed
column identities and resource accounting; the root composes its result with
table and formula preparation. A regression reproduced stale chart identities
before the fix and now verifies reload, exact undo/redo and later batch failure.
All 1362 runtime tests, both TypeScript checks and repository checks pass.

Final candidate preparation now reconciles named chart sources when names or
objects change. Missing, reference-error and formula-defined names detach the
chart source under the existing saved-chart contract; valid worksheet-scoped
names and global fallback remain connected. Reconciliation uses final batch
names, so removing and recreating a valid name inside one batch retains the
connection. The narrow feature receives only name/object catalogs and a budget.
Regressions reproduced stale sources before the fix and verify history, reload,
scope fallback, rollback and batch recreation. All 1365 runtime tests, both
TypeScript checks and repository checks pass. Formula-defined chart data sources
remain unsupported rather than silently treated as saved rectangular sources.

Removed competing named-chart-source cleanup from sheet-object removal.
That participant now handles direct owner references only and no longer receives
the name catalog. Final candidate reconciliation is the single decision point
for named chart sources. A regression reproduced a chart losing its connection
when a batch deleted the old source sheet and retargeted the name to a surviving
sheet. It now verifies retained connection, history and reload, while standalone
sheet deletion still detaches the invalid source before publication. All 1366
runtime tests, both TypeScript checks and repository checks pass.

A seeded 60-step chart/image timeline now checks the object catalog against an
independent expected model after every create, replace and delete. It verifies
shared allocation following outline creation, exact undo/redo, load equivalence
and all retained snapshots after later commands. A separate imported maximum-ID
case verifies allocation rejection without publication while existing objects
remain editable and deletable; deletion does not reset the live allocator.
All 1368 runtime tests, both TypeScript checks and repository checks pass.
These checks establish the exercised object command histories, not remaining
structural, slicer or consumer-migration parity.

Added `slicer.delete` for list/timeline owners. Root preparation removes the
objects and their owned Pivot filters, then refreshes affected surviving reports
before publication, including manual Pivots. Object editing permission is checked
on each removed owner; changing a protected connected Pivot filter requires its
Pivot permission. Empty lists are no-ops, duplicates are coalesced, invalid IDs
reject atomically, and allocation/scans share the command budget.

Tests load a valid retained timeline/filter pair and verify removal refreshes a
manual report from newer source data, produces one publication, survives reload,
and supports exact undo/redo. Additional checks cover later batch failure,
invalid IDs and both object/Pivot protection. All 1371 runtime tests, both
TypeScript checks and repository checks pass. Slicer creation, connection edits,
selection commands and consumer migration remain open.

Slicer deletion coverage now includes two connected manual Pivot reports. It
verifies both recapture newer source values in one publication and restore exact
history. A second test places authored content inside one report's newly expanded
output: deletion rejects with the slicer, both filter definitions and retained
results unchanged, and succeeds after clearing that blocker. The test also checks
reload of the rejected command's surviving state. All 1373 runtime tests, both
TypeScript checks and repository checks pass. No implementation defect surfaced
in these shared-report scenarios; creation/selection and migration gates remain.

Added `slicer.create` with explicit ownership, anchor, stacking order, source,
field, connected Pivot IDs and list/timeline presentation. New slicers begin
without a selection or owned filters; selected-member metadata is not accepted
through creation. The root allocates shared object identities and composes strict
object/source/connection decoding without giving feature code a mutable kernel.
Creation preserves current and retained Pivot results, checks object protection,
and rolls back catalog and allocator changes on failure.

Tests cover queued input ownership, multiple connections, unchanged reports,
exact history, reload and subsequent allocation, deletion, invalid sources,
fields/connections, injected selection metadata, protection and failed batches.
All 1375 runtime tests, both TypeScript checks and repository checks pass.
Selection/filter authoring, connection updates and consumer migration remain
open; creation of an unselected owner is not complete slicer feature parity.

Added `slicer.setSelection` with plain stored values. Null clears the selection
and owned filters; an empty list explicitly includes nothing. A narrow feature
validates values and deduplicates their canonical Pivot identities without
conflating text, numeric, boolean or blank values. Root preparation updates the
slicer and every connected Pivot filter, checks object/Pivot protection, preserves
other filters and their ordering, and refreshes affected manual reports before
publication. Input keys need not name current source members, preserving the
existing retired-selection contract.

Tests cover queued value ownership, duplicate values, multiple connected reports,
empty/cleared states, exact history, reload, failed batches, malformed values,
protection, resource accounting and independent slicer filters. Repeated selection
is a no-op, including when another slicer has a later filter. All 1380 runtime
tests, both TypeScript checks and repository checks pass. Connection/presentation
updates, command-level filter ownership enforcement and consumer migration still
require work; this does not close the overall replacement gates.

Ordinary Pivot definition commands now respect slicer filter ownership. Edits
preserve existing owned filters when omitted, accept unchanged filters in a full
read-back definition, and reject attempted modification or new owned filters.
Pivot creation rejects injected slicer filters. A narrow policy feature composes
normalized ordinary definitions with retained owned filters before refresh;
selection/deletion commands remain the writers of those filters.

Tests verify preserved selection after report edits, reload, exact history,
read-back no-ops, modification/injection rejection and whole-batch rollback.
Slicer deletion fixtures now use public creation and selection instead of
constructing an orphan filter state. All 1382 runtime tests, both TypeScript
checks and repository checks pass. Connection/presentation updates and the
broader structural and consumer migration gates remain open.

Pivot command filter ownership now also reserves the `pivot-slicer-filter:`
identity namespace against ordinary filters. This closes a path where an ordinary
filter could occupy an inactive slicer's future identity or collide with a
retained owned filter. Selection preparation checks for conflicting existing
filter owners before writing, covering imported catalogs as well. Command tests
exercise ordinary-filter impersonation in creation and edits, both before and
after an active slicer selection, and verify unchanged publication on rejection.
All 1383 runtime tests, both TypeScript checks and repository checks pass.

Added `slicer.setConnections` for a nonempty validated set of reports sharing
the slicer source. Reconnection retains the saved selection values, including
retired members, removes owned filters from disconnected reports and installs
them on newly connected reports. Only changed filter owners refresh; retained
connections and unselected reports keep their captured results. Object protection
and affected Pivot protection are enforced before a single publication.

Tests verify queued connection ownership, selected reconnection with retired
members, unchanged connected reports, refresh of disconnected owners, reload,
exact history, no-ops, unselected reconnection, malformed connections, protection
and later batch failure. All 1385 runtime tests, both TypeScript checks and
repository checks pass. Presentation/placement edits and the broader structural
and consumer migration gates remain open.

Added `slicer.setPresentation` for full replacement of name, worksheet owner,
anchor, stacking order and list/timeline presentation. Source, field, connections
and selected members are retained internally and cannot be supplied through this
command. Switching to list removes timeline level metadata. Moving checks object
protection on both worksheet owners; no Pivot filter or result is recalculated.

Tests verify queued geometry ownership, selected-slicer moves, unchanged report
captures and definitions, exact history, reload, list conversion, no-ops,
malformed geometry, injected selection/connection fields, protected moves and
later batch failure. All 1387 runtime tests, both TypeScript checks and repository
checks pass. Structural anchor transformations, timeline-specific semantic/UI
behavior and end-to-end consumer migration remain open.

Final candidate preparation now enforces slicer/filter agreement after settling
whenever object or Pivot catalogs change. The same strict agreement check used
by document loading rejects missing, orphaned or divergent filters before
publication; command handlers retain their narrower ownership policies. Catalog
validation scans no longer allocate complete value arrays before budget checks.
A root fault-injection test confirms a candidate with a selection but no connected
filter is rejected while the committed version remains untouched. All 1388 runtime
tests, both TypeScript checks and repository checks pass. This invariant is one
completion requirement, not proof of full feature or consumer migration parity.

Timeline authoring now requires a date or date-time source field, matching the
current engine's domain rule. Creation and conversion from list to timeline
capture the current source under the command budget and pass only its field
metadata to a narrow validator. The capture does not refresh retained reports.
Existing timeline placement edits remain possible after source data changes;
this authoring rule does not retroactively reject unrelated cell edits or imports.
Timeline creation/move tests now use actual dates, and a regression checks atomic
rejection of numeric-field creation and conversion. All 1389 runtime tests, both
TypeScript checks and repository checks pass. Date interval read models and
consumer integration remain open.

Workbook snapshots now expose `object(id)` and `objects(sheetId)` plus the
public `WorkbookObjectSnapshot` type. Reads return owned chart/image/slicer
metadata without exporting the entire document. Worksheet enumeration uses
stacking order with a deterministic identity tie-breaker and has a separate
read/materialization/sort budget. Missing identities return undefined; missing
worksheet enumeration rejects. These are authored metadata reads, not renderer
placement models.

Tests verify stable ordering, nested immutability, missing IDs, retained snapshots
across moves/deletion/history and independent budget exhaustion without affecting
later commands. All 1391 runtime tests, both TypeScript checks and repository
checks pass. Consumer migration must still adopt the new interface.

Snapshots now expose `slicerMembers(objectId)`, with public member/read types.
The read uses the first connected report's retained source before report filters,
returning stable value identities, plain values, counts, selection state and field
metadata in source order. It does not capture live cells or refresh manual reports.
A narrow feature receives only field/record/selection data and an independent
read budget. Missing and undefined source values are blank members; text and
numeric values remain distinct. Returned values can feed selection commands.

Tests verify counts, immutable output, missing IDs, manual source changes,
selection-triggered refresh, retained snapshots, reload, explicit empty selection,
blank normalization and read/allocation limits. All 1393 runtime tests, both
TypeScript checks and repository checks pass. Consumer-owned labels/date grouping
and migration still require work.

Slicer member reads now carry the optional retained field `displayFormat`.
Consumers can format date/number member labels without inspecting current source
cells or exporting the workbook. A regression verifies absent format metadata
remains absent, current source formatting does not change a manual report's member
read, refresh adopts the new format, and old snapshots retain their metadata.
All 1394 runtime tests, both TypeScript checks and repository checks pass.

Trim whitespace now plans sparse literal-text edits through the ordinary write
pipeline, preserving numeric-looking and formula-looking text instead of reparsing
it. Explicit text interpretation is available on cell writes. Synthesized write
intents survive preparation so final validation and later batch transformations
see the actual edits. Tests cover metadata preservation, overlapping ranges,
dependent calculation, validation, protection, batch rollback, reload and exact
history restoration, including replacing a formula with identical-looking text.
All 1398 runtime tests, both TypeScript checks and repository checks pass.

Structural insertion/deletion now has an internal validated axis transform and
sparse authored-cell relocation. The transform maps deleted coordinates to null,
shrinks deleted coverage and expands ranges for interior insertions, while checking
grid bounds and safe-integer overflow. Relocation preserves owned cell records and
reads the original store in both passes, with bounded reads and materialization.
An exhaustive small-axis array-splice oracle, both-axis metadata/history-store
checks and a large sparse-grid budget test pass. All 1402 runtime tests, both
TypeScript checks and repository checks pass. These helpers remain internal:
public structural commands still require workbook-wide formula rewriting and
composition with every range, table, Pivot, object and sheet-metadata owner.

Structural formula rewriting now separates formula syntax from runtime coordinate
projection. The formula-language helper preserves absolute flags, qualification,
repeated qualifiers and untouched text; runtime projection shrinks/expands ranges
in constant time, including reversed endpoints and references outside the current
grid. Deleted references become REF errors. Mixed-sheet or unproven dynamic range
expressions reject rather than receive partial endpoint edits. Runtime work is
budgeted before tokenization and per projected reference. All 1406 runtime tests,
119 formula-language tests, both package builds and repository checks pass.
Composition across formula-bearing owners and public structural commands remains
unfinished; this helper does not itself publish any workbook mutation.

Structural formula-owner preparation now visits authored cells, avoiding stale
compiled coordinates after relocation, and composes validation, conditional-format,
defined-name and table formulas with explicit host context. Table formulas use
their table's sheet; worksheet-scoped names use their scope sheet, matching
calculation. Workbook-scoped names with affected unqualified references reject as
caller-relative rather than silently binding to a single host; qualified names
can be rewritten. Formula-coordinate collection is now budgeted. Cross-owner,
retained-input and rejection tests pass: 1409 runtime tests, both TypeScript checks
and repository checks. Public structural commands, owner range transformations
and a complete policy for caller-relative names remain unfinished.

Rectangular defined-name targets now have a budgeted structural participant using
the shared rectangle projection. It preserves endpoint direction, expands/shrinks
surviving coverage and retains fully deleted names as durable REF tombstones;
later insertions do not resurrect them. Unrelated definitions retain identity.
Formula-name bases and Pivot-result names remain separate ownership concerns.
Tests cover column insertion, row deletion, persistence decoding, preserved source
catalogs and budget exhaustion. All 1412 runtime tests, both TypeScript checks and
repository checks pass. Structural command composition remains unfinished.

Range hyperlinks now have a structural participant independent of host-cell
relocation. It projects targets across worksheets, retains label/tooltip and cell
metadata, and removes links whose entire target disappears. As permitted by the
document decoder, link references beyond the materialized grid still shift.
Tests cover reversed endpoints, host-plus-target composition, unrelated link
variants, no-op identity and sparse budget failures. All 1416 runtime tests,
both TypeScript checks and repository checks pass. The root must still compose
these participants with the remaining metadata owners before public structural
commands can publish.

Durable axis metadata now has a structural participant for sparse size overrides,
manual hidden state and frozen prefixes. Inserted positions use defaults; deleted
overrides disappear; frozen boundaries follow edits while retaining an unfrozen
row/column. Derived filter visibility is excluded from this durable projection.
Tests cover inverse insertion/deletion, boundary cases, absent metadata, retained
inputs, malformed keys and bounded large sparse axes. All 1419 runtime tests,
both TypeScript checks and repository checks pass. Root structural composition
and remaining range/object owners are still unfinished.

Outline groups now have a validated structural participant. Groups expand, shift
or disappear with their axis edit. When deletion makes nested groups identical,
the outer identity survives and collapse state is combined, independent of input
order; the resulting strict nesting is checked before returning. Work scales with
group count rather than covered rows. Tests cover coincident survivors, inverse
edits, absent effects, invalid input families and resource failures. All 1422
runtime tests, both TypeScript checks and repository checks pass. Public command
composition and remaining structural participants are still unfinished.

Print settings now have a structural participant for areas, repeating titles and
manual page breaks. Deleted titles disappear; breaks inside a deletion converge
at its surviving boundary, with duplicates and zero/terminal boundaries removed.
Unrelated paper, scaling, header/footer and opposite-axis metadata remain intact.
Tests cover insertion/deletion composition, persistence decoding, empty/absent
metadata and budget failures. All 1425 runtime tests, both TypeScript checks and
repository checks pass. Rendering/printing consumer integration and root
structural command composition remain unfinished.

Protected editable-range coverage now has a structural participant. It projects
surviving rectangles and removes entries with no coverage while retaining exact
worksheet permissions, worksheet verifiers and range access/verifier metadata.
Deleting every editable range does not unprotect the worksheet. Tests cover
insertion/deletion composition, persistence decoding, no-op identity and resource
rejection. All 1428 runtime tests, both TypeScript checks and repository checks
pass. Structural authorization and verified grants remain separate unfinished
integration work, as does public structural command composition.

Merge geometry now has a structural participant that rekeys moved anchors,
expands/shrinks regions and removes fully deleted or single-cell merges. Cell
relocation remains the sole owner of anchor content; a surviving smaller merge
does not resurrect a deleted anchor's value or annotations. Tests cover geometry
reload, insertion/deletion composition, anchor deletion, no-op identity and sparse
resource limits. All 1431 runtime tests, both TypeScript checks and repository
checks pass. Root structural composition and the remaining owner participants
are still unfinished.

Validation list-source references now have a structural participant independent
of rule coverage and formula anchors. Cross-sheet source ranges shift/shrink;
fully deleted sources retain a broken-source marker that later insertions cannot
reconnect. Validation policy and coverage retain identity. Source-owner validation,
both axes, no-op and budget tests pass. All 1434 runtime tests, both TypeScript
checks and repository checks pass. Rule coverage/formula-base composition and
public structural commands remain unfinished.

Private root worksheet preparation now composes cell relocation, local hyperlink
targets, dimensions/manual visibility/frozen prefixes, outlines, merges, print
settings and protection. Net cell effects are reconciled against original and
final stores, with no duplicate intermediate effects. Boundary checks prevent
features from importing this root composition module. Integrated tests reload a
combined authored worksheet, replay the net effects, round-trip both-axis edits
and verify source preservation on late budget failure. All 1437 runtime tests,
both TypeScript checks and repository checks pass. This is a private participant,
not a publishable command: rules, borders, formulas, cross-sheet references,
tables, Pivots and objects still require full root settlement.

Borders now participate in private worksheet structural preparation. Each side
follows its owning cell; insertion splits shared edges and deletion joins surviving
sides without changing styles or precedence. Contributions from deleted cells
disappear. Both-axis, perpendicular-edge, sparse-budget, persistence and integrated
worksheet round-trip tests pass. All 1440 runtime tests, both TypeScript checks
and repository checks pass. Workbook-wide rules/formulas, tables, Pivots, objects
and public structural settlement remain unfinished.

Worksheet range filters now participate in local structural preparation. Criteria
and sort columns follow their absolute owners; deleted columns remove those
settings. Deleting header/totals rows clears those roles rather than promoting
surviving data rows into excluded positions. Empty filters disappear; visibility
still requires final data-derived settlement. Tests cover persisted filters,
criterion identity, header/total deletion, resource failures and integrated
worksheet reload/round trips. All 1443 runtime tests, both TypeScript checks and
repository checks pass. Public structural commands and workbook-wide settlement
remain unfinished.

Sheet-object anchors now have a structural participant. Surviving objects move
without altering payloads, pixel dimensions/offsets, IDs or stacking order.
Deleted image/chart anchors return explicit removed-object IDs; slicer controls
retain their identity and move to the nearest surviving boundary cell, preserving
selection ownership. Both-axis, terminal deletion, inverse edit, unrelated owner
and resource tests pass. All 1446 runtime tests, both TypeScript checks and
repository checks pass. Chart references, Pivot/source placement and full
workbook-level structural composition remain unfinished.

Explicit chart references now have a structural participant covering primary
range sources, categories, series values/X-values/bubble sizes, series names,
chart titles and all four axis titles. Deleted value ranges remove their series;
deleted optional references detach while fallback presentation remains. Table,
name and Pivot sources retain separate lifecycle ownership. Cross-sheet,
both-axis, inverse edit, deletion and budget tests pass. All 1449 runtime tests,
both TypeScript checks and repository checks pass. Full workbook structural
composition and consumer migration remain unfinished.

Private workbook structural preparation now composes the local sheet stage with
cross-sheet hyperlink targets, validation list sources, rectangular names, object
anchors and explicit/name-based chart references. Local hyperlinks transform only
once; cell effects are retained for each changed host. Integrated tests decode
the combined authored document, reverse an insertion, and verify consistent
deleted-name/source markers and chart detachment across sheets. Features cannot
import this root stage. All 1452 runtime tests, both TypeScript checks and
repository checks pass. This remains a partial private stage: formula/rule bases,
tables, Pivots, calculation and publication still need complete settlement.

Authored cell formulas now participate in private workbook structural preparation
on every host sheet, including newly relocated coordinates. A shared narrow cell
effect reconciler derives original-to-final changes and eliminates canceled or
duplicate intermediate edits; empty final stores remain empty. Integration tests
replay effects, verify moved/remote absolute references and REF deletion results,
compare logical reload/round-trip documents, and reject unproven mixed-sheet
formula ranges without changing source state. All 1455 runtime tests, both
TypeScript checks and repository checks pass. Formula-bearing rule/name/table
bases, tables/Pivots, calculation and public publication remain unfinished.

Relative rule formulas now have an exact single-instance structural projector:
instantiate against the original cell first, then transform references and the
surviving host coordinate. Regression evidence shows why one rewritten anchor
template is insufficient: inserting before row 6 changes an A6-relative rule's
first instance to A7, but a later moved instance must reference A17, not A18.
Deleting the anchor instance's target must also not invalidate other surviving
instances. Both-axis, external-host, absolute-reference and resource tests pass.
All 1459 runtime tests, both TypeScript checks and repository checks pass.
Compact formula bindings for whole rules remain required; splitting conditional
formats into independent rules would alter statistical populations and priority
semantics. The projector covers existing surviving cells, not inserted-cell
inheritance or a completed public structural command.

Compact rule-formula preparation now has a source-axis partition planner. It
collects host/reference displacement boundaries, relative-reference domain edges
and mixed absolute/relative endpoint crossings from syntax metadata, without
enumerating covered cells. Formula-language exposes owned anchoring and effective
sheet information for this analysis. A 100-million-cell interval needs only three
cuts in the basic relative-reference case. All 1462 runtime tests, 120
formula-language tests, both package builds and repository checks pass.
These are candidate binding partitions, not independent rules or completed
formula bindings; constant clipped endpoints, inserted-cell semantics and
durable rule evaluation still require implementation.

Structural formula partitions now produce owned binding plans for surviving rule
cells. Plans retain original formula bases and a plain structural descriptor;
destination reads reconstruct the source instance and project it exactly, handling
constant clipped endpoints without changing logical rule identity/population.
Overlapping input coverage is coalesced, and a 100-million-row case uses two
bindings. Tests compare bindings against pointwise projection across insertion,
deletion, mixed anchoring and reversed ranges, plus JSON data round trips and
resource failures. All 1465 runtime tests, both TypeScript checks and repository
checks pass. These plans are not yet part of the durable rule schema/evaluator;
inserted-cell inheritance and repeated-edit composition remain unfinished.

Formula binding plans now compose repeated edits using a flat transform sequence.
Resolution reverses host displacement to instantiate the original formula, then
projects references forward iteratively under one budget. Subsequent edits split
only at host-displacement boundaries and retain the same logical formula owner.
Mixed-axis sequential-oracle tests and a 41-edit JSON/iteration-budget test pass.
All 1467 runtime tests, both TypeScript checks and repository checks pass.
Durable rule schema/evaluator adoption, inserted-cell inheritance and interactions
with other rule/name operations remain unfinished.

Formula binding programs now distinguish structural projection from donor copying.
An explicit copy step resolves a fixed donor row/column before translating its
formula to each destination; inherited coverage can span a large inserted band
without enumerating cells or extrapolating through deleted references. Copy steps
remain flat, owned plain data, compose with later structural edits, and charge
resolution/preparation budgets. Tests cover large bands, subsequent deletion,
row/column copy composition, retained reference errors, and JSON round trips.
All 1469 runtime tests, both runtime TypeScript checks, and repository checks pass.
This primitive is not yet wired to rule coverage inheritance or durable rule
schema/evaluation; those integrations remain required before structural commands
can be exposed as complete.

Structural formula binding preparation and extension now include inserted
coverage. Inheritance intersects logical coverage immediately before/at the
insertion and copies the projected preceding donor; internal formula partitions
cannot create holes, and leading/trailing or disconnected coverage does not
expand. Both axes, changing rectangle widths, external hosts, and repeated
insertion across existing program boundaries are covered. Donor coverage is
checked for gaps/overlaps and all range work remains budgeted without cell-area
enumeration. All 1471 runtime tests, both runtime TypeScript checks and repository
checks pass. Durable rule schema/evaluation and public structural command
integration remain open.

A dedicated document formula-binding decoder now validates owned plain programs,
formula/host identity, current coverage bounds, historical coordinates, transform
discriminants and splice parameters. Reverse rectangle validation rejects
fabricated displacement, deleted instances and non-affine intervals crossing a
splice without enumerating cells. Historical anchors may lie outside the current
grid. Tests verify generated-program round trips and per-cell equivalence after
repeated edits, malformed/accessor rejection, budget exhaustion and ownership.
All 1475 runtime tests, both TypeScript checks and repository checks pass. This
decoder is groundwork only: rule schema attachment, complete nonoverlapping
coverage validation, evaluation integration, and rename/rule-edit lifecycle
handling remain required before public structural commands are complete.

Formula-binding list decoding now validates exact, nonoverlapping coverage for
one logical formula slot. Canonical rectangle unions compare coverage independent
of order, overlap/reversal in rule ranges, or binding partitioning; exact integer
area comparisons reject overlapping bindings even when total coverage exceeds
floating-point integer precision. Tests include a single duplicated cell inside
a billion-by-billion range without area enumeration, incomplete/excess coverage,
accessor rejection and budgets. All 1478 runtime tests, both TypeScript checks and
repository checks pass. Rule schema/evaluation attachment and lifecycle integration
remain open; this decoder is not yet invoked by public rule loading.

The candidate validation formula reader now evaluates structural bindings against
its immutable settled candidate. Binding resolution supplies a destination-local
formula and evaluation applies no additional anchor offset. Tests round-trip a
complete binding set through the document decoder and evaluate existing/inherited
cells against actual candidate values, including a deliberately different value
at the erroneous double-shift address. Host mismatch and binding budget failures
propagate through the reader's fatal-error guard. All 1480 runtime tests, both
TypeScript checks and repository checks pass. Public rule schema/command wiring,
conditional-format evaluation and rename/rule-edit integration remain open.

Conditional formatting now exposes a snapshot-scoped formula resolution read
port for conditions and operands. Resolved text is already instantiated at the
destination and bypasses template anchor shifting; undefined retains existing
behavior. The immutable owner descriptor grants no mutation authority. Formula
resolver failures participate in the existing read-failure scope, and statistical
caches are isolated by both cell-reader and resolver identity to prevent stale
visual thresholds when bindings change independently of values. All 47
conditional-formatting tests and its build, 1480 runtime tests, both runtime
TypeScript checks and repository checks pass. The runtime candidate format reader
still needs durable rule-binding schema/catalog wiring; the port alone does not
complete public structural commands or rule lifecycle migration.

Formula binding programs now preserve sheet rename ordering as an explicit
flat transform. Resolution rewrites qualified references and updates the host
name used by subsequent structural edits, preserving unqualified local reference
semantics. The document decoder accepts the validated rename step. Tests cover
local/external hosts, quoted destination names, rename followed by insertion,
loaded program equivalence and unchanged earlier bindings. All 1481 runtime tests,
both TypeScript checks and repository checks pass. Durable rule attachment and
command lifecycle dispatch remain open; this is an internal program capability.

Formula binding sheet deletion now retires deleted-host programs and appends
ordered reference invalidation to surviving programs. A reused display name
cannot reconnect references invalidated before later structural edits/renames.
The document decoder rejects programs retaining their own deleted host. Tests
cover rename/delete/name-reuse/edit/reload ordering, untouched string literals,
unchanged prior bindings and owner retirement. All 1483 runtime tests, both
TypeScript checks and repository checks pass. Rule attachment, public lifecycle
command wiring and full consumer migration remain open.

A snapshot-owned rule formula resolver now indexes sheet/rule/formula identities
and resolves one exact destination program through a narrow read capability.
Known slots with missing/ambiguous coverage reject instead of falling back to
stale templates. Tests feed decoded structural programs through the conditional
format evaluator for surviving and inherited cells while preserving one rule,
and verify caller ownership, unknown-rule fallback and invalid identities/coverage.
All 1485 runtime tests, both TypeScript checks and repository checks pass. Root
catalog construction from durable rule schema and public lifecycle command wiring
remain open. Each rule family must use its own resolver namespace.

Formula binding data types now live in the runtime model, independently of
feature implementation. Authored validation rules may retain formula slots;
final command-write validation constructs one reader per touched rule and uses
resolved destination formulas without reanchoring. Rule selection retains the
full authored subtype. A regression exercises the real candidate write-validation
stage with structurally bound rules and verifies correct referenced values,
missing-coverage rejection and unchanged published state. All 1486 runtime tests,
both TypeScript checks and repository checks pass. The public document decoder
still rejects attached slots pending complete slot validation/lifecycle handling;
structural commands do not yet generate/publish this metadata. Rule load/export,
sort/clear/update behavior and broader consumer migration remain required.

Authored conditional-format rules now retain formula binding slots. The private
candidate format reader builds a snapshot-owned resolver from those slots and
passes only its formula-read capability to conditional-format evaluation. Empty
catalogs retain the existing evaluation path. A regression uses the real candidate
reader, distinguishes the correct structurally rewritten reference from the
incorrect template offset, rejects missing coverage and preserves original state.
All 1487 runtime tests, both TypeScript checks and repository checks pass. As with
validation, public document decoding and mutation lifecycle support for attached
slots remain incomplete; no public structural command yet publishes them.

Rule formula-slot decoding now checks attached programs against the exact set
of formulas used by the decoded condition. The exhaustive conditional-format
walker includes visual thresholds; validation collection includes both numeric
operands and custom formulas. Repeated text shares one slot under the common
rule anchor. Missing, duplicated, stale or incomplete slots reject rather than
allowing stale-template fallback. Tests cover threshold/operand collection,
complete decoding, malformed coverage and accessor rejection. All 1490 runtime
tests, both TypeScript checks and repository checks pass. Public loader attachment
and complete mutation lifecycle support remain open.

The private structural workbook stage now composes validation list-source
projection with rule coverage and formula-slot preparation. Existing programs
extend across repeated edits; newly bound custom/numeric formulas retain their
original basis, and removed coverage retires the rule without new IDs. Tests run
row insertion through the workbook stage into final write validation, repeat the
insertion and verify complete rule removal plus unchanged published state.
All 1492 runtime tests, both TypeScript checks and repository checks pass. The
structural stage is still partial: conditional formats, table/Pivot settlement,
public loading/lifecycle commands and consumer migration remain open.

Ordinary conditional formats now participate in the private structural workbook
stage: coverage and formula slots move together while rule ID, priority, stop
behavior and one statistical population are retained. Visual thresholds use the
surviving mapped anchor, falling back to first surviving coverage when removed;
per-cell programs retain their own historical bases. Tests exercise workbook
projection into candidate format evaluation and threshold-anchor deletion plus
complete rule removal. All 1494 runtime tests, both TypeScript checks and repository
checks pass. Pivot-scoped rules explicitly reject in this partial stage until
Pivot structural settlement is implemented. Public loading/lifecycle support,
table/Pivot settlement, commands and consumer migration remain open.

Public document sheet decoding now supplies rule ownership and accepts complete
validated binding slots for ordinary conditional formats and validation rules.
Historical anchors can survive outside the current grid when programs are attached;
current coverage remains bounded. The integration test runs structural preparation,
calculation, export, public load, formatting, accepting/rejecting writes and another
reload. Invalid slot sets and forged hosts reject at load. All 1496 runtime tests,
both TypeScript checks and repository checks pass. This expands the development
format contract but does not establish production readiness: rename/delete/sort/
clear and other existing mutation paths must still preserve or transform attached
programs consistently, alongside Pivot/table structural settlement and migration.

Public sheet rename now supplies a budgeted binding lifecycle transform. Bound
rule condition text retains slot identity while retained programs receive the
ordered rename; ordinary unbound formulas retain their existing rewrite behavior.
A public regression verifies qualified-reference formatting, reload, validation
and exact undo after renaming a loaded workbook with bound rules. Generic formula
rewrites encountering attached slots without a lifecycle transform now reject
instead of silently disconnecting condition labels from programs. All 1497 runtime
tests, both TypeScript checks and repository checks pass. Other reference rewrite
commands, sorting/clear/update behavior, full structural settlement and consumer
migration remain incomplete; these guards are temporary, not feature completion.

Conditional-format clear now intersects attached formula programs with retained
coverage, without moving cells or changing retained program semantics. Bound
rules select a surviving evaluation anchor when the previous anchor is cleared;
legacy unbound anchor behavior remains intact. A public regression verifies
clearing through format reads, exact binding coverage, export/reload and undo.
All 1498 runtime tests, both TypeScript checks and repository checks pass.
Remaining mutation lifecycle paths, full structural settlement and consumer
migration remain open.

Conditional-format presentation edits and validation policy/message edits now
retain bindings when condition, coverage and anchor semantics are unchanged.
Equivalent repeated updates return unchanged instead of dropping programs or
creating spurious history. A public regression checks formatting, validation,
program retention, repeated updates and reload. All 1499 runtime tests, both
TypeScript checks and repository checks pass. More general condition/coverage
edits, other lifecycle paths and consumer migration remain open. Public rule
input types still require mutable nested condition/range DTOs, so this test
explicitly detaches snapshot inputs; readonly command-input ergonomics remain
an interface cleanup to complete.

Public validation and conditional-format definitions now accept deeply readonly
condition/range data. Snapshot-based update tests pass their data directly; only
the legacy normalizer adapter detaches mutable DTOs. Ownership tests deliberately
retain mutable fixture types and continue verifying caller mutation cannot alter
captured commands. All 1499 runtime tests, both TypeScript checks and repository
checks pass. This closes the rule-input typing mismatch recorded above; general
mutation lifecycle and consumer migration remain unfinished.

Row sorting now carries rule formula programs with moved coverage and applies
one relative translation per displacement group. A flat translation step is
persisted and decoded; per-rule statistical identity remains unchanged. Both
validation and ordinary conditional-format permutation handle attached programs,
including permutations whose overall coverage is unchanged. The public regression
checks exact resolved formulas in both families, reload and exact undo. All 1500
runtime tests, both TypeScript checks and repository checks pass. Remaining
reference lifecycle transforms, broader rule edits, full structural settlement
and consumer migration are still required.

Public sheet deletion now supplies a binding lifecycle transform that invalidates
sheet references and structured references to tables removed with the sheet.
Deleted-table names are owned, budgeted program data and validated on reload.
A public regression verifies loaded-rule behavior, deletion, reload, successful
sheet/table name reuse without reconnecting references, and exact undo. All 1501
runtime tests, both TypeScript checks and repository checks pass. Standalone
name/table lifecycle transforms, broader rule edits, complete structural commands
and consumer migration remain open.

Public table rename now appends and persists an ordered structured-reference
rename in bound rule programs. The reference rewrite feature uses one typed
lifecycle descriptor for sheet rename/deletion and table rename instead of
independent option flags. A public regression checks formatting, validation,
reload and exact undo for loaded structured-reference rules. All 1502 runtime
tests, both TypeScript checks and repository checks pass. Other table/name
lifecycle paths, general rule edits, structural settlement and consumer migration
remain open.

Table-header writes now append one simultaneous column-rename transform to
bound rule programs. Historical table geometry scopes implicit references per
formula instance; qualified references use their table name. The decoder owns and
validates historical tables/rename lists, and resolution remains budgeted. Public
swap-header tests verify formatting, validation, reload and undo; a program-level
case distinguishes implicit references inside/outside table membership. All 1504
runtime tests, both TypeScript checks and repository checks pass. Table deletion/
column removal, name lifecycle, general rule edits, full structural settlement
and consumer migration remain open.

Standalone table deletion and column removal now append a persisted table
invalidation transform to bound rules. Historical table geometry scopes implicit
references; whole-table and selected-column invalidation share one typed path.
The document decoder validates the new data. Public regressions verify exact
reference errors, formatting, reload and undo for table deletion and shrinking
columns. All 1506 runtime tests, both TypeScript checks and repository checks pass.
Name lifecycle, general rule updates, full structural settlement and consumer
migration remain incomplete.

Changing the workbook name now appends a persisted qualified-name rewrite to
bound rule programs. Runtime formula readers supply the captured formula registry
when replaying this parser-dependent transform. A public regression verifies
quoted workbook qualifiers through formatting, validation, reload and exact undo.
Defined-name set/remove commands continue resolving against the current catalog.
All 1507 runtime tests, both TypeScript checks and repository checks pass. General
rule edits, full structural/table/Pivot settlement and consumer migration remain
unfinished; the overall replacement is not production-ready.

Condition edits with unchanged coverage and anchor now retain the programs for
unchanged formula operands, drop retired slots, and bind newly authored operands
against the current sheet and anchor. A public regression covers both conditional
formatting and validation, including document reload. All 1508 runtime tests, both
TypeScript checks and repository checks pass. Coverage and anchor edits still
need explicit binding semantics; full structural settlement and migration remain
unfinished.

Rule coverage updates now preserve unchanged formula programs on surviving
coverage and create current-anchor programs only for newly covered rectangles.
Removed coverage is clipped without translating surviving formulas. The operation
uses budgeted rectangle intersections/subtraction, with no cell-area enumeration.
A public regression covers simultaneous trimming/extension for formatting and
validation, document reload and exact undo. All 1509 runtime tests, both TypeScript
checks and repository checks pass. Explicit anchor changes still reset bindings;
their authoring semantics need further review alongside structural settlement and
consumer migration.

An internal structural-table participant now projects table geometry, stable
column ownership, row override positions and filters. Interior column insertion
requires exact caller-reserved identities and protects all surviving names before
naming additions. Deletion returns retired definitions for dependent settlement;
deleted header/totals rows lose those roles without promoting body rows. Focused
tests cover boundary movement versus growth, metadata retention, filter removal,
input ownership and resource exhaustion. All 1513 runtime tests, both TypeScript
checks and repository checks pass. This participant is not yet wired into the
structural root: identity reservation, formula bases, generated cells, Pivot/chart
dependents and atomic public command publication remain required.

Structural table formula preparation now projects calculated-column templates,
custom totals and authored total overrides. When the original first body row is
deleted, the calculated template is instantiated from the first surviving body
row before reference rewriting and rebasing. Focused tests also cover relocation,
insertion at the body start and references to another sheet. All 1517 runtime
tests, both TypeScript checks and repository checks pass. This is an internal
participant only: transformed surviving cell formulas must still be reconciled
as overrides against the new template before generating new cells and publishing
the complete structural command.

Structural calculated-column reconciliation now keeps surviving authored inputs
exactly, including blanks, and records differences from the projected template
as row overrides. Newly inserted body rows alone receive generated formulas;
conflicting authored content rejects preparation. A composed participant test
covers a structural reference discontinuity where one template cannot describe
all surviving instances. Tests also cover stale override removal and resource
failure without source mutation. All 1520 runtime tests, both TypeScript checks
and repository checks pass. Complete structural root orchestration, totals/header
cell settlement, dependent objects and public command publication remain open.

The private structural table root now composes workbook base projection, table
geometry, template rewriting, calculated-cell reconciliation and new headers.
Root-owned identity reservation validates collisions and advances only the
returned candidate counter. Per-sheet changes are reconciled against original
and final cells across multiple tables. Removed tables and columns are returned
as explicit downstream settlement inputs. Tests cover exact change replay,
reloadable insertion ownership, reference discontinuities, whole-table removal,
reservation failure and multiple tables sharing a sheet. All 1524 runtime tests,
both TypeScript checks and repository checks pass. Removed-owner references,
Pivot/chart dependents, totals settlement, calculation and public publication
remain required; this private result is not a complete publication candidate.

Structural table composition now invalidates removed table/column formula
references in original coordinates before moving cells. Ordinary formula rules
first receive per-instance programs, so implicit references retain historical
table membership through invalidation and subsequent movement. A regression
deletes one table while a neighboring table shifts into its old position: removed
explicit references become #REF, neighboring implicit cell/rule references remain
valid, and net changes replay exactly. All 1525 runtime tests, both TypeScript
checks and repository checks pass. Pivot/chart dependents, totals settlement and
complete public structural publication remain open.

Structural table preparation now applies existing dependent-owner deletion rules.
Charts remove retired explicit column selections (preserving empty selections),
detach sources on whole-table removal and retain presentation. Unused table Pivot
sources retire with the table. Active Pivot or slicer dependencies reject removal
of their table/fields, including manual Pivot definitions. Composed regressions
cover chart/source cleanup and rejected dependent deletions without source
mutation. All 1527 runtime tests, both TypeScript checks and repository checks
pass. This does not settle Pivot geometry, source range transforms or recalculation;
those, totals settlement and complete public structural publication remain open.

The structural table root now rematerializes totals from projected definitions
and incorporates those writes into exact net cell changes. Regressions cover
emptying/regrowing a table body, retained aggregate configuration, authored total
formula movement, cell formatting and totals-row deletion without promotion of
body cells. All 1529 runtime tests, both TypeScript checks and repository checks
pass. Pivot geometry/source transforms, named formula bases, final calculation
and public structural command integration remain unfinished.

Explicit Pivot region sources now project field coordinates, header ownership and
data coverage through structural edits. Stable field IDs survive movement;
inserted columns do not invent fields in an explicit schema. Empty record regions
remain valid, while removing every field retires an unused source. The private
structural root validates Pivot/slicer field dependencies before returning the
candidate. Tests cover projection, deleted headers, empty regions, resource
failure and root integration. All 1533 runtime tests, both TypeScript checks and
repository checks pass. Legacy range sources, Pivot output geometry, final
calculation and public structural command integration remain unfinished.

Pivot output anchors now move through structural edits in the private root. A
deleted anchor retains the report at the surviving deletion boundary, clamped to
the final axis extent; report/source identities and definitions remain intact.
Tests cover row movement, tail deletion, unaffected owners, resource failure and
composed report/source movement. All 1536 runtime tests, both TypeScript checks
and repository checks pass. Generated output must still be rebuilt and placement
validated. Legacy range sources, Pivot-scoped rules, final calculation and public
structural command integration remain open.

Non-formula Pivot conditional-format scopes now survive structural preparation.
Their stale coverage is cleared and regenerated from the moved report's semantic
result; optional anchors move or clamp to a surviving coordinate. A composed
regression verifies root preparation and scope settlement without publishing or
changing the source state. All 1537 runtime tests, both TypeScript checks and
repository checks pass. Formula-bearing Pivot scopes still reject structural
preparation pending per-instance semantics. Legacy range sources, generated
output validation and public structural command integration remain unfinished.

A private structural candidate stage now composes authored participants with full
calculation and normal workbook settlement under one budget and revision base.
Regressions verify relocated cross-sheet values, moved manual Pivot generated
output, rebuilt non-formula scope coverage, successful document reload, resource
rejection and no publication/source mutation. All 1539 runtime tests, both
TypeScript checks and repository checks pass. This is not yet a public command:
remaining structural owners (including legacy range sources and named formula
bases), formula Pivot scopes, authorization, final write validation and generated
placement checks remain required before publication.

The structural candidate now validates all final Pivot destinations after
calculation and workbook settlement, using the existing collision checks for
authored cells, spills, merges, tables, source regions and sibling reports. A
regression deletes a row inside retained manual Pivot output while an authored
cell below shifts into that output; preparation rejects without publication or
source mutation. All 1540 runtime tests, both TypeScript checks and repository
checks pass. Remaining structural owners, formula Pivot scopes, authorization,
final write validation and public command integration remain open.

Legacy Pivot range sources now project coordinates and surviving field identities
through structural edits. The root handles movement, row data changes and field
deletion with existing dependency checks. A focused participant accepts explicitly
reserved inserted field IDs; root allocation is still pending. Header deletion
rejects pending explicit schema conversion, preventing record-to-header promotion.
The full suite passed 1543 tests, followed by an additional passing integration
regression for source movement/revision advancement with retained manual capture
(1544 tests covered). Both TypeScript checks and repository checks pass. New-field
allocation, header conversion, formula Pivot scopes, remaining name semantics and
public command validation remain unfinished.

Inserted legacy Pivot range fields now receive root-reserved `pivot-field-*`
identities from a dedicated runtime cursor. Reload derives its lower bound from
live source schemas and retained manual captures; structural candidate preparation
also reserves those durable identities before allocation. Repeated insertion,
deletion and reinsertion advances the cursor without reusing retired IDs in the
active runtime. Tests cover live/historical identity reservation and composed
allocation. All 1546 runtime tests, both TypeScript checks and repository checks
pass. Newly inserted blank headers still follow normal source validity/refresh
policy; header deletion conversion, formula Pivot scopes, named formula semantics
and public structural command validation remain unfinished.

Deleting a legacy Pivot range header now captures its original settled field
names and IDs into an explicit region schema before structural projection.
Header-only schema resolution reads no body records and rejects invalid names
through the domain's existing rules. Manual and automatic Pivot regressions
preserve report results and reload the converted document; a domain regression
checks only two header reads for a million-row source. All 1548 runtime tests,
117 Pivot tests, runtime/Pivot TypeScript checks and repository checks pass.
Formula Pivot scopes, named formula semantics, authorization, final write
validation and public structural command integration remain unfinished.

The named-formula audit found uncharged per-use reference translation and parsing.
Calculation now charges original and translated expression lengths through the
shared terminal budget before parsing. Regressions cover a large named constant
and repeated expansion, asserting rejection without publication or source-version
changes. All 1550 runtime tests, both TypeScript checks and repository checks
pass. Structural named-formula bases remain unresolved; this closes a resource
accounting gap rather than completing name structural semantics.

Structural preparation now projects formula-name references that are absolute on
the edited axis and have fixed sheet meaning. It also moves or clamps their base
coordinates. Regressions verify calculated values and reload after movement.
Caller-relative coordinates and workbook-scoped implicit sheet references reject
preparation pending per-caller binding support; they no longer silently pass
through as stale templates. All 1552 runtime tests, both TypeScript checks and
repository checks pass. The rejection guard is an incomplete parity boundary,
not completion of structural name semantics. Formula Pivot scopes, authorization,
final write validation and public command integration also remain unfinished.

Single-use relative-name projection now distinguishes the physical caller sheet
from the name's reference-resolution sheet. Worksheet-scoped names can resolve
on one sheet while their caller moves on another; workbook-scoped names resolve
on each caller's sheet. Focused tests cover both movement directions and caller
deletion. All 1555 runtime tests, both TypeScript checks and repository checks
pass. This is a projection primitive only: persisted multi-caller binding programs,
runtime evaluation integration and name lifecycle handling remain required before
removing the structural relative-name rejection guard.

Compact structural bindings now optionally persist a reference-resolution host
distinct from their physical caller host. Partition analysis and formula replay
use the reference host, while coverage movement retains the physical owner.
Document decoding validates the optional host and rejects retained deleted owners.
A regression edits both sheets, serializes/decodes the program and verifies exact
formula replay. All 1556 runtime tests, both TypeScript checks and repository
checks pass. Named-formula ownership, lifecycle integration and evaluation still
need to adopt the representation before relative-name guards can be removed.

Name binding preparation now groups compact historical programs by caller sheet,
retaining the name's local or caller-dependent reference host. Extension composes
edits on either sheet without retaining workbook lookup callbacks. Tests compare
every surviving row with the independent single-use projection, verify repeated
edits and duplicate-owner rejection, and keep hundred-million-row coverage compact.
All 1560 runtime tests, both TypeScript checks and repository checks pass. These
are internal preparation types/functions only: document ownership/decoding,
new-sheet and uncovered-boundary authorship, lifecycle and runtime name evaluation
remain required before enabling relative names in structural commands.

Named binding decoding now verifies complete nonoverlapping caller-grid coverage,
unique caller ownership, original formula identity, scoped reference-host identity
and retained sheet-name history. It rejects accessors without invoking them.
Round-trip testing exposed extra caller-grid metadata leaking into target records;
name preparation/extension now project only target ID/name. All 1563 runtime tests,
both TypeScript checks and repository checks pass. The decoder is not yet wired
into the public name document model or runtime evaluator; lifecycle and coverage
completion remain required before enabling persisted named programs publicly.

Named-formula calculation now consumes per-caller historical bindings from the
internal authored name model. Resolution instantiates the retained program once;
worksheet-scoped names preserve the distinction between caller movement and the
reference worksheet. Regression coverage checks local/workbook scope, incremental
invalidation of the actual historical target, missing caller coverage, and blank
results. Invalid binding coverage escapes evaluator error conversion and aborts
preparation; resource-limit failures retain their existing rejection behavior.

This integration also exposed and fixed a shared formula evaluator defect: a
resolved blank (`null`) name was confused with a missing (`undefined`) name. Both
resolver-backed names and lexical name bindings now preserve blanks, with formula
package regression coverage. Verified: 1568 runtime tests, 207 formula tests,
runtime main/parity and formula TypeScript builds, repository checks, and diff
whitespace validation. Public named-binding decoding/lifecycle, complete new-caller
coverage, and syntactic dependency-order expansion remain unfinished; structural
relative-name guards remain in place.

Named-formula dependency ordering now shares `createNameFormulaReader` with
calculation. Both paths consume historical caller programs and charge formula
resolution against the same command budget; syntactic ordering no longer derives
references from a stale relative template. The reader owns only formula data and
its resolution cache, with no workbook or command mutation capability. Nested
worksheet-scoped names resolve from each nested evaluation sheet. Tests verify
that the ordered reference agrees with the evaluated target, and that a formula
at the historical target settles before its bound caller reads it. Verified:
1570 runtime tests, both runtime TypeScript builds, repository checks, and diff
whitespace validation. Named-binding public persistence and lifecycle coverage
remain open, as do the broader migration and parity gates.

Named programs now participate in the existing explicit formula lifecycle
traversal. Sheet/table/workbook renames and table-column transforms update retained
programs while preserving the name formula's slot identity. Sheet removal first
retires local definitions, preserves bound formula labels when relocating a
workbook name's authoring sheet, then removes deleted caller coverage and appends
reference invalidation to surviving programs. A renamed surviving sheet reusing
the deleted name cannot reconnect invalidated references. Bound names reject
rewrites without an explicit transform and calculation budget. Focused tests
cover sheet rename, deletion/name reuse, table/workbook rename, unchanged source
ownership, strict program decoding, and the missing-transform guard. Verified:
1575 runtime tests, both runtime TypeScript builds, repository checks, and diff
whitespace validation. New-sheet/grid-boundary coverage, name edit semantics,
public persistence, and structural command enablement remain unfinished.

Defined-name edits now retain historical caller programs for identical formula
submissions and metadata changes. Matching uses canonical formula text, base
coordinate, authoring-sheet identity, and the existing scoped storage key.
Retained range metadata remains owned by the previous definition; changing the
formula, base coordinate, or authoring sheet deliberately creates a fresh unbound
definition. Replacing a formula name with a rectangular range drops obsolete
programs. Tests verify idempotence, preserved historical resolution after comment
changes, fresh semantics for each definition change, and input ownership.
Verified: 1580 runtime tests, both runtime TypeScript builds, repository checks,
and diff whitespace validation. Public persistence and complete new-caller
coverage remain open; this does not enable structural relative-name commands.

Named caller programs now cover leading and trailing structural insertions.
Unlike a range-owned rule, a name applies throughout its caller sheet. Newly
inserted boundary cells therefore inherit from the nearest surviving caller after
structural projection, using the existing copy-program semantics. This preserves
rename/deletion history and avoids extrapolating the stale formula label. Both
initial structural preparation and subsequent program extension use this path;
other caller sheets retain their independently projected coverage. Tests cover
both boundaries on both axes, exact donor-relative formula resolution, strict
complete-coverage decoding, and a subsequent boundary insertion after a sheet
rename. Verified: 1583 runtime tests, both runtime TypeScript builds, repository
checks, and diff whitespace validation. New sheets, nonstructural grid growth,
public persistence, and final structural command integration remain open.

Nonstructural named caller growth now has a data-only preparation helper with
explicit previous and next grid dimensions. It validates complete original
coverage, rejects shrinkage, retains existing programs, and copies resolved edge
histories into added rows and columns. Row growth precedes column growth so the
new corner is covered exactly once, without cell enumeration or structural
reference movement. Tests compare every cell in a small grown grid with its
independent donor formula, validate full codec coverage, retain renamed qualifiers,
exercise a 100-million-by-100-million grid with fewer than twenty programs, and
reject missing/duplicate original coverage. Verified: 1586 runtime tests, both
runtime TypeScript builds, repository checks, and diff whitespace validation.
The helper is not yet integrated into command/calculation/Pivot grid-growth
orchestration. Integration must supply authoritative previous dimensions rather
than infer them from surviving bindings, which could disguise missing coverage.
New-sheet semantics and public persistence remain incomplete.

Named caller grid growth is now composed using explicit previous and next sheet
dimensions in cell writes, formatting, borders, calculated spill extent growth,
and Pivot movement/refresh installation. Caller history is extended before new
cell formulas evaluate; spill-driven extent expansion settles coverage before the
candidate returns. Batch members use their own immediate prior dimensions, avoiding
repeated growth against the outer command base. The name-catalog helper rejects
missing/duplicate caller owners for growing sheets and retains unbound definitions.
Integration tests cover a batch growing two sheets followed by a named formula
read in the added area, formatting growth across both axes, spill growth, complete
codec coverage, and absence of publication during preparation. Full testing found
and removed an inappropriate cell-read charge for grid-metadata comparison;
existing cumulative resource tests pass. Verified: 1589 runtime tests, both runtime
TypeScript builds, repository checks, and diff whitespace validation. New-sheet
coverage, public persistence, structural command completion, and consumer migration
remain open; focused bound-name Pivot growth scenarios still need coverage.

Focused bound-name Pivot growth scenarios now cover both report movement and
refresh installation. The report starts at a valid edge anchor and expands both
grid axes. Tests verify unchanged historical caller resolution, inherited new
corner resolution, complete named-program decoding against final dimensions,
and preservation of the input document/programs. Both paths pass without further
implementation changes. Verified: 1591 runtime tests, both runtime TypeScript
builds, repository checks, and diff whitespace validation. This closes the
focused Pivot growth verification gap noted above; new-sheet semantics, public
persistence, final structural integration, and consumer migration remain open.

New sheets now receive complete named-formula caller coverage during sheet
creation. This required correcting the earlier rule-slot analogy: a name has one
current authored formula (`refersTo`/`baseCell`), while existing callers may retain
older formula bases in their programs. Lifecycle traversal now updates both the
current definition and historical programs; the named codec validates program
scope, ownership, geometry, and sheet history without requiring historical formula
text to equal the current definition. Rule formula slots retain their existing
separate semantics. This supersedes earlier notes describing name `refersTo` as an
unchanging slot identity.

Sheet creation validates existing caller coverage, then adds one identity program
from the current definition for the new sheet, using the local scope sheet or new
caller sheet as its reference host. Existing programs remain untouched. Integration
tests rename a sheet, create another, and evaluate local/workbook names in a batch:
new callers use current semantics while old callers retain historical results.
Lifecycle tests now also verify current formula text after sheet/table/workbook
rename and sheet deletion. Verified: 1593 runtime tests, both runtime TypeScript
builds, repository checks, and diff whitespace validation. Public persistence,
structural default-definition projection, complete structural/transfer commands,
and consumer migration remain unfinished.

The public document name decoder now accepts and validates complete historical
caller bindings, using decoded worksheet identities/names and dimensions. Public
load/re-export tests cover historical values, rename followed by sheet creation,
new versus existing caller results, exact undo, and rejection of incomplete caller
ownership. This closes the named-binding format-neutral persistence wiring gap;
it does not establish complete external adapter parity.

Reconstruction exposed a separate scoped-name evaluation bug. A name changing its
reference sheet caused calculation to seek retained time/entropy at the scoped
coordinate instead of the originating authored formula cell. Evaluation contexts
now track those two locations separately through nested names. A public reload
test checks a nested worksheet-scoped name using RAND and NOW, preserving the
captured result exactly. Verified: 1596 runtime tests, both runtime TypeScript
builds, repository checks, and diff whitespace validation. Structural current-name
projection, full structural/transfer commands, adapter parity, and consumer
migration remain unfinished.

Private structural preparation now supports caller-dependent named formulas.
It creates or extends per-sheet historical programs, and separately projects the
current definition and authoring base for new callers. Workbook-scoped default
projection uses the authoring sheet; existing caller programs retain their own
reference hosts. Absolute caller-independent names retain the direct projection
path. The former relative-name rejection is removed from this private stage.
Tests cover repeated edits on different sheets, preserved historical values,
updated current text, reload and new-sheet evaluation, and deletion invalidating
only affected callers while preserving neighboring results.

Data-validation named expressions also now use the shared name-formula reader;
previously this independent path translated the current template and could approve
a write that contradicted the historical value shown by calculation. A public
loaded-workbook test verifies rejection and unchanged document state. Verified:
1598 runtime tests, both runtime TypeScript builds, repository checks, and diff
whitespace validation. Conditional-format named expressions still need equivalent
historical reader integration. Formula Pivot scopes, final structural authorization
and write validation, public structural/transfer commands, adapter parity, and
consumer migration remain open.

Conditional-format named expressions now use a narrow optional formula resolver,
connected by the runtime to its shared historical name reader. Resolved expressions
are already instantiated and are not shifted a second time. The conditional-format
package remains independent of workbook history representation. Cache scoping now
includes name-resolver identity so changed name histories cannot reuse stale visual
thresholds. Read-failure scopes also recognize this resolver when it is the only
host capability; failure tests exposed and corrected that registration omission.
Tests cover public load/reload formatting agreement with historical calculation,
no double shifting, named threshold cache isolation, error propagation, and cache
recovery after a failed resolution. Verified: 1599 runtime tests, 50 conditional-
formatting tests, runtime main/parity and conditional-formatting TypeScript builds,
repository checks, and diff whitespace validation. Structural Pivot formula scopes,
final structural authorization/write validation, full transfer commands, adapter
parity, and consumer migration remain open.

Pivot-scoped formula formatting now captures its effective anchor when coverage
first materializes and retains that basis through later membership changes. Before
this change, an omitted anchor was repeatedly inferred from the current first
covered cell, so inserting another measure before the scoped measure could make
a relative formula read the wrong measure. A regression inserts a count measure
before a sum and verifies the sum rule still reads the sum cell; another covers
empty scope disappearance/reappearance without rebasing. Verified: 1601 runtime
tests, both runtime TypeScript builds, repository checks, and diff whitespace
validation. Full structural Pivot formula programs remain guarded. Cross-sheet
movement into smaller grids must also preserve and validate historical anchors;
that path needs focused follow-up before claiming scope lifecycle completion.
Final structural/transfer commands, adapter parity, and consumer migration remain
open.

Historical Pivot formula anchors now survive moves into smaller worksheets.
The document decoder accepts safe historical coordinates for scoped rules, while
command preparation permits only an exactly retained prior anchor outside the
current grid and only when scope identity is unchanged. Newly supplied out-of-grid
anchors still fail normal validation. This also permits metadata/style edits to a
moved rule without discarding or rebasing its formula. An end-to-end test grows the
source report sheet, authors its relative formula, moves the report into a smaller
sheet, reloads, verifies formatting, edits styling, reloads again, rejects a new
invalid anchor, and restores exact document history. Verified: 1602 runtime tests,
both runtime TypeScript builds, repository checks, and diff whitespace validation.
The previously noted smaller-grid anchor lifecycle gap is covered; full structural
Pivot formula programs, final structural/transfer commands, adapter parity, and
consumer migration remain open.

A generated Pivot formula caller now has an explicit single-instance structural
projection, separate from ordinary worksheet-cell survival. It instantiates the
old formula at the old report offset, rewrites worksheet references through the
edit, and moves the caller by the report-origin displacement. The report-anchor
participant and this projection share one validated origin-mapping function.
Tests cover a deleted physical caller row, a deleted report origin, independently
deleted external references, and coordinate overflow. Verified: 1606 runtime tests,
both runtime TypeScript builds, repository checks, and diff whitespace validation.
This is an internal primitive, not enabled scoped structural formatting. Compact
program composition, refreshed semantic membership, and references to generated
output still require explicit owner handling before removing the scope guard.
Full structural/transfer commands, adapter parity, and consumer migration remain
open.

Generated Pivot formulas now have an internal compact history program shared
across report offsets. The program owns an original formula/report basis and an
ordered structural transform list. Resolution instantiates once at the requested
original offset, then replays reference edits and report-origin movement, without
materializing the report population or deleting generated callers as worksheet
cells. Tests cover multiple edits across report and reference sheets, column
movement, distant generated offsets, immutable input ownership, and replay budget
failure. Verified: 1609 runtime tests, both runtime TypeScript builds, repository
checks, and diff whitespace validation. The program remains internal and is not
yet attached to scoped formatting: semantic membership, generated-reference
ownership, lifecycle transforms, and persistence must compose before removing the
structural scope guard. Full structural/transfer commands, adapter parity, and
consumer migration remain open.

Pivot formula programs now retain ordered reference lifecycle transforms alongside
structural edits. Replay delegates reference rewriting to the existing formula
binding machinery and updates the current host name before subsequent structural
steps. Shared lifecycle dispatch now serves ordinary bound rules/names and Pivot
program validation. Deleting the report host requires retiring its scope; retained
program construction rejects that operation. Tests cover rename between structural
edits, deleted-sheet name reuse without reference reconnection, and table/workbook
renames. Verified: 1611 runtime tests, both runtime TypeScript builds, repository
checks, and diff whitespace validation. Scoped ownership attachment, report moves,
semantic membership, generated-reference handling, and persistence still need
composition before enabling structural Pivot formatting. Full structural/transfer
commands, adapter parity, and consumer migration remain open.

Pivot formula programs now include explicit report movement. Relative references
translate with the report displacement and implicit references use its current
host sheet. Placement can be recovered independently of formula evaluation by
replaying origin/host changes. Host-deletion validation now uses that current
placement rather than the original basis, permitting deletion of a former host
while permanently invalidating explicit references to it. Tests cover cross-sheet
movement, subsequent structural edits on the new host, old-host deletion, current-
host rejection, no-op movement, and input preservation. Verified: 1612 runtime
tests, both runtime TypeScript builds, repository checks, and diff whitespace
validation. These are internal programs; scoped ownership/membership, generated-
reference handling, and persistence must still be integrated before enabling
structural Pivot formatting. Full structural/transfer commands, adapter parity,
and consumer migration remain open.

Pivot formula programs now have an internal strict document decoder. It reads
plain records and descriptor-based transform arrays, validates structural splices,
reuses lifecycle decoding, tracks host names and report origins in order, and
requires final placement to agree with the owning report. Output is independently
owned. Tests cover round-trip formula results after structural edits/rename/move/
deletion, wrong final ownership, malformed history/splices, retained deleted hosts,
accessor rejection without invocation, and decoding budgets. Verified: 1615 runtime
tests, both runtime TypeScript builds, repository checks, and diff whitespace
validation. The codec is not yet wired into scoped rule persistence. Operand slots,
semantic membership, generated-reference handling, and rule-wide threshold anchor
semantics remain necessary before structural Pivot formatting can be enabled.
Full structural/transfer commands, adapter parity, and consumer migration remain
open.

Pivot rule formula metadata now has an internal scope/operand contract and strict
decoder. Report and measure identity must match the resolved owner, every distinct
condition formula must have exactly one program, and each program must replay to
the report's current placement. Equal operand labels share a program; historical
bases remain independent of labels. Tests cover moved-report evaluation, owned
output, scope/placement mismatch, missing/duplicate/stale slots, accessors, and
decoding budgets. This is not yet attached to public authored rules or document
loading; semantic membership, generated-reference semantics, threshold anchors,
and root integration remain open before structural Pivot formatting is enabled.
Verified: 1620 runtime tests across 239 files with two workers, both runtime
TypeScript builds, repository checks, and diff whitespace validation. The default
concurrent run hit five-second timeouts in three existing sequence tests; the
bounded-worker full rerun passed without changing test timeouts.

An internal Pivot rule formula reader now composes the strict scope/operand codec
with semantic measure coverage and program replay. Each reader captures one
settled layout and placement; later input changes cannot alter its callers. Reads
reject missing formula slots and cells outside that measure's current result.
Removed or empty measures retain validated programs but authorize no callers,
and reappearing measures reuse history. Tests exercise changed membership, snapshot
isolation, historical formula results, removed/empty/reappearing measures, foreign
report identity, and invalid coordinates. This generated-cell port deliberately
does not implement rule-wide threshold anchors and is not yet connected to the
public format reader. Threshold semantics and generated-reference handling remain
required for root integration. Verified: 1624 runtime tests across 240 files with
two workers, both runtime TypeScript builds, repository checks, and diff whitespace
validation.

The conditional-format formula resolver now receives an explicit evaluation kind:
`cell` for formula conditions and per-cell operands, `ruleThreshold` for color-scale,
data-bar, and icon-set thresholds. Thresholds still evaluate once at their retained
rule anchor, which can lie outside generated coverage. This removes ambiguity at
the host port so later Pivot composition can enforce generated membership without
misclassifying a rule-wide evaluation. Six regressions cover the per-cell paths,
all visual threshold paths (including midpoint), outside-coverage anchors, and
cached threshold reuse. Verified: 56 conditional-formatting tests and its build;
1624 runtime tests with two workers, both runtime TypeScript builds, repository
checks, and diff whitespace validation. Pivot threshold history and public root
wiring remain open.

Pivot formula history now has a separate threshold interpreter. It starts at the
original formula anchor without report-relative instantiation, retains that anchor
on report movement, updates the implicit host, and applies structural/reference
lifecycle edits in order. Deleted anchors survive at the deletion boundary while
deleted references stay broken. Historical anchors beyond a smaller destination
grid use reference-coordinate projection rather than cell-index validation.
The scoped formula reader now exposes a distinct threshold method returning both
formula and evaluation coordinate, and rejects calls through the wrong evaluation
path. Tests cover movement, structural edits, rename/deletion tombstones, outside-
grid anchors, resource limits, empty membership, and method misuse. This supersedes
the earlier reader's generated-cell-only limitation. Public evaluation still needs
to consume the returned threshold coordinate, and generated-reference semantics,
persistence/root integration, and full structural/transfer commands remain open.
Verified: 1628 runtime tests across 241 files with two workers, both runtime
TypeScript builds, repository checks, and diff whitespace validation.

Conditional-format resolution now accepts either instantiated formula text or an
owned evaluation result containing formula text and its coordinate. Thresholds
use the returned coordinate for evaluation, nested relative names, and random
context; per-cell resolution rejects a changed caller. The evaluator copies the
coordinate before other host callbacks and avoids a second reference translation.
Invalid coordinates propagate through the guarded read boundary without caching
failed statistics. Tests cover coordinate ownership, nested-name/random context,
reference translation, invalid results/cache recovery, and direct consumption of
the Pivot threshold reader by conditional evaluation. Public workbook metadata,
document loading, lifecycle composition, and generated-reference semantics still
need integration before enabling structural Pivot formula commands. Verified: 59
conditional-formatting tests and its build; 1629 runtime tests across 241 files
with two workers; both runtime TypeScript builds, repository checks, and diff
whitespace validation.

Pivot rule definition edits now have an internal history-preserving operation.
It validates the previous scope and complete operand set, retains surviving
programs when scope/anchor are unchanged, creates new operands at the current
basis, and removes obsolete slots. Repeated formula labels still share one
program. An explicit anchor or scope change resets history; a placement change
must first pass through report lifecycle composition instead of being silently
treated as an edit. Tests cover preservation/new operands, repeated/removed
operands, explicit rebasing, unsynchronized movement, and corrupt prior metadata.
The authored-rule field, document loading, lifecycle participants, and root reader
are not yet wired together; the helper does not change public command behavior.
Verified: 1633 runtime tests across 242 files with two workers, both runtime
TypeScript builds, repository checks, and diff whitespace validation.

Pivot rule history now has an internal lifecycle composition operation that
validates the old owner and complete slots, transforms every operand under one
budget, and validates the final placement before returning owned metadata. It
handles report movement, structural edits, and reference lifecycle changes while
retaining operand labels and semantic scope. Tests compose insert/rename/move/
old-host deletion and verify both generated-cell and threshold results; they also
cover inconsistent final placement, scope replacement, current-host deletion,
resource rejection/input preservation, missing operands, and no-op movement.
This completes the internal rule-wide lifecycle operation, not its root wiring;
public metadata/loading integration and generated-reference semantics remain open.
Verified: 1636 runtime tests across 243 files with two workers, both runtime
TypeScript builds, repository checks, and diff whitespace validation.

Pivot formula history is now attached to authored conditional-format rules as
`pivotFormulas` and connected to the public lifecycle. Scope settlement initializes
programs after the first effective formula anchor exists and moves retained
programs with reports. Rule editing preserves or resets them through the scoped
edit operation; reference lifecycle changes rewrite programs while preserving
operand labels. The candidate format reader composes semantic measure membership
and explicit threshold evaluation from these programs. Document sheet decoding
validates their scope, operands, and host; post-reconstruction consumer validation
checks actual report placement and the retained rule anchor before runtime creation.
Public tests exercise rename/move/save/load/style-edit/evaluation/undo and reject
missing operands, foreign measures, corrupt placement, and missing/inconsistent
anchors. This supersedes earlier notes saying authored metadata, loading, and
format reads were unwired. Structural Pivot formula commands remain gated pending
generated-reference semantics and complete structural composition; broad transfer,
adapter parity, consumer migration, and legacy retirement are still unfinished.
Verified: 1638 runtime tests across 243 files with two workers, both runtime
TypeScript builds, 39 native-format tests and its build, repository checks, and
diff whitespace validation.

Generated-reference structural geometry now has an internal exact-union mapper.
It separates a reference rectangle by generated-region ownership, translates
generated pieces with their report origins, applies the worksheet splice to the
remaining pieces, and coalesces the resulting union without filling gaps. Source
ownership must be unambiguous and coordinates must remain safe. Work is charged
by regions/pieces rather than referenced cells. Tests cover deleted generated
rows, mixed ownership with disjoint destinations, an independent per-cell deletion
oracle, huge compact rectangles, overlapping owners, and coordinate overflow.
Formula syntax must still represent the returned unions and structural history
must capture the owner mappings before this can replace worksheet-only reference
rewriting. Structural Pivot formula commands remain gated. Verified: 1642 runtime
tests across 244 files with two workers, both runtime TypeScript builds, repository
checks, and diff whitespace validation.

Formula coordinate rewriting now accepts exact area unions. Multiple areas are
serialized as one parenthesized reference expression, preserving function argument
count, sheet qualification, and endpoint absolute flags. Single-area rewrites keep
the existing syntax-preserving path; empty unions become broken references and
single-cell references cannot expand into unions. A runtime helper now composes
generated-owner geometry with this syntax layer, restoring reversed endpoint
direction in each area. Tests inspect the parsed union argument, qualification,
single/empty projections, mixed-owner formulas, reversed anchors, and evaluation
that excludes a deliberately populated gap between resulting areas. Captured
owner mappings still need structural program persistence and command composition;
structural Pivot formula commands remain gated. Verified: 122 formula-language
tests and its build, 1646 runtime tests across 245 files with two workers, both
runtime TypeScript builds, repository checks, and diff whitespace validation.

Pivot structural formula programs now capture optional generated-reference region
mappings on each structural step. Both generated-cell and threshold interpreters
use those retained mappings when rewriting references, including exact unions;
later layout changes cannot mutate their history. Strict decoding validates plain
data, unique/nonoverlapping source owners, source-axis bounds, safe extents, and
destinations following the recorded splice. The rule-wide lifecycle operation
forwards the mappings. Tests round-trip successive structural edits plus a rename,
verify generated-cell and threshold formulas, prove input ownership, and reject
inconsistent/overlapping/accessor metadata and resource exhaustion. Structural root
composition must still capture and pass these regions and update all formula
owners; public structural commands remain gated. Verified: 1650 runtime tests
across 246 files with two workers, both runtime TypeScript builds, repository
checks, and diff whitespace validation.

Private structural root composition now captures target-sheet generated regions
from retained Pivot results and passes them into authored cell formula rewriting
and scoped Pivot conditional-format preparation. Scoped rules extend their saved
programs with the structural mapping, project their threshold anchor, and defer
coverage to settled measure membership. Root settlement recognizes the already
projected placement and avoids adding a second copy-relative move. Tests delete a
worksheet row inside a report and then insert inside it, checking retained external
cell references and formatting after save/load; a leading insertion checks the
single structural transform and moved anchor. Retained formula-free scope anchors
outside a smaller grid now project in reference space and reject overflow. Low-level
preparation without retained owner context still rejects scoped formulas. Ordinary
CF/DV/name programs and table templates still need generated-reference composition,
and initially empty scopes without a formula basis need a settled policy. Public
structural commands, final authorization/write validation, transfers, adapters,
consumer migration, and legacy retirement remain unfinished. Verified: 1653
runtime tests across 246 files with two workers, both runtime TypeScript builds,
repository checks, and diff whitespace validation.

Shared structural formula bindings now retain optional generated-region mappings
and replay them through the generated-aware reference mapper. Their document codec
uses the same strict historical region validation as Pivot programs. Structural
root preparation forwards captured regions to ordinary conditional formatting,
data validation, and per-caller named formulas; current named definitions also use
the generated-aware rewrite for newly authored callers. Empty mappings are omitted
from shared histories. An integration regression deletes a worksheet row inside a
Pivot, round-trips the candidate, and verifies the named value, ordinary formatting,
and rejecting/accepting validation writes; corrupt saved region destinations are
rejected. This supersedes the earlier gap for CF/DV/name formula programs. Table
templates, initially empty scope bases, complete structural authorization/write
validation, transfers, adapters, consumer migration, and retirement remain open.
Verified: 1654 runtime tests across 246 files with two workers, both runtime
TypeScript builds, repository checks, and diff whitespace validation.

Structural table preparation now forwards captured generated regions into the
calculated-column template, custom-total formula, and retained direct-total
override rewrites. Existing cell formulas and future-row templates therefore use
the same generated-owner reference semantics. Tests cover all three stored formula
forms and an integrated Pivot-row deletion followed by save/load and a later table
resize, verifying the added row and relocated total still read the Pivot value.
This closes the earlier table-template forwarding gap. Initially empty scoped
formula bases, the remaining structural owner audit, final authorization/write
validation, public structural commands, transfers, adapters, consumer migration,
and legacy retirement remain open. Verified: 1656 runtime tests across 246 files
with two workers, both runtime TypeScript builds, repository checks, and diff
whitespace validation.

Initially empty Pivot formula scopes now acquire a deterministic basis at initial
settlement: an explicit formula anchor takes precedence, then the first current
measure cell, then the report origin when there is no measure coverage. Their
formula programs exist before subsequent edits or first population, so neither
refresh nor structural preparation has to invent a later basis. Low-level
structural preparation applies the same fallback when supplied retained owner
context. Regressions cover a truly empty measure (grand totals disabled), both
default and explicit anchors, structural insertion, save/load, first population,
relative formula evaluation, and reload without rebasing. This supersedes the
earlier unresolved empty-scope basis policy. Public structural commands and their
remaining owner/authorization/write-validation audit, transfers, adapters,
consumer migration, and retirement remain unfinished. Verified: 1658 runtime tests
across 246 files with two workers, both runtime TypeScript builds, repository
checks, and diff whitespace validation.

Structural candidate preparation now checks source worksheet protection before
identity scanning or coordinate changes. Insertions require the matching axis
permission; deletions additionally require editable coverage of the entire removed
band, including blank cells locked by default. Open editable ranges and explicitly
unlocked authored cells form an exact measured union; password ranges do not grant
access. BigInt area comparison avoids precision loss and no blank-cell enumeration
is required. Tests cover permission isolation, duplicate/incomplete coverage,
password-range exclusion, sparse unlocked cells, a logical deletion band of nearly 10^18 cells under a small work budget, and authorization against the original
snapshot rather than projected ranges. This fills the source-protection gap;
remaining structural owner/final-write validation and public command integration,
transfers, adapters, consumer migration, and retirement remain unfinished.
Verified: 1662 runtime tests across 247 files with two workers, both runtime
TypeScript builds, repository checks, and diff whitespace validation.

Structural write-validation provenance now has an explicit splice step. The private
structural root returns the validated source-axis transform; final command-write
validation projects pending explicit inputs through insertions and deletions,
retires deleted inputs, and composes with later writes, merges, and sorts. Moving
existing cells does not create new validation targets. Six focused cases cover
both axes, deletion/reinsertion, destination overwrite, merge/sort composition,
and the private root receipt. All 1668 runtime tests (248 files), both runtime
TypeScript checks, repository checks, and whitespace validation pass. Public
structural dispatch remains outstanding.

The development runtime now exposes `sheet.spliceAxis` with explicit row/column,
insertion/deletion, index, and count. Dispatch uses the existing structural
candidate pipeline and carries its validation provenance through the outer batch
boundary. Source protection is checked before projection; final input validation
still runs once before publication. Public API tests exercise both axes, formula
relocation, native document reload, exact undo/redo, rejected-batch snapshot and
notification isolation, surviving/deleted write intents, and source protection.
This supersedes the outstanding dispatcher integration above. Structural owner
parity and generated-reference semantics for rectangular names, charts, and
hyperlinks still require audit; transfer commands and consumer migration remain
open. Verified: all 1674 runtime tests across 249 files, both runtime TypeScript
checks, repository checks, and whitespace validation.

Chart single-cell text sources now consume captured generated-reference regions
at the structural root. Series names, chart titles, and all axis titles preserve
references inside retained Pivot output when the worksheet band is deleted, and
translate with the report origin on either axis. Ordinary deleted worksheet cell
sources still detach. Focused tests cover both behaviors and public-command
save/load plus exact undo. Rectangular chart sources, rectangular names, and
hyperlinks still use single-rectangle contracts; representing a reference split
between generated and authored cells remains an open contract/consumer migration
item, not covered by this single-cell fix. Verified: 1677 runtime tests across
249 files, both runtime TypeScript checks, repository checks, and whitespace
validation pass.

A private `AreaReference` contract now represents exact cell membership on one
worksheet using normalized disjoint rectangles, with traversal order left to the
consumer. Its strict owned-data decoder rejects unknown record/array fields,
accessors, sparse arrays, invalid coordinates, and reversed rectangles; it
canonicalizes overlaps without bounding-box expansion. Structural projection
preserves captured generated ownership, transforms authored pieces, returns null
for complete removal, and composes across serialized references and later edits.
Chart single-cell structural references now use this common transform. Focused
tests cover ownership, malformed input, gaps, repeated edits, removal, unrelated
sheets, and billion-by-billion compact coverage with bounded work. This establishes
the shared contract; chart range, named-range, hyperlink document types and their
readers have not yet migrated and multi-area consumer parity remains open.
Verified: 1681 runtime tests across 250 files, both runtime TypeScript checks,
repository checks, and whitespace validation.

Chart rectangular sources now use runtime-owned chart types with an explicit
exclusive `range`/`areas` contract, exposed through commands, snapshots, and the
runtime document. Existing single-rectangle documents keep their compact shape;
multiple areas preserve exact membership and canonicalize back to one rectangle
when later edits close the gap. All explicit range source families (primary,
category, values, X values, and bubble size) use captured generated ownership in
structural projection. Document decoding checks sheet existence, membership
shape, grid bounds, ownership, and budgets; mixed range/areas input rejects.
Public structural tests and native byte round-trips cover persistence and later
edits, with exact undo retained. Legacy core/chart types are unchanged. Chart data
traversal/rendering must still migrate to this new contract with the consumer
migration; this does not establish rendered multi-area chart parity. Named-range
and hyperlink migration remain open. Verified: 1684 runtime tests (250 files),
40 native-format tests (9 files), both runtime TypeScript checks, the native-format
build, repository checks, and whitespace validation.

Hyperlink range targets now have a runtime-owned exclusive `range`/`areas`
contract exposed by cell annotations, snapshots, and runtime documents. The
strict decoder owns area membership while preserving display/tooltip metadata
and permitting unresolved target sheet identities, consistent with prior link
semantics. Structural preparation forwards captured generated ownership through
both local relocated cells and remote hosts exactly once. Split membership stays
exact; complete target removal drops only the hyperlink. Directed single ranges
retain endpoint direction when the result is still one rectangle. Shared
calculation libraries now receive a cell projection without navigation, note, or
comment metadata so their core cell contracts do not constrain runtime link data.
Tests cover decoder ownership/rejection/budgets, split and removed targets, public
local/cross-sheet edits, load, exact undo, and native byte persistence. Consumer
navigation/selection still needs migration to multiple areas; named-range and
broader app/session migration remain outstanding. Verified: all 1687 runtime
tests (250 files), 41 native-format tests (9 files), both runtime TypeScript
checks, native-format build, repository checks, and whitespace validation.

Named-reference consumer audit found and fixed data-validation lists rejecting
valid formula names whose result is a union of references. The validation formula
host now retains each result area's worksheet and bounds. The list reader accepts
multiple areas, validates all sheets/bounds and reserves full traversal before
display reads, preserves area order, and keeps existing display-value deduplication.
It does not fill gaps between areas. Public tests cover union members, rejection
of intervening cells, and remote-sheet source updates later in the same atomic
batch. Focused reader tests verify no partial display reads on a later missing
sheet or exhausted budget. Stored rectangular names have not yet migrated to
multi-area targets; this fixes an existing formula-name consumer prerequisite.
Verified: 1690 runtime tests across 250 files, both runtime TypeScript checks,
repository checks, and whitespace validation.

Rectangular named targets now preserve generated/authored membership during
structural edits. A still-rectangular target retains its range form; a split
becomes a fully qualified absolute reference-union expression using the existing
formula-name representation. This is canonical authored reference data, not a
second area cache paired with a bounding rectangle. Existing formula names are
projected before newly split rectangles are converted, preventing double edits.
Name scope, identity, and comments survive. Chart name-source lifecycle/decoding
now accepts static qualified absolute reference expressions while continuing to
detach unresolved or computed names. Public integration covers aggregate
calculation, validation choices, excluded gap values, chart identity, document
reload, and exact undo; native bytes preserve static union names and their charts.
Rendering/navigation consumers still need the broader reference-expression
migration, and complete structural/transfer parity remains under audit. Verified:
1692 runtime tests (251 files), 42 native-format tests (9 files), both runtime
TypeScript checks, native-format build, repository checks, and whitespace validation.

Published snapshots now expose `staticNamedReference(sheetId, name)`, returning
owned ordered areas with worksheet identities or explicit missing/deleted/nonstatic
reasons. Rectangular targets and qualified absolute reference expressions resolve
without reading cell values or applying grid placement. Expression area order and
repetition are retained; reversed endpoints normalize within each area. Scope
lookup uses the captured catalog, so later edits cannot alter old snapshot results.
The static-expression parser now supplies geometry as well as chart eligibility.
Names with caller-specific historical bindings are conservatively nonstatic rather
than substituting their current template; chart eligibility applies the same guard.
Tests cover cross-sheet targets, scope, ownership, snapshot stability, missing
sheets, computed/bound names, and compact billion-row logical references. This
provides a consumer read contract; rendering and navigation integration remain
part of the wider session/app migration. Verified: 1696 runtime tests (252
files), 42 native-format tests (9 files), both runtime TypeScript checks,
native-format build, repository checks, and whitespace validation.

Structural named-target audit corrected the generated-region path rebuilding
unchanged names and normalizing directed endpoints merely because any Pivot
output existed on the sheet. Single-rectangle projections now restore both
endpoint directions and reuse the original definition/catalog when equal. Tests
compare generated-aware and ordinary projection for unrelated owners across both
axes and insert/delete operations, and verify retained-output survival/movement.
This prevents unrelated feature presence from creating false name changes and
preserves the existing directed-range document contract. Verified: 1698 runtime
tests (252 files), both runtime TypeScript checks, repository checks, and
whitespace validation.

Snapshots now expose `referenceCells(areas)` as a dense multi-area read for
positional consumers such as chart series. Each result retains its sheet identity,
normalized area boundary, and row-major coordinates; absent cells are explicit
null entries rather than omitted positions. Area order and repetition survive,
and gaps outside the requested areas are never read. Root composition shares a
single read budget across all areas. The reader validates the complete request
and reserves aggregate traversal before content reads, rejecting missing sheets,
out-of-grid ranges, oversized unions, sparse arrays, and accessor entries. Tests
cover formula/annotation content, positional blanks, cross-sheet areas, ownership,
old-snapshot stability, preflight, and aggregate limits. Chart derivation/rendering
still needs integration; this supplies its required dense reference read contract.
Verified: 1701 runtime tests (253 files), both runtime TypeScript checks,
repository checks, and whitespace validation.

A private chart-reference vector stage now consumes decoded exact range/area
sources through the dense snapshot read contract. It concatenates one-dimensional
areas in authored order, retains original logical point indexes and worksheet
coordinates, preserves blank/error/text positions as null numeric samples, and
keeps original cells available for category/label derivation. It reserves the
aggregate request before reading and rejects two-dimensional vector sources or
truncated/misaligned read results instead of shifting related points. Tests run
against real snapshot content with split/repeated sources and independently check
preflight/alignment failures. This stage is not yet a complete chart read model:
visibility masks, source-generated series, labels, final chart assembly, and
renderer integration remain outstanding. Verified: 1704 runtime tests (254
files), both runtime TypeScript checks, repository checks, and whitespace
validation.

A private chart-vector visibility stage now intersects masks across equal-length
vectors within one caller-selected alignment group, preserving original point
indexes and blank/error positions. Different lengths keep separate masks for the
final assembler's explicit length policy. Filtering, manually hidden rows, and
hidden columns are independent read capabilities; the established engine default
is preserved: data is included unless its option is explicitly false. Explicit
inclusion bypasses the corresponding queries. Already-projected input indexes
reject to prevent accidental double projection. Tests compose dense snapshot
vectors with cross-sheet visibility and cover mask intersection, inclusion flags,
defaults, separate lengths, ownership, and budgets. Root visibility wiring,
source-generated series, and final chart assembly/rendering remain unfinished.
Verified: 1707 runtime tests (255 files), both runtime TypeScript checks,
repository checks, and whitespace validation.

Private chart read composition now binds dense area reading, vector construction,
and aligned visibility to one captured workbook version and one shared operation
budget. It reads settled filter exclusions, manual row/column visibility, and
collapsed row/column outlines through narrow read capabilities. Outline traversal
consumes the same budget; no feature receives command or publication authority.
Integration tests use real filter, axis-visibility, and outline commands, verify
old-version stability after expansion, retain default inclusion behavior, and
prove a budget cannot be independently reset between stages. Final chart source
assembly, labels/presentation, and renderer/session integration remain open.
Verified: 1710 runtime tests (256 files), both runtime TypeScript checks,
repository checks, and whitespace validation.

Private explicit-series assembly now produces semantic point records owning Y,
optional X, and optional bubble-size samples by original source index. This avoids
pairing unrelated points by shortened-array offset. Explicit scatter/bubble X
sources restrict output to surviving X/Y pairs; absent size samples remain absent
on their own point. Ordered unique positions and complete requested source reads
are checked. Name/color precedence and presentation identity are preserved.
Root composition joins this assembler to captured-state vectors/visibility and
cell-derived names under one budget. Tests cover different-length filtered X/Y,
blank samples, source ownership, fallback/presentation precedence, malformed reads,
and old-version label stability. This is still private: source-generated series,
chart-wide categories/grouping, labels beyond series names, and renderer/session
integration remain unfinished. Verified: 1714 runtime tests (257 files), both
runtime TypeScript checks, repository checks, and whitespace validation.

Explicit range-series routing now excludes source-index specs in its type contract
and rejects them at runtime before reading fallback values. Authored source-index
precedence therefore cannot silently become explicit-range precedence at this
boundary. Regression coverage includes index zero, invalid fallback sheets, and
missing name sheets with explicit-name precedence. Plain cell/reference read
contracts now live in the model layer, removing the chart feature's dependency
on the snapshot factory. Verified: 1716 runtime tests (257 files), both runtime
TypeScript checks, repository checks, and diff whitespace checks. Complete chart
source selection and consumer integration remain open.

Chart source matrix assembly now derives categories and source-indexed numeric
series from an explicit logical cell matrix. It retains per-cell sheet identity,
discontinuous coordinates, repeats, blanks and errors; supports both orientations
and explicit table-header semantics; returns no invented data for header-only
sources; and owns its output under a shared calculation budget. Series-label
suffixes are checked against already emitted labels to prevent collisions with
literal authored suffixes. This is a private assembly stage: range/table/name/Pivot
source readers, visibility composition and the public chart read model still need
to integrate it. Verified: 1721 runtime tests (258 files), both runtime TypeScript
checks, repository checks, and diff whitespace checks.

Chart matrix assembly is now composed with captured candidate reads through an
ordered row/column selection. The reader preflights axes, preserves disjoint and
repeated selections, reads calculated cells without reading gap cells, and applies
settled filters plus manual/outline visibility before layout. Vector and matrix
composition share an operation-scoped immutable-state reader and one caller
budget. Features cannot import these aggregate-level chart readers, enforced by
the boundary checker. Retained-version, formula, visibility and resource tests
pass. Verified: 1724 runtime tests (259 files), both runtime TypeScript checks,
repository checks, and diff whitespace checks. Source-specific range/table/name/
Pivot selection and the public chart read model remain unfinished.

Table chart sources now resolve captured table/column identities into matrix
selections, preserving requested order and repeated columns. Default column order
uses table indices; missing identities yield an unresolved source rather than a
partial chart. Totals are excluded by default and calculated totals are read when
requested; headerless tables retain their first data row. Explicit header roles
survive hidden header rows, preventing data from being reinterpreted as labels in
either orientation. Tests cover retained snapshots, formulas, totals, missing
owners/columns and shared budgets. Verified: 1728 runtime tests (260 files), both
runtime TypeScript checks, repository checks, and diff whitespace checks. Range,
named and Pivot chart source composition and public chart reads remain open.

Chart matrix visibility now projects the established layout rather than filtering
axes before assigning roles. This supersedes the earlier pre-layout visibility
implementation and its special case for explicit headers. Hidden preceding series
cannot renumber surviving sourceIndex values, hidden categories cannot compact
original point indices, and hidden label axes cannot promote numeric columns/rows
into labels. Both orientations are covered with simultaneous hidden label, series
and category axes. This preserves the identity needed by future source-indexed
series composition. Captured source cells are currently materialized before this
projection, with the same operation resource limits. Verified: 1729 runtime tests
(260 files), both runtime TypeScript checks, repository checks, and diff whitespace
checks. Full chart source composition and public/consumer integration remain open.

Range chart sources now read rectangular membership and disjoint row/column
products through captured matrix composition. Axis selection unions overlaps and
proves exact membership by comparing disjoint area cardinality with the axis
product before enumerating coordinates. It never reads excluded gap cells or
replaces a ragged union with its envelope. Ragged unions remain explicitly
unresolved by this matrix reader and require further layout work. Regressions
cover gaps on both axes, calculated values, retained versions, both orientations,
visibility roles, overlapping ranges, bounds and very large extents. Verified:
1732 runtime tests (261 files), both runtime TypeScript checks, repository checks,
and diff whitespace checks. Named/Pivot sources, irregular-union layout and
public chart/consumer integration remain unfinished.

Named chart sources now resolve static names in the chart worksheet's scope and
read ordered area blocks from one captured version. Blocks concatenate along the
category axis (equal widths for column orientation, equal heights for row
orientation), preserving repetitions and cross-sheet calculated provenance.
Visibility projects the assembled source indices. Computed/unresolved names and
incompatible block shapes remain unresolved without padding. Tests cover retained
versions, cross-sheet filtering, repeated samples, both orientations, local scope
and resource limits. Verified: 1735 runtime tests (262 files), both runtime
TypeScript checks, repository checks, and diff whitespace checks. Pivot chart
sources, general irregular layouts and public/consumer integration remain open.

A root chart-source dispatcher now composes range, table, named and ordinary
Pivot-result source reads using one captured version and budget. Pivot-result
charts derive placement from the authored report and dimensions/cells from its
retained calculation; manual source changes do not implicitly refresh chart data.
Tests cover manual/automatic refresh, report movement, deletion, exact undo,
retained snapshots, all source variants and resource exhaustion. Semantic
PivotChart tree projection is still separate and unfinished, as are source-indexed
series composition, general irregular layouts, public chart reads and consumers.
Verified: 1738 runtime tests (263 files), both runtime TypeScript checks,
repository checks, and diff whitespace checks.

Indexed chart series assembly now selects by stable sourceIndex rather than the
visible array offset, rejects duplicate source identities, and never substitutes
a retained valuesSource for an unresolved index. It applies source-name/cell-name/
explicit-name precedence and presentation metadata while preserving semanticKey,
source identity and original point positions. Preprojected auxiliary vectors join
through the existing positional assembler. Regression coverage includes a real
filtered table source, absent/duplicate indices, presentation overrides and paired
scatter/bubble samples. Chart-level auxiliary reading/alignment remains unfinished.
Verified: 1742 runtime tests (264 files), focused table integration, both runtime
TypeScript checks, repository checks, and diff whitespace checks. Public chart
assembly, semantic PivotCharts, irregular layouts and consumer migration remain
open.

Indexed series now compose source resolution, source visibility, auxiliary range
reads and positional assembly over one captured version and shared budget. Raw Y
lengths are retained until equal-length X/size masks are composed, preventing a
previously shortened Y vector from shifting cross-sheet alignment. Shared series
name reading serves explicit and indexed paths. Tests exercise independent hidden
rows on Y and auxiliary sheets, unequal X lengths, retained labels/values,
unresolved source indices and ignored fallback references. Verified: 1745 runtime
tests (265 files), both runtime TypeScript checks, repository checks, and diff
whitespace checks. This composes one series; chart-wide categories/alignment,
semantic PivotCharts, irregular source layouts and public/consumer integration
remain open.

Chart categories now carry original logical indices through source matrix
visibility. Explicit category-range reads preserve the same identity, cell
provenance and original-position fallback labels, including blanks and calculated
values. Matrix headers, category ranges and series-name cells share label text
conversion. Tests verify category/point index agreement after filtering, retained
snapshots, boolean/numeric labels, blank fallbacks and resource limits. Verified:
1748 runtime tests (266 files), both runtime TypeScript checks, repository checks,
and diff whitespace checks. Category-to-series chart-wide grouping/composition,
semantic PivotCharts, irregular layouts and public/consumer integration remain
unfinished.

Ordinary chart-wide read composition now resolves the primary source once,
prepares indexed/explicit series, aligns categorical vectors together by original
length and scatter/bubble vectors within each series, and joins category labels
by original position. It supports default generated series, legacy source-series
styles, explicit presentation overrides, category overrides/fallbacks and pie
series selection. Source-index precedence and retained reads remain intact.
Semantic PivotCharts explicitly require their own projection instead of being
silently interpreted as ordinary charts. Tests cover cross-sheet categorical
intersection, independent scatter masks, stable generated indices, label padding,
retained versions and shared resource limits. Verified: 1753 runtime tests (267
files), both runtime TypeScript checks, repository checks and diff whitespace
checks. This remains a private read model: semantic PivotCharts, irregular source
layouts, final public contract and consumer migration are still open.

A bounded semantic PivotChart projection now reads retained layout roles and
coordinates, excludes report totals/subtotals, preserves semantic category/series
keys, and retains explicit null coordinate slots for missing intersections.
Duplicate semantic coordinates are rejected. Row-only, column-only and scalar
report aggregation roles are covered, including a real retained runtime report.
Pivot member label formatting moved to the independent Pivot package, with a
legacy re-export and unchanged legacy PivotChart tests. Verified: 1756 runtime
tests (268 files), focused projection/integration tests, 117 Pivot tests, 8 legacy
PivotChart tests, runtime/Pivot/legacy workbook builds, repository checks and diff
whitespace checks. This semantic projection still needs root read composition and
public chart integration; irregular layouts and consumer migration remain open.

Semantic PivotChart source reads now compose retained effective fields, semantic
layout projection and same-version report placement. Member labels use retained
field display formats and current workbook formatting settings; manual-refresh
source formatting edits do not substitute new field metadata. Results expose
source/result revisions, stable semantic keys, numeric values and nullable exact
worksheet coordinates. Tests cover real cross-tab data, total exclusion, refresh,
old versions, movement, deletion/undo, retained display formats and resource
limits. Verified: 1761 runtime tests (269 files), both runtime TypeScript checks,
repository checks and diff whitespace checks. PivotChart presentation/visibility,
unified public chart reads, irregular source layouts and consumer migration
remain unfinished.

Semantic PivotChart source reads now apply presentation by semantic key before
considering legacy source-index overrides. Explicit range/name-driven specs are
excluded from positional presentation matching. First authored matches win;
source order, values and semantic identity remain intact while name/color/type/
axis overrides and legacy styles are applied. A real refresh regression verifies
that a member moving from source index 1 to 0 retains its saved presentation.
Verified: 1765 runtime tests (270 files), both runtime TypeScript checks,
repository checks and diff whitespace checks. PivotChart visibility, unified
public chart reads, irregular source layouts and consumer migration remain open.

Semantic PivotChart visibility now projects the retained semantic source through
shared captured filter/manual/outline queries. Fully hidden series are removed
before category intersection; absent semantic intersections do not query invented
coordinates or hide another series' categories. Category/series keys and original
point indices survive. A plain model contract separates this projection from root
workbook readers, while ordinary/Pivot roots reuse scoped visibility queries.
Regressions cover report rows, collapsed series columns, missing intersections,
default query bypass and resource/alignment guards. Verified: 1769 runtime tests
(271 files), both runtime TypeScript checks, repository checks and diff whitespace
checks. Unified public chart reads, irregular source layouts and consumer migration
remain unfinished.

The development snapshot API now exposes chartData(objectId) with one immutable
read contract for ordinary and semantic PivotCharts. Categories retain logical
indices and optional semantic keys; series expose numeric/stored values, X/size
samples and nullable worksheet references without fabricating coordinates for
missing Pivot intersections. Pivot source/result revisions remain available.
Public-facade tests cover calculated ordinary data, semantic total exclusion,
retained snapshots after edits/deletion, exact history, document reload, ownership
and missing identities. Verified: 1772 runtime tests (272 files), both runtime
TypeScript checks, repository checks and diff whitespace checks. This adds a
public read capability; irregular source layouts, broader chart compatibility and
session/renderer/app consumer migration remain unfinished.

Irregular range chart membership now uses sparse matrix slots with explicitly
null coordinates. This supersedes the earlier unresolved-only behavior for ragged
range unions. Axes are bounded before materialization, exact member areas are
read, and absent axis intersections never read gap-cell values. Point visibility,
category reads and public sample conversion understand absent origins separately
from blank worksheet cells. Public regressions place 9999 in an excluded cell and
verify it remains a null sample in both orientations, including document reload.
Verified: 1773 runtime tests (272 files), focused public chart checks, both runtime
TypeScript checks, repository checks and diff whitespace checks. Irregular named
area layouts, broader chart compatibility and consumer migration remain open.

Irregular named chart areas now concatenate in expression order using explicit
sparse slots instead of being rejected for unequal cross-axis dimensions. Leading
edges align; missing intersections have null origins, while repeated references
and cross-sheet labels remain intact. The complete sparse matrix size is bounded
before any output allocation, independently of the smaller referenced-cell count.
Public regressions cover both orientations, excluded adjacent values, retained
snapshots and document reload. Verified: 1775 runtime tests (272 files), both
runtime TypeScript checks, repository checks and diff whitespace checks. Broader
chart compatibility and session/renderer/app consumer migration remain open.

Chart rendering now has an engine-independent point-data entry point in
`@msheet/charts`. It joins categorical samples by logical identity, retains
independent scatter/bubble positions, and accepts deeply readonly presentation
metadata. The presentation adapter explicitly selects visual fields and excludes
workbook sources and series references before invoking legacy normalization;
reference-bearing runtime chart definitions therefore need no legacy source
conversion or mutable cast. Getter-based tests prove excluded references are not
read. An app-layer integration test passes actual public runtime snapshots with
irregular area membership and nested styles directly into rendering, verifies
formula values and missing intersections, and confirms retained rendering remains
stable after a subsequent command. App TypeScript libraries now include ES2022,
matching the runtime's existing Object.hasOwn requirement; this is not a polyfill
or proof of browser compatibility. Verification: charts 51 tests across 3 files,
app integration 1 test, charts/renderer builds, app TypeScript build, repository
boundary check, and diff whitespace check passed. Production session, print, and
renderer consumers still use their legacy chart read models; this entry point and
integration evidence do not close the consumer-migration gate.

The production print-preview path now consumes point-based chart data. Session
print read models expose the structural chart point contract, and the renderer
calls the same point entry point exercised with replacement-runtime snapshots.
A deliberately temporary session adapter converts legacy resolved arrays into
owned point samples and preserves logical indices, explicit XY/bubble samples,
and presentation identities. No source or mapping metadata crosses this print
read boundary. Differential tests compare complete rendering output for filtered
categorical data, independent scatter samples, bubble sizes, and semantic series
styles; only formerly implicit type/point identity metadata is made explicit.
Validation passed: session 946 tests across 47 files, renderer 412 tests across
85 files, session/renderer builds, app TypeScript build, repository boundary and
whitespace checks. The grid overlay and chart editor still use the legacy read
contract, and the print session still obtains values from the legacy workbook;
this migrates one production consumer boundary, not the workbook owner itself.

The production grid chart overlay now uses the same point contract as print.
`SpreadsheetSheetObjectReadModel.chartDataByObjectId` no longer exposes legacy
resolved source/mapping payloads; its temporary session conversion preserves
sample values and logical/presentation identities. Session assertions were ported
to sample/category objects without removing command, editor, or history checks.
The renderer package has no remaining production references to ResolvedChartData
or the legacy createChartRenderViewModel entry point. Migration also exposed a
short-category-source defect in the new point renderer: extra categorical values
were silently dropped. It now retains unmatched samples and supplies positional
labels, covered at the chart and session-adapter boundaries. Verification passed:
947 session tests (47 files), 412 renderer tests (85 files), 52 chart tests
(3 files), all three package builds, app TypeScript, and repository boundary and
whitespace checks. Legacy source resolution remains inside the session adapter
and chart editor; replacing workbook ownership and editor read contracts remains
unfinished.

Ordinary runtime bubble charts now classify conventional mapped range sources
with three aligned source series as X, Y, and size before visibility projection.
The classifier is a pure feature over unfiltered matrix data, with budgeted
traversal and no mutable context. The composition root reads each inferred role
from the retained source vectors, joins visibility by logical position, and keeps
Y's source/presentation index and styling. Explicit role references suppress
inference. Point assembly pairs any resolved XY vectors, including inferred
roles, without inventing worksheet references. Public snapshot tests cover both
orientations, hidden sample and role axes, exact coordinate provenance, default
and configured presentation, explicit overrides, retained reads, undo, and reload.
Verification: 1778 runtime tests across 273 files, both runtime TypeScript checks,
repository boundary and whitespace checks passed. Direct/headerless bubble
classification, scatter inference, and editor-facing durable role read models
remain open; this is conventional mapped-source coverage only.

Direct rectangular bubble sources now classify numeric-only bands, three named
header bands, and labelled headerless bands before generic matrix assembly can
consume the first sample. A pure budgeted feature assembles the three role vectors
and labels from exact cell reads. One or two invalid first role values remain a
logical sample, while an ordinary labelled header delegates to conventional matrix
classification. Both orientations preserve first-sample provenance, original
indices after visibility, retained snapshots, and reload. Explicit role definitions
continue to suppress inference. Verification passed: 1784 runtime tests across
273 files, both TypeScript checks, repository boundary and whitespace checks.
Direct classification currently applies to rectangular range sources; sparse-area
layout classification, scatter inference, and durable editor role APIs remain open.

Scatter audit confirmed that implicit numeric X fallback belongs to the existing
renderer and already works with the runtime point contract. It exposed a separate
runtime visibility defect: explicit category-source cells supplying implicit X
were projected independently of Y, so hidden X samples could retain visible Y
with an ordinal fallback. Such category vectors now participate in each implicit
XY alignment group; fully explicit XY series remain independent of category-only
visibility. Root tests cover both cases. App integration passes actual retained
runtime snapshots into rendering and verifies plotted coordinates [1,2] and
[1000,8] after hiding the middle category sample. Validation: 1786 runtime tests
(273 files), both runtime TypeScript checks, two app chart integration tests,
repository boundary and whitespace checks passed. Broader editor, source-shape,
and consumer ownership migration gates remain open.

Pie series selection now precedes role reads and visibility projection. Previously
unsupported later series could hide slices in the represented first series, and
an unresolved first series could promote a later one. The root now considers only
the first authored series for pie charts. Focused tests cover cross-sheet hidden
rows, ignored unresolved extra references, and no fallback promotion. A public
snapshot test verifies unchanged slices after hiding unused-series rows and after
reload, alongside retained-version stability. Validation passed: 1789 runtime
tests across 273 files, both TypeScript checks, boundary and whitespace checks.
The full replacement and consumer-migration gates remain open.

Snapshot chart reads now accept an explicit "unfiltered" projection alongside
the default "visible" projection. This exposes represented roles hidden by
worksheet visibility without changing authored chart options, publishing, or
reading another workbook version. It preserves source and presentation identity
and inferred bubble roles. Semantic PivotCharts inspect retained result cells;
unfiltered inspection does not refresh manual sources. Invalid projection names
reject before object lookup. Tests cover hidden source series, observer counts,
owned results, retained versions, inferred roles, and unchanged Pivot results
after a source edit. Verification: 1793 runtime tests across 274 files, both
TypeScript checks, boundary and whitespace checks passed. This does not expose
unsupported extra pie series or replace authored definitions; editor command and
role-description migration still remains to be completed.

Session now exposes getWorkbookChartValueDisplayFormat over a narrow structural
snapshot read port. It chooses inherited number formatting from exact Y-sample
cell provenance in presentation order, skipping absent semantic cells and plain
text. It does not infer a worksheet from visible series offsets or source kind.
The replacement snapshot satisfies this port without an adapter or mutable cast.
Unit tests cover scoped reads and absent values; app integration covers reordered
cross-sheet series and retained formatting after a later command. Validation:
949 session tests across 48 files, three app chart integration tests, session build,
app TypeScript, boundary and whitespace checks passed. The legacy session's
production formatting method still uses its old data path; this snapshot helper
is ready for consumer ownership migration, not evidence that migration is done.

Published commits now carry immutable operation provenance: command commits use
origin.kind="command"; exact restoration uses origin.kind="restore" with the
original opaque change token and undo/redo direction. The version store attaches
this metadata before observer delivery, and the public facade shares that same
commit with subscribers and the command result. Session history can therefore
classify a restoration synchronously without inferring intent from a mutable flag
or waiting for a promise that may interleave with observer-triggered commands.
Tests cover immutable provenance, original token identity, rejected restoration
without publication, and observer-triggered edits retaining command provenance.
The full 1795-test run passed 1794 tests and exposed one expected public-key
whitelist update; the updated boundary test and new origin tests then passed
in a focused rerun. Both runtime TypeScript checks, repository boundary and
whitespace checks passed. Session timeline ownership is the next integration
step; it has not yet migrated from legacy checkpoints.

Session now includes WorkbookHistoryTimeline over a narrow subscription and
restoration port accepted directly by the replacement runtime. It owns bounded
undo/redo ordering and immutable depth read models, while workbook retains exact
restoration authority. Publication provenance drives stack movements synchronously;
restoration promises never create history entries. Concurrent undo/redo requests
resolve the current head when dispatched. Command publication clears redo;
restoration outside the known chain clears stale entries. Observer failures are
isolated, failed restoration preserves the chain and queue, and disposal prevents
queued operations from dispatching. Three app integration tests exercise real
runtime commits, unchanged/rejected commands, exact undo/redo, branching,
observer-triggered edits, retention limits, external restoration and disposal.
Verification: existing 949 session tests plus two new focused timeline tests,
three app integration tests, session/app TypeScript and boundary checks passed.
This timeline is not yet installed into the production SpreadsheetSession;
selection history, async command grouping, and host ownership migration remain.

History clear now advances a timeline generation and cancels undispatched undo
or redo requests from the old generation. Previously a queued undo could select
an edit recorded after clear and undo the wrong timeline. Already dispatched
work remains governed by workbook restoration validation. Tests cover clear
followed by a new edit, disposal, and a real direct-edit/restoration race: an
overtaken undo rejects stale without corrupting the new head, and the next undo
works. Validation passed: 952 session tests across 49 files, five actual-runtime
history integration tests, session/app TypeScript, boundary and whitespace checks.
The race test also confirms that production migration must establish one command
owner: concurrent callers bypassing it can safely reject stale restoration, but
cannot promise a single session-level invocation order.

WorkbookCommandOwner now provides the session's single ordered submission path
for edits, undo, redo and history clearing, backed by WorkbookHistoryTimeline.
Commands are owned synchronously at submission before entering the session queue,
so later caller mutation cannot change queued work. The existing plain-data
ownership primitive was extracted to core and re-exported privately by runtime;
both layers share capture semantics and sealed-graph reuse instead of duplicating
cloning rules. Rejected capture, semantic rejection and disposal do not poison
later requests or dispatch cancelled work. Actual-runtime tests cover ordered
edit/undo/redo, immediate caller mutation, branch creation, history clear, accessors,
disposal, and observer-triggered edits. Validation passed: 1795 runtime tests
(275 files), 952 session tests (49 files), 72 core tests (16 files), four owner
integration tests, core/session/runtime builds, app TypeScript, boundary and
whitespace checks. This owner still needs installation into the production
session and host flow; selection history and grouped async work remain open.

The replacement session root is now available through createWorkbookSession and
loadWorkbookSession. It privately constructs one runtime and one command owner;
its public surface exposes snapshots, semantic command execution, undo/redo,
history clearing, subscription and disposal, with no direct runtime restoration
or engine mutation path. Workbook and history snapshots are paired during commit
publication before session notification. Validated loading creates a new isolated
session and empty history. Tests cover captured inputs, no notification for
unchanged/rejected commands, exact history, observer-triggered edits, immutable
retained reads, validated loading and disposal. Session now explicitly depends
on workbook-runtime; session/interaction/renderer type libraries include ES2022
for the runtime's existing platform requirement. Validation: 955 session tests
across 50 files, session/interaction/renderer builds, app TypeScript, boundary and
whitespace checks passed. The app still instantiates the legacy SpreadsheetSession;
selection, editing and remaining facets must migrate before host cutover.

Replacement session snapshots now own activeSheetId and deeply immutable
multi-range selection. The select method accepts retained readonly input, rejects
hidden/missing sheets and invalid bounds, requires active-cell membership, and
suppresses unchanged selections without affecting workbook revision/history.
Workbook publication reconciles selection to a visible sheet after hide/delete
and clamps endpoints when grid extents shrink. Reentrant selection notifications
are delivered as ordered captured snapshots. Tests cover retained input ownership,
multiple/reversed ranges, hidden/deleted sheets, unchanged notifications,
reentrancy and grid shrink. Validation: the full 958-test session suite passed,
then the added shrink case and selection tests passed in a focused rerun;
session/app TypeScript, boundary and whitespace checks passed. This establishes
selection ownership and validity, not full selection behavior parity: structural
coordinate rebasing, per-sheet selection retention, selection history and editing
facets remain before production cutover.

Replacement session now records before/after selection snapshots against each
opaque workbook history token. Undo/redo uses commit provenance to restore the
matching active sheet and selection before session notification. History updates
from a workbook commit wait for the session's runtime observer; explicit history
clearing still publishes without a workbook change. This prevents intermediate
notifications containing restored workbook/history with stale selection. Tests
cover deleted-sheet multi-range restoration in one event and repeated undo/redo
of selections clamped by grid shrink. Validation: 961 session tests across 51 files,
session/app TypeScript, boundary and whitespace checks passed. Structural rebasing,
per-sheet selection memory, editing and production installation remain open.

Replacement session activateSheet now restores owned per-sheet selection memory.
Memory is clamped against current grid dimensions, retained for hidden sheets,
and removed for deleted sheets. Selection checkpoints include the memory map,
so undo of a deleted inactive sheet restores its former selection as well as
active-sheet state. Sheet switching does not mutate workbook history. Tests cover
switching between remembered ranges, hidden-sheet fallback, activation rejection,
and deletion/undo of inactive-sheet memory. Validation passed: 962 session tests
across 51 files, session/app TypeScript, boundary and whitespace checks. Structural
selection rebasing, editing and production cutover remain open.

Workbook commits now expose ordered structural splice effects. Generic internal
preparation/store types carry typed effects, which are owned with the prepared
plan; publication performs no effect traversal or semantic work. The workbook
root derives compact splice records only after successful preparation/validation,
with budgeted metadata work. Rejected batches publish no effects; restoration
uses exact history rather than semantic inverse effects. Session applies committed
splices to active and inactive selection memory in order, clamping after each
operation, and restores selection checkpoints for undo/redo. Tests cover ordered
batch effects, immutable publication, rejection, inactive-sheet rebasing, exact
history and delete-tail/insert ordering. Validation: 1796 runtime tests (276 files),
963 session tests plus the added focused batch-clamping case, both runtime checks,
session/app TypeScript and boundary checks passed. After moving effect capture
into plan preparation, 24 focused store/commit/effect tests passed. Editing and
production migration remain open; transfer/permutation selection semantics still
need their own committed effects.

Replacement session now owns basic cell editing through beginEdit, setEditInput,
cancelEdit and commitEdit. Drafts are immutable session state and do not change
workbook/history until committed through the single owner. Captured edit identity
prevents older asynchronous completion from clearing a newer draft. Cells.write
accepts an optional expectedRevision guard checked during preparation; queued
structural changes or other publications reject obsolete edits atomically, keeping
the draft and rejection code for recovery. History restoration does not make an
old revision valid again even when cell values match. Validation passed: 1798
runtime tests (277 files), 967 session tests (52 files), runtime/session/app
TypeScript, boundary and whitespace checks. Revision guarding is conservative:
any workbook publication invalidates the draft. Conflict recovery UI, formula
assist, editor-local undo, commit-and-move behavior and app integration remain open.

Editing notification ordering now reserves the captured write's position in the
command owner before publishing "committing" state. A regression test first
reproduced an observer-triggered write overtaking the edit and making the original
request reject stale. It now verifies publication order 10 then 30, two history
entries, and undo back to the original edit. Validation passed: 968 session tests
across 52 files, session/app TypeScript, boundary and whitespace checks. This fixes
submission ordering; the broader editing and host migration gates remain open.

The replacement session now exposes commit-and-select navigation. It captures and
validates the destination before submitting the edit, preserves selection and draft
on rejection, and suppresses delayed navigation after newer selection or editing
intent or a later workbook publication. Explicit selection of the current cell
also supersedes pending navigation, without publishing a redundant snapshot. A
regression reproduced the previous late move before that intent guard was fixed.
Tests also verify captured destination ownership, original edit-cell targeting,
newer selection precedence, and stale-draft rejection. All 972 session tests,
session and app TypeScript checks, root checks, and diff whitespace checks pass.
Production session migration and the remaining completion gates are still open.

Accepted edit-and-select destinations now update the original command's selection
history before notifying observers. A failing regression demonstrated that redo
previously restored the value but left selection at the edit origin. The corrected
checkpoint restores the accepted destination, while subsequent observer navigation
remains independent of history. All 973 session tests, session and app TypeScript
checks, root checks, and diff whitespace checks pass. This does not complete the
production migration or the other gates below.

Status-bar arithmetic and number-format agreement now live in a pure sample-based
summary function shared by the production legacy session. The bounded dense and
sparse selection scans remain intact, including deduplication and explicit limit
reporting. A replacement-session test reads a retained runtime snapshot containing
formulas and stored errors through the same summary function and verifies that
later commands cannot change the retained summary. All 975 session tests, session
and app TypeScript checks, root checks, and diff whitespace checks pass. Replacement
selection scanning (including sparse/generated content) and production cutover
remain open; this extraction is not full status-bar migration.

Replacement snapshots now provide a bounded sparse nonBlankCells read over the
union of local ranges. It merges authored, calculated and generated coordinates,
deduplicates overlaps, preserves row order, and resolves content through the same
candidate reader as dense reads. Generated blank regions suppress authored values
without expanding their rectangles. Output size, reads, temporary coordinates and
sorting consume explicit budgets; failures return no partial array. Tests cover
large sparse ranges, retained versions, stored errors, calculated-only spill cells,
generated values, masking, formats and resource exhaustion.

The replacement session exports a status-bar read-model derivation from one captured
session snapshot using that sparse read, with owned output and explicit limit
reporting. Production remains on the legacy session scanner. All 1800 runtime tests
and 976 session tests pass, together with both runtime TypeScript checks, session
and app TypeScript checks, root checks, and diff whitespace checks. A concurrent
session build exited with code 137; its separate rerun passed. Broader consumer
migration and production cutover remain open.

Sparse read resource accounting now includes visited radix-index nodes. A failing
regression showed that scanning a selected empty column across many populated rows
could previously perform substantial traversal without consuming the expression
budget. Optional internal traversal accounting now charges both row and column
indexes, including pruned and nonmatching nodes, while existing callers preserve
their behavior. The sparse read supplies its shared budget to this traversal.
All 1801 runtime tests and 976 session tests, both runtime TypeScript checks,
session TypeScript checks, root checks, and diff whitespace checks pass. Full
consumer migration and production retirement of the legacy engine remain open.

Replacement status-bar integration tests now prove that actual runtime output
limits produce explicit limit reporting without partial totals, that a subsequent
smaller selection recovers, and that common numeric formats ignore text cells,
disappear for mixed numeric formats, and restore through workbook undo. All 978
session tests, session TypeScript checks, root checks and diff whitespace checks
pass. Runtime implementation is unchanged from the 1801-test verified baseline.
Production cutover and the other completion gates remain open.

Sheet-tab, tab-color, visibility and move/copy destination derivation now share
pure metadata functions used by the production legacy session and replacement
snapshot helpers. The new helpers return owned read models from a captured session
version, without receiving a mutable session kernel. Integration tests cover hidden
sheet positions in workbook indexes, single-visible-sheet availability, colors,
reordering, retained versions and exact history restoration. All 980 session tests,
session and app TypeScript checks, root checks and diff whitespace checks pass.
Sheet command orchestration and production session cutover remain open.

Replacement session createSheet now submits a captured workbook command together
with private navigation intent through the single command owner. The runtime
publication applies accepted creation selection before recording the command's
selection checkpoint and notifying subscribers. Workbook, history and active sheet
therefore advance in one session event. Newer navigation supersedes pending
activation; raw workbook creation retains its existing non-activation behavior.
Tests cover one-event creation, exact undo/redo, newer selection, observer-submitted
creation, rejection and subsequent raw commands. All 983 session tests, session and
app TypeScript checks, root checks and diff whitespace checks pass. Remaining sheet
command orchestration, editing policies and full production cutover remain open.

Edit completion now uses captured private submission intent at publication, like
sheet creation. A regression demonstrated three inconsistent accepted-edit events:
new workbook content with the old committing draft, draft completion, then selection
navigation. Accepted edits now clear only the matching draft and apply eligible
navigation before selection history capture and one session publication. Rejected
and unchanged edits settle within the command owner's dispatch before subsequent
commands. Promise-resolution history patching has been removed. Tests verify an
immediately queued undo/redo and unchanged-edit navigation without rewriting earlier
history. All 985 session tests, session and app TypeScript checks, root checks and
diff whitespace checks pass. Full session migration and production cutover remain
open.

Edit publication integration coverage now includes observer-queued row insertion
and immediately queued deletion of a cross-sheet destination. Tests verify that
accepted navigation precedes structural rebasing, the edited value moves with its
row, and undo/redo restores each intermediate sheet and selection checkpoint.
All 987 session tests, session TypeScript checks, root checks and diff whitespace
checks pass. No implementation change was required for these sequences. Production
migration and remaining completion gates are still open.

Runtime sheet.moveBefore and session moveSheetBefore now describe movement by
source and destination identities, with null meaning the end. The runtime resolves
placement against the candidate order at dispatch instead of requiring consumers
to replace an order captured before queued work. Preparation preserves all other
identities, rejects a vanished destination, treats self/already-positioned movement
as unchanged, and charges traversal/materialization. Tests cover preceding sheet
creation, queued destination deletion, exact history and stable session selection.
All 1803 runtime tests and 988 session tests, both runtime TypeScript checks,
session and app TypeScript checks, root checks and diff whitespace checks pass.
Sheet duplication, remaining session orchestration and production cutover remain
open.

Replacement active-sheet reconciliation now preserves the legacy hide fallback:
next visible tab, then preceding visible tab. Deleted sheets continue to fall back
to the first remaining visible sheet. Two failing regressions reproduced the prior
first-tab fallback for middle and final hidden tabs; both now pass, including
remembered selection and exact undo/redo. All 990 session tests, session and app
TypeScript checks, root checks and diff whitespace checks pass. Production cutover
and the remaining feature and session migration gates remain open.

Replacement move/copy sheet read models now include an owned moveCommand for
each destination and a defaultMoveCommand. Hosts can dispatch the identity-based
command directly through the session without translating captured workbook indexes.
Tests dispatch retained descriptors after creation and reordering, verify undo,
and reject a deleted destination without publication. Default movement of the last
visible tab targets the first visible tab even with hidden leading sheets. All
992 session tests, session and app TypeScript checks, root checks and diff whitespace
checks pass. Copy descriptors require sheet duplication parity; production cutover
and other completion gates remain open.

Sheet duplication preparation now has a private identity reservation feature over
explicit copied/occupied catalogs and standalone identity counters. It maps sheet,
table, column, rule, object, outline, Pivot report/source and Pivot field identities,
respecting shared cursors. It rejects duplicate/missing owners, collisions, exhausted
cursors and resource exhaustion without changing caller counters. Output maps and
next counters are sealed. Tests cover deterministic allocation and late failures.
The boundary checker prompted extraction of the counter type from the complete
workbook aggregate so this feature imports only its narrow data contract. All 1805
runtime tests, both runtime TypeScript checks, root checks and diff whitespace
checks pass. This remains an internal prerequisite: source-catalog composition,
owner cloning, reference rewriting, derived-state rebuilding and the public atomic
duplication command are not yet implemented.

Root sheet-copy identity composition now inventories actual sheet, table/column,
rule, outline, object and Pivot owners before calling narrow identity reservation.
Only local range/region or copied-table sources used by copied reports follow the
new sheet; external sources stay shared. Current and retained source captures both
contribute occupied IDs, including historical fields/columns. Shared local sources
are reserved once. A real-runtime integration fixture verifies local/external source
distinction, sharing, determinism and no state mutation. All 1806 runtime tests,
both runtime TypeScript checks, root checks and diff whitespace checks pass.
This prepares identities only; cloning, reference rewriting, calculation rebuilding
and the public duplication command remain open.

Formula-language now supports simultaneous sheet/table owner-name rewriting over
original canonical tokens. Copy mappings cannot cascade when a replacement name is
also another source name. Quoted sheet identifiers, escaped apostrophes, reference
anchors, whitespace and string literals retain their intended syntax. A private
runtime wrapper charges name/input work and reserves a conservative expansion bound
before rewriting. Tests cover simultaneous replacements and budget rejection.
All 124 formula-language tests and 1808 runtime tests, formula-language and both
runtime TypeScript checks, root checks and diff whitespace checks pass. Historical
formula bindings, full owner cloning and public sheet duplication remain open.

Private sheet-copy preparation now copies structural formula bindings by remapping
owner identities throughout basis and historical transforms, then appending final
sheet/table name changes. Historical coordinates and names remain in replay order;
covered instances are not flattened into a single formula template. Fresh table
name validation prevents cascading rename targets. Tests compare copied formulas
point-by-point after deletion and rename history, round-trip through the existing
document decoder, and apply a later insertion to the copied host independently.
All 1810 runtime tests, both runtime TypeScript checks, root checks and diff
whitespace checks pass. Pivot-specific programs, named-owner composition, full
cloning and public duplication remain open.

Private sheet-copy preparation now preserves Pivot formula programs, including
historical moves between sheets, structural changes, generated ownership IDs and
final sheet/table renames. It retains one program for arbitrary generated offsets
and keeps threshold formulas on their separate historical basis. Tests compare
nearby and distant offsets, thresholds, serialized decoding, copied placement and
later insertion on the copied host. Shared copy-owner validation enforces fresh
table names. All 1811 runtime tests, both runtime TypeScript checks, root checks
and diff whitespace checks pass. Full owner cloning, named-range composition,
calculation rebuilding and public sheet duplication remain open.

Sheet-copy name preparation now reserves worksheet, table and PivotTable names
before allocating destinations. Table copies also avoid defined names. Allocation
is case-insensitive, deterministic and budgeted, and clips worksheet/table stems
to their format-neutral name limits without splitting surrogate pairs. Tests
cover source/destination collisions, clipped-stem collisions, ownership validation
and resource failure without source mutation. This remains private preparation;
the public duplication command and complete owner cloning are still pending.
Validation: 1,814 runtime tests, both runtime TypeScript checks and repository
checks passed.

Root sheet-copy preparation now combines identity reservation, workbook-wide
name inventory and formula binding owners in one immutable plan. It reserves
defined names from every scope and the workbook qualifier, and derives the copied
table/Pivot lists from the identity plan. Integration tests exercise collisions
outside the copied sheet, external/shared Pivot sources and unchanged runtime
state after preparation or resource rejection. All 1,815 runtime tests, runtime
TypeScript builds and repository checks pass. Installing cloned owners and
exposing the atomic duplication command remain pending.

Authored table copying now consumes the reserved table/column identities and
formula owner names. It rewrites calculated formulas, custom totals and formula
total overrides, preserving literal overrides, sparse body overrides, filters,
styles and geometry. Tests verify independent owners, exact document decoding,
literal preservation, incomplete mapping rejection and budget failure. A runtime
fixture connects the root reservation plan to table copying. All 1,817 runtime
tests, both TypeScript checks and repository checks pass. The helper is private;
full sheet owner cloning and the atomic public command remain open.

Sparse authored-cell copying now rewrites sheet/table formula references and
redirects local range hyperlinks, preserving disjoint area membership, literals,
notes and external references. Unchanged immutable records remain shared safely;
tests cover far-apart cells under a strict read budget, editing the copy without
affecting the source, and exhaustion without source changes. Runtime validation
passed 1,819 tests; focused hyperlink tests, both TypeScript checks and repository
checks also passed. Formula program ownership and the remaining sheet owners
still need composition before exposing duplication.

Rule-copy helpers now preserve bound formula labels while copying structural and
Pivot programs through the existing history-aware transforms. Validation range
sources follow the copied sheet; direct condition formulas use the reserved owner
names. Conditional-format Pivot scope and retained-program scope both acquire
the copied report ID, and missing report mappings reject preparation. Three
focused tests cover direct formulas, local list sources, historical labels and
Pivot scope/program consistency. All 1,822 runtime tests, both TypeScript checks
and repository checks pass. These remain private helpers pending full sheet
composition and command publication.

Worksheet-owner copying now composes sparse cells, conditional formats and
validation rules, reserves independent row/column outline IDs, redirects qualified
filter ranges, and preserves the remaining authored presentation metadata. Copies
are visible, matching existing duplication behavior. Border precedence is shared
immutably because edge ordering is local to each sheet and the existing workbook
cursor already exceeds those orders. A runtime integration test covers a hidden
source with formulas, formatting, outlines and frozen panes, including failed
preparation leaving the runtime unchanged. All 1,823 runtime tests, both TypeScript
checks and repository checks pass. Workbook-level owners and retained calculation
semantics still require composition before the public command can be exposed.

Pivot source copying now preserves revisions, refresh policy and range/region
geometry while assigning reserved source, sheet/table and field IDs. It rejects
incomplete or colliding maps instead of redirecting to an original owner. Tests
cover range, table and empty region sources, document round trips and budget
failure. The root inventory fixture confirms shared local source copying and
external source exclusion. All 1,825 runtime tests, focused integration checks,
both TypeScript checks and repository checks pass. Retained Pivot results and
report definitions still need their corresponding owner transforms.

Pivot member identity encoding is now a shared Pivot-package API used by actual
aggregation. A field-remapping helper parses complete length-prefixed identities,
preserves member values, supports arbitrary separators/Unicode and applies field
replacements simultaneously. Opaque retired or malformed IDs remain unchanged.
This supplies the required collapsed-member transform for copied report fields.
All 119 Pivot tests and the Pivot build, 1,825 runtime tests and repository checks
pass. Report definition and retained-result copying remain pending.

Pivot definition copying now maps source and derived grouping fields throughout
axes, filters, measures, base-field calculations, grouping rules, subtotals, sorts
and no-data presentation. Collapsed member identities use the shared Pivot codec.
Filters receive report-local IDs and copied slicers are remapped; measure/group
IDs and literal member values remain stable. The source-specific mapping contract
keeps external-source field IDs unchanged. Tests cover all grouping families,
definition decoding, collision/resource rejection and shared-source behavior.
All 1,827 runtime tests, runtime builds and repository checks pass.

Root Pivot-copy preparation now assembles authored sources and reports from the
shared reservation plan. Source-specific maps begin with current fields and
extend to fields retained in historical captures; report maps also include
derived grouping fields. Local shared reports use one copied source, while
external reports preserve their source and field identities even when field ID
strings overlap. The real runtime fixture verifies this isolation and coherent
report/source names and IDs. All 1,827 runtime tests, both TypeScript checks and
repository checks pass. Retained result transformation remains required before
these authored owners can be installed as a complete copied workbook candidate.

Pivot copy preparation now includes retained source captures and calculated
results. Schema IDs and record keys are transformed together while exact values,
source row positions, historical geometry, revisions and locale survive. Results
are reconstructed with the existing calculation participant from those retained
inputs, without reading current worksheet cells. External captures remain shared
immutably, and retired table IDs remain provenance when no current table is
copied. Tests cover all source shapes and serialization; a runtime fixture edits
live data from 5 to 99 and verifies that the copied manual report still uses its
captured 5. All 1,830 runtime tests and repository checks pass. Remaining workbook
owners and atomic command assembly still prevent public duplication exposure.

Worksheet-scoped name copying now remaps scope, local range/Pivot targets and
formula owner names while retaining tombstones and external targets. Historical
caller programs follow the copied sheet; fresh coverage for the new name on the
original sheet is authored from the current definition. Complete caller coverage
is validated through the existing name-creation/decoding path. Tests distinguish
historical formula instances from current new-caller definitions and verify exact
document round trips. All 1,832 runtime tests and repository checks pass. Caller
extension for existing names and remaining object owners still need composition.

Chart-spec copying now remaps local ranges, explicit series/name/bubble sources,
copied tables and ordered column IDs, and copied Pivot reports. External sources
remain intact and disjoint areas retain exact membership. Pivot series semantic
keys remap embedded member identities so authored series styling follows copied
fields; opaque retired keys remain unchanged. Tests cover these paths plus
incomplete mapping and resource rejection. All 1,835 runtime tests, focused chart
checks, both TypeScript checks and repository checks pass. Object identity/name
assembly and slicer ownership still need integration with the complete copy.

Object names now participate in root copy reservations alongside object IDs.
Charts, images and slicers use parenthesized suffixes and avoid names on every
sheet. Existing objects may legally share a name, so reservation accepts those
owners and still produces distinct destination names. Tests cover duplicate
original names and a real cross-sheet chart-name collision. All 1,837 runtime
tests, both TypeScript checks and repository checks pass. Object payload cloning
and slicer connection reconciliation remain pending.

Object-copy preparation now assembles chart, image and slicer payloads with their
reserved names and IDs. Slicers follow copied connected reports: copied local
sources retain only compatible copied connections, shared sources retain external
connections, and slicers with no copied report keep their original source. Member
selection and timeline presentation survive. Tests validate source compatibility,
external-only behavior, missing maps, duplicate connections and budget rejection;
the root chart fixture verifies complete object assembly. All 1,840 runtime tests,
both TypeScript checks and repository checks pass. Reciprocal slicer-filter
ownership and existing-name caller extension remain to be composed before the
atomic duplication command is exposed.

Copy validation found and corrected slicer filter ID generation: these filters
must retain the canonical `pivot-slicer-filter:<copied-slicer-id>` identity rather
than receiving an ordinary report-filter ID. A definition test now invokes the
whole-owner validator. The runtime copy fixture includes a selected slicer with
two reports, edits live data afterward, and validates the combined original/copy
object and report catalogs plus retained results. All 1,840 runtime tests, both
TypeScript checks and repository checks pass. Cross-sheet external slicer
dependencies and complete command assembly still require work.

Root name-copy composition now preserves all existing name owners and caller
programs, adds normal new-worksheet caller coverage from current definitions, and
installs independently scoped copies of the source sheet's local names. Copied
local owners retain their inherited programs through the scoped-name helper. A
runtime fixture creates global and local names on two sheets, deletes a row,
copies the catalog and validates complete serialized caller coverage across all
three sheets. All 1,841 runtime tests, both TypeScript checks and repository
checks pass. Cross-sheet slicer dependencies and atomic candidate/command
assembly remain open.

Root sheet-copy assembly now combines worksheet, table, name, Pivot/result and
object owners into one detached candidate and runs normal calculation. Copied
authored cells are explicitly supplied as new cell changes so formulas compile
and populate calculation indexes. An integrated table/Pivot/name/chart fixture
verifies copied formula results, preserved stale manual captures and exact
workbook export/load round trips without touching the source runtime. All 1,842
runtime tests and repository checks pass. Command-level refresh scheduling must
preserve copied manual captures, and external slicer dependencies still need
reconciliation before the public command is enabled.

Candidate settling now accepts operation-local retained Pivot results. Matching
manual result objects are preserved during automatic scheduling; replacement
results invalidate the hint, and automatic sources always retain their refresh
policy. Copy preparation returns these hints, and the outer command/batch
composition carries them to final settling. The integrated copy test now runs
full candidate finalization and exact reload with stale manual captures, and
verifies refresh after result replacement or an automatic-source policy. All
1,842 runtime tests, both TypeScript checks and repository checks pass. Nested
settling during later batch operations still needs coverage alongside external
slicer dependencies before the copy command is exposed.

The integrated copy regression now inserts a row through structural preparation
before outer batch finalization. Structural settling correctly uses the copied
candidate as its base: the stale manual capture survives, the copied formula
moves and retains its value, and the final document reloads exactly. No additional
retention plumbing was needed. All 1,842 runtime tests, both TypeScript checks
and repository checks pass. External slicer connections still need reconciliation
before public duplication and session copy commands can be enabled.

Sheet copying now extends an external slicer's connections when copied reports
continue to share that slicer's source. Selected and unselected regression cases
first reproduced rejection or a missing connection, then passed after the fix.
They preserve stale manual captures, reload exactly, and prove a subsequent slicer
selection reaches both reports. Protected external controls reject the copy
without publication. Narrow tests cover copied-control exclusion, new-source
exclusion, missing reports and resource exhaustion. All 1,846 runtime tests,
the final focused cases, both TypeScript checks and repository checks pass.
Copied slicers connected to external reports and external controls whose copied
reports acquire a new source still need reconciliation before public duplication.

Copied selected slicers now contribute their canonical filters to surviving
external reports. Their retained results are reconstructed with equivalent copied
predicates against retained inputs, and operation-local retention keeps manual
sources stale through finalization. Protected external Pivot owners reject this
change. Four integrated cases cover selected/unselected controls with external-only
or mixed local/external connections, exact reload, later selection changes,
preserved layout and unchanged source runtime. All 1,850 runtime tests, both
TypeScript checks and repository checks pass. The unresolved ownership case is an
external control attached to a report whose local source is duplicated: that
control cannot simply connect to the new source. Public duplication remains gated
on resolving that case and command/session integration.

When a copied report acquires an independent local source, external slicers that
control it now join the copied owner inventory. Their copies live on the new sheet,
connect only to copied reports, and retain selection and presentation. Anchor cells
are constrained to the copied grid if the external sheet was larger; floating size
and offsets stay intact. Original controls and reports remain unchanged. Selected
and unselected cases verify independent source/control identities, exact reload,
anchor handling and later selection changes affecting only the copied report.

The runtime now exposes sheet.duplicate with an identity-based beforeSheetId
destination (null appends). It runs complete owner preparation and settling through
the command coordinator. Command tests verify one fully calculated publication,
exact undo/redo, independent copied edits, queued destinations, copying a prior
batch copy and late-failure rollback without publication or counter consumption.
The integrated table/Pivot/name/chart case also exercises public duplication and a
copy-then-splice batch while preserving stale manual data. Public evaluation clocks
and seeds are intentionally distinct from independently prepared test candidates.
All 1,854 runtime tests, runtime/session/app TypeScript checks and repository checks
pass. Session copy methods/read models and production consumer migration remain
open; the complete runtime replacement is still unfinished.

The replacement session now exposes duplicateSheet and plain
session.duplicateSheet descriptors alongside workbook commands. Move/copy read
models provide copyCommand per destination and defaultCopyCommand. Dispatch
resolves destination identities through the queue and activates the completed
copy at A1 in the same publication. Selection checkpoints restore exact source
and copy navigation through undo/redo. Raw workbook duplication remains available
without session navigation intent. Hidden-source checks occur at dispatch so
queued visibility changes cannot bypass sheet-tab policy.

Creation/copy activation now captures its starting edit draft as well as navigation
epoch. Successful activation clears that draft; newer navigation or typed input
supersedes activation and retains the newer input. Tests cover publication/history,
queued visibility, edit races, owned captured copy descriptors, intervening sheet
creation and deleted destinations. All 997 session tests, session/app TypeScript
checks and repository checks pass. Production orchestration and the remaining
runtime replacement gates are still open.

The runtime now accepts cells.formatRanges over local range unions. Preparation
validates bounds and patches, handles reversed/overlapping areas once per cell,
and bounds expansion by the shared calculation budget. Root composition routes
the resulting writes through ordinary formatting protection and generated-cell
ownership rules. Tests cover blank cells, exact disjoint membership, null property
removal, one publication, exact history, invalid ranges, allocation exhaustion and
protected-sheet rejection without partial writes.

The replacement session exposes formatSelection and a session.formatSelection
descriptor, capturing selection and patch at submission. A regression changes
both caller data and navigation before completion, verifies only the intended cell
changes, and restores formatting through undo/redo. All 1,856 runtime tests and
998 session tests, runtime/session/app TypeScript checks and repository checks
pass. Range expansion remains bounded materialization; this does not establish
large-sheet formatting performance or complete toolbar/Pivot-formatting parity.
Toolbar read models and production consumer migration remain open.

The replacement formatting toolbar now has a snapshot-derived read model with
active cell metadata, locale/currency settings, font/wrap defaults, text styles,
alignment, wrapping and number-format shortcuts. Options carry session commands.
Relative bold/italic/underline/strikethrough toggles and decimal steps resolve
against the captured target cell when queued work executes, so repeated retained
descriptors compose correctly. Protection and editing state disable controls;
runtime checks still reject protected writes from older descriptors.

Locale/currency normalization now lives in core and is re-exported by the legacy
workbook, avoiding a legacy engine dependency in the replacement toolbar. Tests
cover currency fallback, owned read models, double toggles/decimal steps, undo,
alignment/wrapping and protection. Verification passed 1,000 session tests,
73 core tests, 1,128 legacy workbook tests and 119 Pivot tests, with core/Pivot/
workbook/session/app builds and repository checks. The wider workbook build exposed
an ES2020-incompatible Object.hasOwn call in shared Pivot member mapping; the
equivalent hasOwnProperty.call form now preserves compatibility. Border controls,
Pivot formatting routing and full toolbar/production migration remain unfinished.

The formatting ownership audit confirmed that the legacy toolbar also rejects
direct Pivot-result formatting; additional direct Pivot routing is not required
for parity. A mixed ordinary/Pivot range regression now verifies atomic rejection.
The audit instead found merged-cell parity missing from range formatting.
Range preparation now resolves covered coordinates to their merged anchor and
deduplicates after resolution, with merge traversal charged to the command budget.
Toolbar format reads and queued relative commands resolve the same anchor.
Core merge queries now accept only the merge metadata they actually read.

Tests cover formatting from a covered cell without creating hidden cell metadata,
exact undo, anchor-based bold toggles and decimal steps, stable selection and
mixed Pivot rejection. All 1,858 runtime tests, 1,001 session tests and 73 core
tests pass, along with core/runtime/workbook/session/app TypeScript checks and
repository checks. Border controls, complete toolbar actions and production
consumer migration remain open.

Merged-cell editing now captures the resolved anchor when an edit begins. A
regression first reproduced an empty draft targeting the covered coordinate, then
verified the fix reads existing anchor input, commits there without creating a
covered cell, preserves selection and restores content through undo/redo. All
1,002 session tests, session/app TypeScript checks and repository checks pass.
The remaining toolbar and production migration gates remain open.

Border presets now run through cells.borderPreset, preparing sides over merged
cell units and their containing selection areas before ordinary canonical border
dispatch. Presets cover all/outer/inner/horizontal/vertical/individual sides/none.
Shared-edge owners, precedence, protection and history remain runtime-owned;
range and perimeter expansion consume the command budget. Tests verify each
preset, merged perimeters, disjoint areas, clearing, exact undo/redo and atomic
resource/validation/protection failures.

The replacement session now owns borderStyle preferences, setBorderStyle and
applyBorderPreset. Preferences publish without workbook mutations or history;
applications capture both style and selection in the command queue. A border
toolbar read model exposes owned preset descriptors and selection border status.
Tests verify caller ownership, newer style/navigation not redirecting submitted
work, preference retention through undo and comparison of all ten presets against
legacy edge contributions around merged cells. All 1,869 runtime tests, 1,004
session tests and 73 core tests pass, along with core/runtime/session/app builds
and repository checks. Remaining toolbar actions and production migration gates
remain open.

The replacement sheet-view toolbar read model now exposes freeze-at-selection,
top-row, first-column, unfreeze and gridline descriptors using existing runtime
commands. Captured descriptors contain explicit worksheet identities and pane
boundaries, so later navigation cannot redirect them. Tests verify another active
sheet remains unchanged, exact pane history, one-axis active states, gridline
updates, edit availability and immutable older models. All 1,006 session tests,
session/app TypeScript checks and repository checks pass. Remaining toolbar
actions and production consumer migration are still open.

The replacement merge toolbar now reads eligibility from immutable workbook
snapshots using the same read-only plan as merge command preparation. All,
horizontal and vertical modes distinguish available, unchanged and unavailable
operations, including table/generated-region ownership and covered cell content.
Default descriptors reject covered-data loss; a separate discard descriptor lets
the host present that decision explicitly. Tests cover immutable prior snapshots,
all three modes blocked by tables, local-range validation, explicit discard,
undo/redo, unmerge and disabled editing/multiple-selection controls. All 1,871
runtime tests and 1,008 session tests pass, together with runtime/session/app
TypeScript checks and repository checks. Production consumer migration remains
open.

Clear Content now has a runtime range command and a session selection command.
Range formatting and clearing share budgeted range-union/merge-anchor resolution.
Clear preparation rejects partial spills and generated Pivot targets before
discarding no-op writes, checks protection over the full selection, and retains
empty-cell validation intents. Full spill selections clear their anchors while
preserving child formatting. Inferred number formats, annotations and other cell
metadata survive clearing. Tests verify exact history, validation rejection and
batch rollback, repeated-clear no-ops, resource limits, protected blank cells,
captured session selection and ignored commands during editing. All 1,876 runtime
tests and 1,009 session tests pass, together with runtime/session/app TypeScript
checks and repository checks. Clear Formatting/All and production UI integration
remain to be migrated.

Clear Formatting and Clear All now compose cell metadata, selected border-owner
contributions and conditional-format coverage in one unpublished operation. Clear
All additionally clears content and subtracts validation coverage while preserving
surviving relative formula bases and structural formula bindings. Metadata deletion
feeds actual cell changes back into calculation, removing stale calculated blanks.
Table header normalization survives Clear All. Protection checks prevent clearing
cell protection fields or range rules while protected, and reject denied metadata
changes without leaking earlier content work. The replacement session consolidates
clearing as clearSelection(mode), exposed through a toolbar read model with all
three modes, formatting as the primary operation and edit availability. Tests cover
shared-edge ownership, exact history, repeated no-ops, partial/full spills, rule
coverage, validation binding reload/enforcement, table consistency and captured
selection. All 1,885 runtime tests and 1,010 session tests pass, together with
runtime/session/app TypeScript checks and repository checks. Remaining toolbar
facets and production consumer migration are still open.

The replacement filter toolbar now derives creation/removal descriptors from the
captured session snapshot. Explicit multi-row selections supply filter geometry;
otherwise a new bounded currentRegion snapshot query expands across adjacent
content, including calculated spills, while ignoring formatting-only cells.
Range-filter removal captures every worksheet range-filter identity in one batch
and leaves table filters intact. Editing, protection and read-budget exhaustion
produce disabled states. Tests cover holes and blank region boundaries, immutable
old reads, spill values, read limits, multiple selections, later navigation,
atomic range-filter history, table-filter independence and protected removal.
All 1,887 runtime tests and 1,013 session tests pass, together with
runtime/session/app TypeScript checks and repository checks. Table/menu facets and
production consumer migration remain open.

The replacement table toolbar now exposes the active table, conversion-to-range
descriptor and seven style/totals options through a session read model. Active
table lookup uses visible table bounds, excludes hidden headers and returns no
table during editing. Descriptors capture durable table identities, so later
sheet navigation cannot redirect style or removal commands. Protected tables
remain inspectable with disabled mutation controls. Tests verify exact style and
removal history, preserved range content, total-row state, header/filter-button
availability, editing and protection. All 1,015 session tests, session/app
TypeScript checks and repository checks pass. Creation/dialog facets and
production consumer migration remain open.

The replacement table-creation dialog now has a session read model for initial
range/header defaults and a command builder for submitted reference text. Its
reference resolver uses captured worksheet dimensions and supports local or
quoted-sheet cell ranges, reversed ranges, whole axes and static rectangular
names. Multi-area/computed names are rejected instead of reduced to bounding
rectangles. Successful descriptors capture target sheet and bounds before later
navigation; runtime remains responsible for table collision and mutation checks.
Tests cover empty/current-region/explicit/disjoint defaults, qualified names,
escaped apostrophes, multi-area rejection, bounds, editing, protection, read
limits and exact creation history. All 1,018 session tests, session/app TypeScript
checks and repository checks pass. Production dialog and consumer migration
remain open.

The replacement session now owns goTo(reference) navigation through its existing
selection/memory publication path. It resolves qualified and named references,
rejects hidden worksheets, expands intersected merges and selects the merge
anchor. Successful navigation cancels an uncommitted edit in the same publication;
failed resolution leaves editing and selection untouched. Navigation does not
change the workbook or add history, and per-sheet selection memory remains intact.
Tests cover cross-sheet navigation, named targets, exact publication counts,
unchanged workbook/history, merged selections, same-target edit cancellation and
hidden-sheet rejection. All 1,020 session tests, session/app TypeScript checks and
repository checks pass. Go To dialog/recent/special operations and production
consumer migration remain open.

The replacement Go To dialog read model now lists scoped names and immutable
recent targets. Successful navigation records canonical cell/axis/qualified-sheet
labels or the resolved name spelling, deduplicates them and retains twelve entries.
Worksheet-local names shadow workbook names in the dialog. Recent targets live
in session state outside workbook persistence and undo/redo; failures and repeated
identical navigation do not publish changes. Tests verify the cap, canonical
deduplication, retained old snapshots, scoped names, escaped sheet labels and
preference retention through history. All 1,022 session tests, session/app TypeScript
checks and repository checks pass. Special navigation, name-box behavior and
production consumer migration remain open.

The replacement name-box read model now exposes active-cell, selection and exact
named-reference labels. It respects worksheet-local name shadowing and disjoint
selection fallback, resolves static formula references, and excludes computed or
multi-area names whose stored coordinates do not describe a single target.
Read-limit failures retain the coordinate label with an explicit limit flag.
Tests verify scoped names, reversed selections, immutable older models, editing
availability and formula-name distinctions. All 1,024 session tests, session/app
TypeScript checks and repository checks pass. Name-box submission/definition and
production consumer migration remain open.

Name-box submission now navigates existing references or defines a captured
single-range name through the session command queue. Exact Pivot results use a
new bounded snapshot lookup and name.setPivotResult, retaining their report
identity as the report moves. Creation checks name availability again at execution
so queued submissions cannot overwrite an earlier definition. Existing legal
names that resemble out-of-range cell addresses resolve before cell parsing.
Tests verify no-op/invalid input, captured selection, queued collisions, name
history, Pivot movement and immutable old result lookups. All 1,888 runtime tests
and 1,026 session tests pass when run separately, together with runtime/session/app
TypeScript checks and repository checks. Concurrent suite/build execution timed
out two existing scale tests; separate complete runs passed unchanged. Special
navigation and production consumer migration remain open.

The completion gates above remain open, including full feature parity, adapter and
session/renderer/app migration, representative UI and performance validation, and
legacy retirement.

## Implementation evidence and remaining work

Initial implementation adds an internal owned-data boundary and version store.
These are infrastructure only and are intentionally absent from public exports.
The internal command coordinator owns inputs at submission and serializes
commands, including observer submissions. Reentrant commands produce distinct
reversible commits. Preparation failures do not stop subsequent commands.

Verified on 2026-09-05: 190 focused infrastructure/storage/model/command/calculation tests, package TypeScript build,
and repository `npm run check`. Tests include a 200-step seeded history timeline.
This does not establish spreadsheet behavior parity or public API completion.

The next increment adds a persistent numeric index, row/column cell storage and
a cell-only command capability. The capability owns inputs, reports net effects
from actual edits, and revokes writes at finish. It cannot access other stores
or publish. Seeded tests compare batched operations with an independent Map and
retain old versions. Initial measurements are recorded in
`packages/workbook-runtime/benchmarks/README.md`. Grouping bulk writes by radix
path reduced the 10,000-write benchmark from 192–312 ms to about 44 ms. The
broader performance gate remains unfinished.

The initial workbook model now accounts for authored sheets/cells, names, tables,
Pivot sources/definitions, sheet objects, defaults, settings, custom colors and
allocator state. Calculated cell values, spills, filter visibility and Pivot
results are separate from authored content. Exhaustive cell/sheet field ownership
tables require an explicit decision when the shared domain types gain a field.
Formula error instances cross through a plain-data codec; decoded instances are
detached. Numeric values are finite owned records. Settings/color preparation is
scoped, and real workbook aggregates have exact history tests.

44 existing Pivot definition/result type declarations were extracted unchanged
to `packages/core/src/pivot-definition.ts` and re-exported by the old workbook.
Core and old-workbook builds and all 1,224 old-workbook tests pass. No kernel
implementation was copied or made a dependency of the replacement. The new
package now uses the repository's baseline strict TypeScript options because
workspace source imports are compiled together with their consumers.

The development `WorkbookRuntime` now dispatches sheet visibility/gridlines/tab
color/freeze and custom-color commands through one coordinator. Sheet preparation
receives one sheet, not the workbook aggregate. The dispatcher checks the
cross-sheet last-visible-sheet invariant. Observer failures have an explicit host
reporter. Real command tests cover unchanged/rejected publication, stable reads,
history and reentrant submissions. The boundary checker rejects feature imports
of lifecycle authority and complete workbook aggregate types; a negative probe
verified the new rule.

Cell input parsing was extracted unchanged from old workbook recalc into
`formula-language/cell-input.ts` and re-exported for existing callers. All 1,224
old workbook tests and 102 formula-language tests pass, along with both builds.
The scoped authored-cell preparer reuses this parser, preserves cell metadata,
tracks grid requirements, and elides equivalent/canceled writes.

`cells.write` now prepares authored edits, sparse compiled-formula programs,
calculated values, spills and grid expansion before one commit. Calculation uses
the existing independent formula evaluator with detached ASTs and domain values.
The current baseline evaluates all indexed formulas, iterating spill aliases to
a stable topology. Tests cover transitive references, cycles and recovery,
malformed results rejecting the complete command, array collisions/dependencies,
spill removal, exact history without function reevaluation, a seeded dependency
timeline and retained snapshots. Registry methods are captured in a frozen
null-prototype capability; source definition replacement cannot affect an engine.

This is not formula parity. Incremental scheduling, named/structured references,
filter/Pivot providers and broader resource accounting remain unfinished. The baseline must be strengthened and checked against the existing
semantic corpus, not treated as a finished calculation engine.

Static dependency scheduling now uses an explicit stack over a sparse formula
and spill-anchor index. A reversed 15,000-cell chain computes correctly; range
ordering can span billions of empty rows without enumerating worksheet cells.
Static references only order evaluation: unused lazy branches do not create
cycle errors. Engine-owned, validated calculation limits bound cell reads,
dependency edges, materialized range/spill size and recursive dynamic references.
Limit failures survive the evaluator's error conversion and reject preparation
without changing the current version, emitting a notification or poisoning the
command queue. Focused tests cover these cases and captured options.

Limits currently guard engine-controlled work, not arbitrary host function
implementations or every evaluator intermediate allocation. Dynamic dependencies
still use bounded recursion; very deep dynamic chains reject atomically rather
than receiving the static scheduler's stack-independent execution. Full formula
parity and robust accounting for evaluator work remain required.

A test-only compatibility harness now compares 28 formula cases against the
existing engine, including aggregates, logical/reference functions, dates, text
and spill projections. It exposed and now covers missing authored-input reads
for FORMULATEXT/ISFORMULA. An independent timeline checks formula-text changes
with equal calculated values and exact undo/redo. The old workbook and full
formula preset are development dependencies only; production remains isolated.
The compatibility test has a separate TypeScript configuration because the old
engine uses console's DOM declaration. The production build still typechecks
against ES2022 without DOM, and the package build checks both configurations.

An independently reproduced spill cycle previously returned a number because an
in-progress anchor's error was discarded when reading its child. Calculation
now records the actual active cycle participants and retains that diagnosis
across spill topology passes, preventing failed spill removal from hiding the
cycle. Tests cover direct and multi-hop spill cycles, downstream error handling,
projection cleanup and recovery after editing. Lazy unused branches remain valid.

Sheet creation and complete sheet reordering now run through the coordinator.
Creation validates names/insertion position, allocates an identity provisionally,
initializes calculated stores and recalculates missing-sheet references before
one publication. Failures consume neither a revision nor an identity. Reordering
accepts only complete permutations and preserves sheet objects. Tests exercise
cross-sheet references/cycles, exact creation history, rejected names/orderings
and injected calculation failure. Evaluation now resolves user-facing worksheet
names separately from internal IDs; a sheet literally named `sheet-1` cannot
redirect references to the first sheet by accident. Deletion, duplication and their complete reference/ownership transformations remain unfinished.

Next: strengthen calculation coverage and scheduling, domain construction
validation and sheet lifecycle, then table/structural integration before general migration. The
public barrel remains empty intentionally: no partial spreadsheet API is offered
to consumers.
The schema is not yet a completed import or semantic-runtime contract: full
validation, dependency indexes, generated Pivot layout and extension ownership
remain to implement. Ordinary edits must not clone or scan the full cell store;
the broader storage benchmark gate remains open.
Keep all remaining gates open until directly verified.


Sheet rename now rewrites authored formula cells using the compiled-formula index,
plus defined-name formulas, table calculated/totals formulas, validation operands
and conditional-format operands before recalculation and one publication. Stable
ID-based references remain stable. Tests cover mixed-case qualifiers, apostrophe
escaping, unchanged strings/labels, metadata ownership, duplicate-name rejection
and exact history. The pure conditional-format formula mapper moved unchanged to
core and is re-exported from the legacy workbook. All 1,224 legacy tests and 103
formula-language tests pass after the extraction and case-insensitive qualifier
fix. General name/table calculation providers and full imported-document validation
are still open gates; the metadata rewrite tests exercise their authored schema,
not completed feature parity.


Calculation/reassembly for cell edits, sheet creation and rename now has one
root-only implementation. Features cannot import it (enforced by the boundary
checker). It does not publish or mutate candidates. A flat `workbook.batch`
composes commands against sealed intermediate states and publishes once; later
rejection/exception discards every earlier step, including allocator changes.
Intermediate calculation deliberately remains available for later spill guards.
One captured timestamp spans the batch. Tests cover one-entry history, rejection,
exceptions, spill guards, submission ownership and observer queue ordering.

Batch optimization remains unfinished: the current implementation recalculates
per effective member. Calculation resource accounting now spans the complete batch. Empty/all-unchanged batches do not publish; a batch with
effective intermediate steps records one commit even if later steps reverse
those edits. Host function implementations are trusted and must not depend on
rolling back external side effects. The new API remains development-only until
all migration gates are met.


A command-scoped calculation budget now spans every batch member and every spill
stabilization pass. It cumulatively accounts for cell/input reads, dependency
edges, formula evaluations and engine-materialized array/range cells. Per-array
size and active dynamic depth remain separate shape/depth limits. The capability
exposes accounting only, has no document access and never enters version state.
A failed charge is terminal for that budget; evaluator error conversion cannot
hide it. Tests prove that members which individually fit reject atomically when
their cumulative use exceeds the batch allowance, and later commands receive a
fresh allowance. Arbitrary host function work and uninstrumented evaluator
intermediate allocations remain outside these counters; full evaluator accounting
and incremental scheduling remain open requirements.


Rectangular defined names now have `name.setRange` and `name.remove` commands
with validated coordinates/scope, case-insensitive storage keys, table-name
collision checks and atomic recalculation. Worksheet-local names shadow workbook
names; explicit worksheet qualifiers select only local names, and configured
workbook qualifiers select global names. Range results use the same budgeted
reads, dependency-cycle detection and spill projection as cell references.
Tests cover definition/retarget/removal, exact history, equal definitions, scope
shadowing, missing qualifiers, spills, cycles, rejection and stable scope IDs
through sheet rename. Name rename and name-aware static dependency scheduling remain unfinished.
The full defined-name and calculation parity gates remain open.


`name.setFormula` now validates/canonicalizes formula definitions and calculates
them with relative/absolute reference translation, scope-aware lookup and owned
per-invocation evaluation frames. Named LAMBDA expressions use the evaluator's
actual invocation receiver for scope; they do not capture the original cell's
scope or mutate a workbook-wide context. Evaluation accounting includes name
execution and bounded recursive named function calls. Tests cover caller-relative
references, local nested names inside qualified functions, name cycles/recovery,
malformed definition rejection, exact history, recursive factorial and repeated
sibling invocations, recursion-budget rejection, and formula rewriting on sheet
rename. Name parsing/indexing is still a baseline rather than an incremental
compiled-name graph. Exhaustive existing name/function corpus migration and
structural/name-rename behavior remain required.


Static ordering now expands rectangular and formula-defined names with an explicit
work stack, scoped lookup and caller-relative reference translation. Name expansion
consumes the command dependency budget; repeated/cyclic name expansions terminate
without recursive traversal. Compiled cell programs retain name dependencies,
and the collector excludes nested LAMBDA parameters while preserving explicitly
qualified names. A 10,000-cell chain using one relative formula-defined name now
passes without recursive cell evaluation. Deep pure name-expression evaluation,
dynamic references and named-function invocation still use their bounded runtime
paths. Persistent compiled-name indexing and incremental dirty scheduling remain
unfinished. LET is not implemented by the existing formula packs and is not
claimed by the new lexical-dependency tests.


Calculation versions now include actual dependency observations in persistent
cell stores alongside programs and values. Records distinguish value ranges,
input-text ranges, scoped/resolved-or-missing name lookups and invoked function
IDs/volatility. Whole range reads retain one region rather than one entry per
cell, and nested formula reads are attributed to their own evaluation. Removed
formulas remove their traces; equivalent traces retain owned identities. Cycle
reads survive spill stabilization along with cycle diagnoses. Frozen registry
wrappers observe function lookup without exposing mutable registry state.
Tests cover INDIRECT retargeting, nested attribution, compressed ranges,
FORMULATEXT inputs, unresolved names, spill cycles, volatility and exact undo.
This establishes transaction-owned dependency evidence; incremental invalidation
and skipping unchanged evaluations are still to implement. No performance or
incremental-calculation gate is considered complete by this addition.


Cell edits now select dirty formulas via an ephemeral interval-tree reverse index
of committed reads. Invalidation propagates through value dependencies and old
spill footprints, distinguishes authored input reads, and seeds volatile functions.
Untouched formula values/projections/dependency records are retained. Spill
occupancy is a separate dependency: clearing blockers retries failed spills, and
new/crossing projections expand the dirty set before publication. Sheet/name
changes still request full derivation. Host functions must correctly declare
`volatile` when depending on changing external state; the counter history test
now declares this existing registry contract explicitly.

Tests confirm skipped unrelated deterministic calls, retained calculated identity,
blocked-spill recovery, crossing collision ordering and 50 seeded dynamic-reference/
spill edits matching forced full derivation. The budget tests now alter actual
precedents rather than relying on the removed recalculate-everything behavior.
`bun packages/workbook-runtime/benchmarks/calculation.ts` measured 10,000 independent
formulas over 10 warmed samples: about 71 ms per incremental edit command versus
491 ms per forced full derivation on this host. This is a focused comparison,
not the overall performance gate. Reverse-index rebuilding, formula/name scans,
spill alias enumeration, planning resource accounting and broader workload
benchmarks remain unfinished; persistent index updates are still required.


The reverse read index is now part of each immutable calculation version. A
persistent AVL interval tree retains untouched subtrees, updates only changed
read regions, removes obsolete reads and keeps exact history ownership. Trace
changes confined to names/functions preserve the read-index identity when their
range sets stay equal. Dirty selection queries this index directly instead of
rebuilding it from every trace. Seeded insert/delete/query tests compare against
brute-force rectangles and verify AVL height/max-bound invariants and retained
versions; sorted insertion and no-op updates are also covered.
The same focused 10,000-formula benchmark now measured roughly 52 ms per edit
and 485 ms for forced full derivation (host measurements, not a broad guarantee).
Formula-location scans, volatile seeding scans, prior spill-alias enumeration,
compiled-name caching and broader structural/performance validation remain open.


Ordinary cell edits no longer enumerate all formula programs during projection
cleanup, dependency finalization or scheduling. Those phases use the dirty set.
Volatile formulas and spill anchors now have persistent cell indexes updated
with committed trace/projection changes and restored with history. Full derivation
still explicitly enumerates all formulas; ordinary edits enumerate volatile cells
and spill anchors only. Tests cover conditional volatility activation/deactivation,
spill resize/removal and exact restoration of both indexes. The focused 10,000
independent-formula benchmark measured approximately 0.54 ms per incremental
edit versus 500 ms for forced full derivation on this host. These small edits
contain no spills; spill-child alias materialization remains a separate workload
and optimization gap. Broad performance gates, full semantic parity and consumer
migration are still unfinished.


`workbook.setSettings` and explicit all/volatile recalculation commands now use
the common atomic derivation path. Existing literals retain their authored values;
new inputs use the committed locale/separators. Workbook identity changes rewrite
qualified name formulas across the explicit formula-bearing stores. Construction,
sheet creation/rename and workbook-name edits reject ambiguous workbook/sheet
qualifiers. Tests cover settings and calculated results appearing together,
unchanged settings, locale-dependent new input, qualifier preservation, invalid
settings, explicit volatile/all recalculation, exact history and injected
calculation failure with no partial settings commit. Broader formatting/provider
parity and remaining document features are still open.


Sheet deletion preparation now validates last-visible-sheet and transitive Pivot
source constraints without mutation, plans owned table/Pivot removals, removes
local names, permanently breaks deleted rectangular targets and preserves general
name authoring bases on a surviving sheet. A separate root helper removes deleted
calculation owners and their read-index entries while retaining surviving dynamic
read targets. Unit tests exercise these distinctions and retain original versions.
The delete command is not exposed yet: chart/slicer/timeline cleanup, authored
reference cleanup and root integration must be completed together before the
operation is usable. These helpers are preparation work, not deletion parity.


Deletion preparation now covers chart source kinds, series value/name/X/bubble
references, linked titles/axes, orphan PivotCharts, slicer/timeline membership and
object ownership. It retains unrelated object identities and literal labels.
Pivot cleanup removes filters owned by deleted slicers and returns explicit
surviving-result refresh obligations. Tests cover all these roles, retained
inputs, special record keys and unchanged identities. The command remains
unexposed until authored cleanup and Pivot refresh obligations can be composed
with root calculation; returning a structurally cleaned but semantically stale
Pivot result is not an acceptable deletion implementation.

Pivot source resolution, normalization, grouping, aggregation, value calculations
and tabular layout now live in `@msheet/pivot`, with no workbook dependency. The
old engine uses explicit compatibility exports; its lifecycle and transport remain
separate. Seven domain test files moved with the algorithms rather than retaining
duplicate implementations. The new package is included in workspace build/test
scripts and has enforced core/formula-only production dependencies.

Extraction exposed a staged-job ownership bug: caller input was retained until
later stages, and getters exposed retained results. Jobs now capture data at
submission and detach outputs; tests mutate inputs before/between stages and
mutate returned results. Record copying preserves special keys and spreadsheet
errors while rejecting accessors, cycles and executable values. The worker
transport retains an already cached source-member list instead of replacing it
with a detached equivalent. Numeric/timing callbacks remain trusted executable
policy, and broad allocation/performance validation remains open.

Validation after extraction and ownership changes: 102 Pivot domain tests, 1126
remaining workbook tests and 190 replacement-runtime tests pass. The combined
corpus retains the 98 moved domain tests and adds four ownership tests. Root
deletion integration, captured-source/result conversion, placement checks and
surviving Pivot refresh publication are still required; deletion remains unexposed.

The replacement now converts nested domain spreadsheet-error instances into
owned plain records before publication and restores private instances for domain
calls. This codec establishes ownership, not feature-schema validation. Tests
cover nested errors, independent restores, special keys, accessors and forbidden
authority. `preparePivotCalculation` accepts only a captured source, definition
and locale and returns sealed results, effective grouping metadata and layout.
Calculated Pivot state now retains that source snapshot for exact history and
future drill-through even after unrefreshed source edits. A test removes a slicer
filter, derives the enlarged result, and verifies the prior result is unchanged.

A separate scoped placement preparation checks safe coordinates and extent,
source/merge/table/sibling Pivot collisions, authored content and complete spill
footprints. It proposes grid growth without mutating the candidate sheet, permits
formatted blank cells, and represents zero-area output with no generated region.
The caller must provide final sibling regions when preparing multiple refreshes.
The helper traverses sparse cells rather than all coordinates; range-indexed
lookup and Pivot computation resource accounting still need scale work.

Validation: 198 runtime tests, both runtime TypeScript builds and root checks
pass. These additions are not an exposed deletion command. Source capture from
candidate authored/calculated stores, dependent formula/result synchronization,
revision assignment, placement composition and atomic publication remain open.

`preparePivotSource` now captures one candidate sheet's authored inputs and
completed formula/spill results through a scoped read adapter. It reserves source
area before row/record allocation and charges every resolver read, including
type/format inference. It rejects missing owners, invalid bounds and formulas
without a candidate result; it preserves table column identities and excludes
totals. Formula/spill values take precedence over formatted blank authored cells.
Tests retain captures across subsequent commands and cover those distinctions,
materialization limits and read limits. Source-dependent formula/Pivot ordering
must still be composed by the root before command publication.

The shared source resolver now rejects fractional, nonfinite and unsafe range
coordinates before reading or allocating, and materializes records with a null
prototype so `__proto__` field IDs retain their values. Tests cover both defects.
Validation: 202 replacement-runtime tests, 104 Pivot-domain tests and 1126
remaining workbook tests pass, with relevant builds and root checks. These counts
do not establish deletion or full feature parity; the command remains unexposed.

Generated Pivot cells now have a distinct immutable projection, stored alongside
formula calculation state rather than written into authored cells. Projection
preparation validates extents, offsets and overlapping regions, charges emitted
cells, and retains complete footprints even where the layout contains blank gaps.
Root calculation rebuilds the projection from prepared results and preserves
unchanged sheet-projection identity. Actual changed/removed footprints invalidate
value and occupancy readers through the committed reverse index. Formulas read
generated values; array spills cannot enter generated footprints; cell-write
commands reject generated positions, including blank gaps. Source capture also
reads the candidate generated projection, preserving generated display formats
and falling back to authored formatting where appropriate.

Tests change/remove generated values and verify transitive incremental formula
updates, unchanged authored cells and retained earlier versions; they also verify
blank-position write rejection, spill blocking/recovery, malformed projection
rejection and capture of generated headers/values. All 206 runtime tests, runtime
builds and root checks pass. Mixed formula/Pivot dependency scheduling, cycle
handling, result refresh composition and deletion publication remain open.
Projection currently rebuilds sparse layout data during derivation; broad scale
validation and more selective reuse remain required before migration.

Pivot dependency planning now follows actual formula value/occupancy reads
through sparse formula/spill providers to scheduled Pivot outputs. It orders
valid upstream dependencies, detects concrete Pivot cycles with an explicit
stack, and avoids enumerating empty coordinates. Formula-only cycles do not
become false Pivot cycles. Provider visits, traversed reads and graph construction
charge the command dependency budget. Tests cover transitive and direct cycles,
sheet identity, blank generated regions, a 15,000-formula chain and wide ranges.

The root candidate adapter derives providers from committed calculation traces
and current spill footprints. Range sources include their headers; table sources
read only their body, excluding metadata headers and totals. Authored-input-only
reads do not create generated-value dependencies. Only scheduled refresh IDs
participate as Pivot providers: an unrefreshed manual Pivot is a cached value for
that calculation. Integration tests exercise actual candidate reads, including
FORMULATEXT and empty/headerless table bodies. The last full runtime suite passed
212 tests; the subsequent focused dependency/projection suite passed all 10 tests
after the added table-body case, and both runtime builds pass. Root checks also
pass. The plan is not yet an executing refresh scheduler: root must recompute and
revalidate it when dynamic reads or proposed result extents change, before atomic
publication. Deletion remains unexposed.

Root refresh preparation now captures each shared source once from a coherent
candidate, computes all requested proposals and validates their proposed extents
together. It retains committed extents only for unrefreshed siblings; obsolete
extents of refreshed siblings do not cause false collisions when one shrinks and
another expands. Preparation returns sealed result proposals and requested grid
growth, without assigning result revisions, changing allocator state or publishing.
Missing owners are checked before computation, and domain/source/budget failures
return rejection without leaking partial proposals. Tests use real source capture
and Pivot calculation to exercise simultaneous shrink/growth, final collisions,
shared capture identity, grid growth and revision preservation.

The runtime build and four focused refresh tests pass after correcting a fixture
expectation for the total-only layout width. The preceding full run passed the
other 213 tests, and root checks pass. This is one refresh-proposal phase, not the
complete scheduler: execution must settle formula/Pivot dependencies, revalidate
dynamic reads and extents, and install revisions once for the whole command.
Pivot aggregation/layout allocation accounting also remains incomplete; source
capture budgeting alone does not bound all computation intermediates. Neither
refresh nor deletion is exposed as a public runtime command yet.

Pivot computation now accepts an invocation-only allocation capability separate
from captured source/definition data. Staged jobs capture the callback at creation
and exclude it from returned results. New accumulator slots reserve before
allocation; dense merge workspace reserves before key-array construction;
semantic result emission, post-aggregate value output and rectangular layout
reserve their cells before materialization. Runtime refresh preparation connects
this capability to the same command budget used for source capture.

Tests cover row/column expansion failure with no partial job output, layout
reservation before grid construction, callback capture, cumulative use across
computations, and refresh rejection when capture alone exhausts the budget.
All 108 Pivot-domain, 217 runtime and 1126 remaining workbook tests pass, with
relevant builds and root checks. This closes specific expansion paths, not all
resource accounting: grouping/hierarchy allocations, repeated merge intermediates,
copying overhead and general execution work still need coverage and scale checks.
Dependency-settling refresh execution and atomic deletion remain unfinished.

Refresh proposals are now bound by private identity to the exact candidate that
produced them. Root installation rejects copied or stale proposals, installs
prepared result data and grid growth into a provisional candidate, and derives
generated output plus dependent formulas before returning it. Result revisions
advance from the original command base, so repeated provisional passes do not
consume additional revisions. The command coordinator remains the sole publisher.

Follow-up derivation can retain unrelated volatile values already evaluated for
the command while still recalculating volatile formulas invalidated by changed
dependencies. Tests cover one publication containing both Pivot and transitive
formula results, exact undo/redo without recomputation, no notification or state
change after a dependent-calculation budget failure, stale/copied proposals,
revision stability across passes and both volatile cases. All 221 runtime tests,
runtime builds and root checks pass. This installation phase does not yet settle
mixed dynamic dependencies; scheduling/revalidation and final command integration
remain required before refresh or deletion can be exposed.

The root now has a budgeted refresh-settling loop. Each private pass prepares
simultaneous results, installs them provisionally, recalculates dependent
formulas, then recaptures each shared source from the resulting candidate.
Another pass runs when captured source data differs. Once source data agrees,
the observed dependency graph is revalidated: matching numbers alone do not
permit a Pivot cycle. All passes share the command budget and timestamp and keep
result revisions anchored to the command's original base. The incoming candidate
must already contain the command's initial formula calculation.

Tests cover a Pivot/formula/Pivot chain requiring multiple private passes but
one publication, fixed-value cycles, nonconverging cycles bounded by budget,
late-budget rejection without state or notification changes, and an INDIRECT/IF
dependency change that introduces a cycle despite unchanged source values. The
full runtime suite passed 224 tests; after adding the dynamic-reference case,
all 12 focused refresh tests and both runtime builds pass. Root checks pass.
Scheduling remains incomplete: round evaluation still needs dependency-aware
treatment of intermediate source errors and placement conflicts that a later
valid pass could resolve, plus broader scale/resource validation. Refresh and
deletion remain unexposed pending those cases and full command integration.

Refresh scheduling now retains independent acyclic work even when another graph
component is cyclic. When a simultaneous proposal fails, it tries dependency
ordered prefixes privately, skips proposals whose semantic result data is
unchanged, installs actual progress, and retries the complete group. This keeps
simultaneous placement changes available while allowing upstream work to repair
a downstream source. Missing owners and exhausted budgets still reject directly.
Source-capture failures encountered after provisional recalculation cause another
settling attempt rather than immediately discarding potentially repairable work.

Tests verify that upstream refresh repairs an error-valued header and changes a
downstream conditional from a self-cycle to a valid read before one publication;
a permanent downstream error discards all provisional upstream changes. Graph
tests retain ready independent work alongside a cycle. All 228 runtime tests,
runtime builds and root checks pass. Remaining scheduling coverage includes
intermediate geometry conflicts requiring other combinations of ready results,
newly discovered dependencies outside an existing result footprint, and broader
resource/scale behavior. Full refresh/deletion command integration remains open.

Pivot refresh computation now captures successful results and recoverable failures
per candidate before attempting placement. Shared sources (including failures) are
captured once, and placement retries reuse sealed computations. Attempt identity
is bound privately to the exact immutable candidate; copied or stale attempts and
uncomputed IDs are rejected. Budget exhaustion remains terminal for the command.

The scheduler tries the successful group together before dependency prefixes.
This permits simultaneous sibling resizing even when another source fails first
and its dependency lies outside the siblings' old footprints. A regression starts
with an error-valued header, grows one Pivot while shrinking another, repairs the
header through the new generated footprint, and observes exactly one publication.
Existing permanent-error and late-budget tests continue to verify rollback.
All 230 runtime tests, both runtime TypeScript checks, and root checks pass.
Arbitrary intermediate placement combinations, broader resource accounting and
scale coverage, full refresh/deletion commands, and consumer migration remain
unfinished. This is an internal scheduling improvement, not a completed engine.


The replacement snapshot now exposes a budgeted sparse `usedRange` query. It
includes authored/calculated/generated cell content, explicit cell formatting,
spill children, merge extents, border owner cells, conditional-format ranges and
validation ranges. Range owners contribute endpoints without enumerating their
area. Old snapshots retain their original extents through undo/redo.

The replacement session exposes `selectCurrentRegion` and `goToLastCell`.
Successful navigation uses the existing merge-aware selection, recent-target and
single-publication path without workbook/history writes; empty-sheet last-cell
navigation and resource exhaustion retain the current selection and draft.
An isolated blank current region selects that cell, matching existing behavior.
Runtime tests cover sparse million-row rules, format/border/merge extents, spill
undo/redo, immutable results and bounded traversal; session tests cover editing,
notifications, recents and failures. Special-cell predicate selection and production
navigation consumers still need migration; the full completion gates remain open.


The snapshot now exposes `visibleRanges`, a budgeted interval query that combines
manual hidden rows/columns, settled filter visibility and collapsed outlines.
It subtracts hidden intervals and returns row/column rectangle products without
scanning the grid area. It validates every range and charges metadata traversal,
sorting, temporary intervals and output allocation against one read budget.
Input range order and disjoint areas remain intact; results are deeply immutable.

The replacement session's `selectVisibleCells` searches the used range when one
cell is selected, otherwise the exact selected areas. Successful results expand
merge geometry, cancel editing and publish once without altering recent targets
or workbook history. Empty results and budget exhaustion preserve the draft and
selection. Coverage includes a cellwise visibility oracle over 64 masks, settled
filters, retained snapshots, large ranges, output limits, disjoint selections and
merges. All 1894 runtime and 1031 session tests, package/app TypeScript checks and
repository checks pass. Predicate-based special-cell selection and production
consumer migration remain unfinished.


The snapshot now exposes `specialCellRanges` for blanks, constants, formulas,
errors and data-validation cells, including constant/formula value-type filters.
Content classification reads the authored/calculated/generated union once per
coordinate per input area. Blank selection computes the complement of occupied
coordinates, so even very large empty rectangles avoid dense reads. Validation
selection intersects rule ranges directly. Budgeted rectangle coalescing removes
overlap while preserving exact membership; traversal, options, intermediate
storage and output work share one read budget.

The replacement session exposes `selectCellsByKind`. It shares the visible-cell
selection path: used-area fallback from one cell, exact disjoint-area search,
merge-aware selection, one notification, unchanged recents/history, and draft
preservation on no matches or calculation limits. Tests cover value categories,
spill children, empty-string formula results, validation intersections, old
snapshots, large sparse blanks, overlapping/reversed range membership and
session failure atomicity. Production Go To dialog/command routing and the
remaining consumer migration gates are still open.


Go To now has replacement-owned navigation command/result types and
`executeWorkbookGoToCommand`, which routes reference and special-selection
commands without exposing workbook commit outcomes or legacy target objects.
The production dialog consumes that narrower immutable read-model contract
through the app UI facade. Its presentation is shared between runtime bindings;
DOM focus return remains supplied by the browser host. English and French
calculation-limit messages preserve the open dialog on failed navigation.

Three DOM integration tests exercise the actual dialog against the replacement
session (named navigation and resource-limit failure) and the current production
wrapper. All eight existing Bun.WebView Go To scenarios pass, including errors,
current region, last cell, value predicates, validation, value-type filtering and
visible cells. All 1034 session tests, session/app TypeScript checks and repository
checks pass. The production wrapper still binds the legacy session: this removes
the dialog's legacy result dependency, but is not the full runtime cutover.

The replacement session now owns `createTableFromReference`, including input
resolution and a private captured selection intent. Successful creation publishes
the table, selection and history together. Undo/redo restores both workbook and
selection. A later navigation/edit supersedes the pending selection intent;
hidden targets are rejected both when resolving the draft and when executing a
queued dialog command. Direct runtime table commands retain their own semantics.

Create Table presentation now accepts the narrow command/result contract with
synchronous or asynchronous dispatch. It awaits creation, blocks duplicate
submits, preserves editable errors and ignores settlements after dismissal or
unmount. Production still supplies its current session binding; the same dialog
is tested with the replacement session. Coverage verifies successful creation,
late rejection after dismissal, correction after rejection, cross-sheet targets,
queue visibility changes and atomic selection/history publication. All 1037
session tests, three dialog DOM tests, both existing create-table Bun.WebView
tests, session/app TypeScript checks and repository checks pass. Full production
runtime and persistence cutover remain open.


The replacement snapshot now exposes `findCells` with sheet/workbook scope,
row/column order, optional local range, case/whole-cell matching and formula-input
or formatted-value search. It scans sparse authored/calculated/generated layers
with per-coordinate deduplication, retains captured sheet names and values, and
returns deeply immutable matches. Spill values participate in display search.

Wildcard matching uses a budgeted dynamic program for `*`, `?` and tilde escapes,
with Unicode character and case-folding behavior. Literal single-character
comparisons use fixed-size regular expressions; wildcard repetition never enters
a backtracking regular expression. Pattern work, cell traversal, matching, sorting
and match allocation share the query budget. Tests compare wildcard behavior to
an independent small-input regular-expression oracle, reject adversarial wildcard
work, and cover sparse large sheets, ordering, ranges, quoted sheet labels,
formatted values, spills, old snapshots and invalid input. All 1903 runtime tests,
runtime/session/app TypeScript checks and repository checks pass. Find-next
navigation, replacement commands and dialog integration remain to be migrated.
