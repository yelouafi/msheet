# Workbook runtime replacement

Status: the default app uses the replacement runtime; final acceptance and legacy retirement remain in progress.

Scope clarification (2026-09-12): the user does not require migration from old
native formats. Earlier v0/v1 and legacy-autosave preservation requirements are
superseded. Focus acceptance on the final runtime, current native saves, XLSX
support, product behavior, responsiveness, memory and removal of legacy code.

Replacement grid overlays now clip against visible scrollbar tracks as well as
their frozen panes. Growing editors and checkbox hit targets cannot cover the
canvas scrollbars. Renderer tests cover both axes, either axis alone, and no
scrollbars; a browser regression checks pointer access beside a growing draft.

The package exposes `createWorkbookRuntime`, used by the default application.
Production cutover does not by itself establish full feature or migration parity.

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
- Trusted host formula-pack installation is queued separately from plain-data
  authored commands. Each immutable workbook state retains its own captured
  formula environment; snapshots and history never observe a later registry.
  Function implementations remain outside persisted document data.
- Actual writes generate changes used for history and invalidation. Explicit
  semantic dependencies supplement these changes, not duplicate write lists.

## Completion gates (all required)

- [ ] Complete authored-state schema and matching semantic runtime, with domain
  validation, import ownership, numeric values and formula extension ownership.
- [x] Stable versions; atomic commit; stale/foreign/reused plan rejection;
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
- [ ] Current-native and XLSX adapters with full supported behavior.
- [ ] Existing semantic tests ported; construction/command parity, differential,
  metamorphic and seeded tests; injected failures at preparation boundaries.
- [ ] Full builds, boundary checks, tests, representative UI smoke checks and
  scale/performance benchmarks. No legacy kernel behind a compatibility facade.
- [ ] Retire old workbook implementation after consumer and behavior parity.

The current requirement-to-evidence review is in
`workbook-runtime-requirements.md`. A checked runtime invariant does not close
the remaining feature-parity, consumer or retirement gates.

## Current implementation status

The default React entry mounts `WorkbookWorkspace` through the replacement
runtime/session, with native-v2 persistence and runtime file adapters. The latest
full validation passes all builds and 11,450 tests across 37 workspaces.
The current compiled browser evidence is recorded in the requirements matrix. The root commands now include data-validation.
Large-workbook responsiveness, remaining UI/adapter acceptance and legacy
source/API retirement remain open; [the requirements matrix](workbook-runtime-requirements.md)
is the current gate-by-gate status.

## Earlier implementation milestones (historical)

Later verified entries supersede the counts and migration-gap statements below.

The replacement workspace now includes the named-range manager, backed by
session commands and exact-identity name reads. Its shared dialog retains the
legacy presentation, protects stale drafts, and restores picker selections
through session. DOM and Bun.WebView tests cover the connected flow. Renames
that would capture another scope now preserve explicit current-workbook references; see
`workbook-runtime-cutover-audit.md` for the other production cutover requirements.

The private replacement package exposes a development factory with immutable
snapshots, command execution, opaque history restoration, and commit subscriptions.
Internal storage and preparation capabilities remain inaccessible through that API.
It supports blank construction, format-neutral document export and validated public
document loading. Feature parity and production consumer migration remain unfinished.

The latest repository-wide run passed all builds, boundary checks and package
tests, including 2,348 runtime tests, 1,429 session tests, 76 interaction tests and
681 app tests. Focused replacement-grid Bun.WebView checks have also passed.
These results establish their exercised behavior, not completion of all gates
or the browser release suite. `workbook-runtime-cutover-audit.md` records the
current concrete cutover blockers and next verification work.

Current migration gaps confirmed in source:

- The replacement Named Range Manager is connected through session, DOM and
  browser tests. Formula scope capture uses `[0]!Name` when no workbook label
  is available, with rename/move, reload, history and XLSX regression coverage.

- The default `apps/msheet/src/main.tsx` path now mounts the replacement workspace
  without loading the legacy store. On first use it migrates the authoritative
  legacy browser save into a separate native-v2 record, preserving the originals.
  Twelve default compiled release tests pass, including page, split-pane and view controls and app/worker isolation;
  remaining legacy consumer and browser-suite retirement is still open.
- `packages/workbook-runtime/src/commands.ts` exposes copy/paste/move and directional
  copy/series fill and drag autofill. Session commands, grid shortcuts, series-dialog
  controls and renderer-owned drag previews are wired in the replacement workspace;
  production cutover remains open.
- The replacement workspace now opens and downloads native/XLSX files through
  runtime adapters. The default production host uses these adapters and passes the compiled
  file-flow checks; broader supported-feature comparison remains open.
- Browser rich clipboard transport supports a versioned range-document payload
  across replacement sessions and reloads, plus authenticated in-process captures.
  Legacy-to-replacement payload import is covered by producer-fixture and browser
  tests. Reverse legacy export and actual macOS/WebKit rich clipboard transfers
  now have producer/consumer and browser evidence, including context-menu paste.
  Ordinary external-text paste remains unverified while the Mac is locked;
  compatibility limitations are recorded in `workbook-clipboard-interoperability.md`.
- The legacy workbook implementation remains present. Full consumer retirement,
  broad parity evidence and representative scale/performance gates remain open.

The following implementation milestones are chronological; later entries supersede
earlier milestone limitations. The completion gates above remain authoritative.

Cell shifting is now available in the replacement workspace through the Cells
control. Session captures the selected rectangle (or active cell for disjoint
selections), retains the edited rectangle on completion, respects later queued
navigation and expands completion for merges. The four insertion/deletion
directions use semantic commands with existing English/French presentation labels.
Shared structural submission handles whole-axis and fixed-lane edits without
moving geometry or spreadsheet decisions into React.

Validation: 1,429 session tests, 18 structural-control DOM tests, session/app type
builds and repository checks pass. Bun.WebView verifies all four directions,
formula references, focus return, undo/redo and persistence after reload; the four
existing structural/visibility/outline/context-menu browser tests also pass. The
captured cell-shift screen was visually inspected. This completes the replacement
cell-shift UI path, not the production cutover and legacy-retirement gates.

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
options remain intact; losing the last selected column detaches the source
(as corrected by the later deletion parity review), preventing an implicit
all-column selection. Charts with implicit selections are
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
grid. Deleted references become REF errors. Mixed-sheet ranges are preserved as
a unit; unproven dynamic range expressions reject rather than receive partial
endpoint edits. The mixed-sheet preservation rule supersedes the initial strict
rejection after review of the legacy partial-lane contract. Runtime work is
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

### Clipboard migration prerequisite: independent text codec

The replacement command catalog has no cell range-copy/paste command yet.
Legacy clipboard capture still relies on workbook range-transfer payloads for
authored cells, calculated materialization, borders, validation, conditional
formats and column widths, plus copy/cut provenance. Session clipboard state
and overlay binding cannot substitute for those missing transfer semantics.

The reusable TSV parser/serializer now lives in `session/clipboard-text.ts`
without workbook imports; the old clipboard module re-exports it. Immutable row
arrays are accepted. A discovered round-trip defect is fixed by quoting lone
empty fields, preserving single blank cells and trailing blank rows. Tests cover
quoted tabs/newlines/quotes, host CRLF, empty documents and blank rows. This is a
shared codec prerequisite, not a completed replacement copy/paste path.

### Replacement text paste command

`WorkbookSession.pasteText` and `session.pasteText` now submit external text
through the session command owner. The target coordinate and navigation epoch
are captured at submission; parsing and merge/worksheet checks use the workbook
at that command's queue position. The resulting `cells.write` command uses the
runtime's interpretation, validation, calculation and atomic publication, with
one history entry. Completion selects the pasted rectangle only if later
navigation or editing has not superseded that intent. Unchanged writes update
the selection without adding history.

Transport parsing is limited to 8 million UTF-16 units and 250,000 fields;
field limits are enforced during parsing, before a full write list is allocated.
Runtime calculation limits remain independent. Tests cover formulas, quoted
multiline text, undo/redo, queued navigation, queued merge rejection, unchanged
writes and transport/runtime limit rejection. Rich internal copy/cut/paste,
paste-special modes and browser clipboard wiring still remain outstanding.

Additional session integration tests verify text-paste grid growth and exact
extent restoration on undo, French numeric/boolean interpretation after an
earlier queued settings change, and whole-paste rejection for protected cells
or a failing validation rule. These tests use the real replacement runtime;
rejections retain the identical session snapshot. All 1,116 session tests and
the session build pass.

### Replacement text-paste interaction and browser event adapter

`WorkbookInteractionController.handlePasteText` routes grid text to the queued
paste command and editor/formula-bar text to draft insertion. It leaves paste
unhandled for unavailable surfaces or committing drafts. Grid shortcuts still
leave browser paste events available instead of trying to read the clipboard
from a keyboard event.

The app-side `handleWorkbookTextPasteEvent` reads `text/plain`, prevents native
paste only for accepted intents, and returns the command promise for host error
presentation. DOM integration tests send a React paste event through the real
controller/session/runtime and verify default prevention and cell content.
Image-only, already-handled and unavailable-editor events remain unconsumed.
The production host still needs to mount the replacement controller and attach
this adapter; rich clipboard MIME handling remains pending.

### Replacement text-copy read model

`getWorkbookClipboardTextReadModel` projects selected cells into formatted TSV
from one captured session snapshot. Disjoint selection gaps remain blank, so
unselected values in the bounding rectangle do not enter the clipboard text.
The projection uses localized cell display formatting and the independent TSV
codec, with limits on field count, text size and selection-membership work.
Editing, intersecting merges and exhausted reads return explicit unavailable
reasons. No clipboard/browser mutation occurs in the read model.

Tests cover localized numeric formatting, quoted multiline text, disjoint gaps,
old-snapshot stability and merge/read-limit rejection. All 1,118 session tests,
session/app builds and repository checks pass. Browser copy-event wiring and
rich transfer capture remain outstanding.

### Replacement copy interaction and browser event adapter

`WorkbookInteractionController.handleCopyText` exposes the text projection only
for the grid keyboard target with no active edit. Cell editor and formula-bar
copy remain native text-selection operations. The app-side
`handleWorkbookTextCopyEvent` writes available text to `text/plain` and consumes
the event only after that write succeeds; unavailable results remain available
to host feedback code. Copy does not alter workbook, selection or history.

DOM tests exercise an actual React copy event through the replacement
controller/session and verify quoted multiline output, default prevention,
unchanged session state and unconsumed unavailable/editor cases. All 57
interaction tests, the focused DOM tests, builds and repository checks pass.
These adapters still require production replacement-host mounting; internal rich
copy/cut/paste capture and provenance remain unfinished.

### React canvas host for replacement frames

`WorkbookGridCanvas` mounts the existing viewport canvas component and paints
replacement `createWorkbookGridFrame` output through the shared renderer surface
controller. Renderer model/painter factories are now public entry points; React
supplies the canvas, pixel ratio and font-loading cache revision without deriving
cell geometry or spreadsheet meaning. The component has no legacy store/runtime
binding.

A DOM test mounts real replacement frame output under React StrictMode with a
recording canvas context, verifies displayed cell text changes and checks backing
pixel dimensions after viewport/DPR changes. The focused DOM test,
renderer/app builds and repository checks pass. This verifies host lifecycle and
paint calls, not visual pixels in a browser. Input/editor overlays and production
root mounting remain outstanding.

### Replacement DOM cell editor

`WorkbookCellEditor` renders the shared editor surface from captured edit state
and renderer placement. DOM text/caret changes, paste and editor keys dispatch
through the replacement interaction controller. Composition text stays local
until IME completion; composition Enter cannot commit, and a composition tied
to an externally replaced draft is discarded. Committing drafts are read-only.
Handled key-up events do not overwrite the command's new caret/selection.

The shared surface now accepts optional composition, paste, selection and
read-only props. Legacy callers retain their behavior. Three DOM tests use real
session/controller/frame derivation to verify typing, selected-text paste,
one-step commit history, composition completion and stale-composition rejection.
The tests, app build and repository checks pass. This component still needs
production root integration, measured growth, formula-assist menus and the
host's blur/focus policy; it is not yet a full replacement for `CellEditor`.

The editor now retains a cancelled-composition guard after external draft
replacement. Late changes before composition-end and trailing composition input
events are ignored, restoring the replacement draft's text and caret. Ordinary
typing resumes normally. The DOM regression covers both late-event sequences,
selection restoration and subsequent typing; the editor tests, app build and
repository checks pass.

### Measured replacement editor growth

The DOM editor reports intrinsic scroll width/height with temporary padding,
border and minimum-size removal, restoring styles immediately after measurement.
`createMeasuredGridCellEditorViewModel` owns growth, shrinkage, vertical insets
and the resulting rectangle. Invalid measurements fall back to cell defaults.
The shared surface accepts a supplied border width without changing legacy
defaults.

The new growth regression exposed an editor zoom mismatch: inferred header scale
did not track the replacement grid's explicit zoom. The replacement editor now
passes zoom into the shared placement helper, keeping typography, padding and
borders consistent. Renderer tests cover zoomed growth/shrinkage and invalid
measurements; DOM tests cover measurement reporting, restored styles and shorter
drafts shrinking again. All 428 renderer tests, four focused editor DOM tests,
builds and repository checks pass. Browser visual verification and formula-help
menu/root integration remain pending.

### Real-browser replacement editor verification

A repeatable Bun.WebView fixture now mounts `WorkbookGridCanvas` and
`WorkbookCellEditor` together using the replacement session/controller/frame.
The browser test checks intrinsic long/multiline growth, shrinkage, caret
placement, absence of internal text overflow and doubled editor sizing/fonts/
borders at 2× zoom. It also checks the textarea and colored text layer occupy
exactly the same rectangle.

Screenshot inspection caught a real layout failure before utility styles were
available: the colored layer and textarea could stack vertically. Their essential
absolute positioning, overflow, resize and outline styles are now explicit in
the shared surface. The rerun passes all 10 browser assertions, and both long
and zoom screenshots were visually inspected. Four editor DOM tests, the app
build and repository checks also pass. Screenshots are under
`apps/msheet/.tmp/replacement-editor-{long,zoom}.png`.

This fixture verifies the replacement components together; the production root
and remaining editor menus/clipboard semantics still require migration.

Editor focus acquisition is now separate from text/caret synchronization. Only
a new editor identity or an explicit host focus transition requests focus;
background draft changes update the textarea and selection without stealing
focus from another control. A DOM regression keeps another input focused while
the draft and caret change, and the real-browser fixture confirms that clicking
a draft-update control does not refocus the textarea. Five editor DOM tests,
the browser check, app build and repository checks pass.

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

The replacement session now exposes `findAll`, `findNext` and `selectFindMatch`.
Find-all reports captured immutable matches or explicit empty/limit outcomes.
Find-next orders by workbook sheet position and the chosen axis, begins after
the active cell and wraps. Hidden-sheet matches remain available in find-all,
while navigation skips hidden sheets. Selecting a saved match revalidates its
sheet identity, visibility and current grid bounds rather than trusting labels.

Successful navigation expands merges, cancels editing and publishes once without
changing workbook history or Go To recents. Empty/no-match/limit outcomes and
invalid saved targets retain selection and editing. Tests cover row/column wrap,
cross-sheet navigation, hidden/deleted target identities, old results, merge
anchors, notifications and limit failures. All 1040 session tests, session/app
TypeScript checks and repository checks pass. Replacement mutations, stale-match
write validation and production Find dialog integration remain unfinished.


Replacement search now uses a bounded leftmost/longest wildcard matcher with
literal replacement strings, first/all occurrence modes, exact no-op counts and
Unicode character offsets. A shared tokenizer serves matching and replacement;
query token storage and replacement text/offset buffers are explicitly budgeted.
Parity tests cover escapes, Unicode, case, greedy wildcards and literal dollar
sequences, plus adversarial matching and output expansion limits.

`WorkbookSnapshot.findReplacements` returns immutable proposed user inputs and
occurrence counts over one captured version. `WorkbookSession.replaceAll` captures
options and sheet scope at submission, then searches the latest version when its
queue turn executes. It submits all resulting writes as one revision-guarded
workbook batch. A protected destination rejects every provisional write; no-op,
no-match and limit outcomes preserve history and drafts. Tests verify queued
input rechecking, caller-option ownership, newer selection preservation, workbook-
wide one-publication commits, exact undo/redo and localized formula replacement
with recalculation. All 1906 runtime and 1044 session tests, runtime/session/app
TypeScript checks and repository checks pass. Single-match replacement and
production Find/Replace dialog integration remain unfinished.

The replacement session now exposes `replaceMatch` and `replaceNext`. Submitted
options, target/start coordinates, navigation epoch and edit identity are captured
by the command owner. At execution, saved targets are checked against current
sheet visibility/bounds and matched again; next-result ordering uses the captured
start with current results and wraps through visible sheets. Only the first
occurrence is replaced. Changed cells use the existing guarded batch write path.

Successful writes publish result selection and edit cancellation in the same
session notification. A later navigation or draft change prevents focus theft.
No-op replacements still select their match without adding history, including
localized-text replacements that normalize to the same canonical formula. Tests
cover rechecking saved matches after earlier queued writes, changed drafts,
search ordering, hidden/invalid targets, one publication, history restoration and
both kinds of no-op. All 1049 session tests, session/app TypeScript checks and
repository checks pass. Production Find/Replace dialog integration and the
broader runtime/consumer migration remain unfinished.

Find/Replace presentation now consumes replacement-owned dialog command/result
contracts through the app UI facade. It awaits dispatch, prevents duplicate
requests, invalidates feedback when criteria change or the panel closes, and
does not reclaim focus after the user leaves the panel. Find-all has a structured
failure result, including calculation limits; unknown write rejections have a
localized fallback. The production wrapper normalizes its existing session
binding, while the shared presentation is tested with the replacement session.

The replacement session owns `replaceAndFindNext`: write, edit completion and
next-result selection publish together, guarded by the captured navigation/edit
intent. The dialog no longer dispatches a later navigation after awaiting the
write. This prevents observer or user navigation from being overwritten. The
follow-up uses the replaced match's sheet and retains a coherent committed
selection when follow-up search exceeds limits or its range is unavailable.

All 1053 session tests, five focused UI tests, session/app TypeScript checks and
repository checks pass. The existing Bun.WebView Find/Replace scenario passes
against the production wrapper. Tests cover replacement-backed dialog use, late
results, duplicate submits, focus changes, cross-sheet continuation, observer
navigation and one-publication replacement/advance. The production app still
uses the legacy workbook/session binding; full runtime/persistence cutover and
legacy retirement remain required.

The name box presentation now accepts asynchronous replacement-session command
results. It captures submissions before blur can change the selection, shares
identical pending submissions, and ignores stale results after a newer draft or
Escape. Successful Enter avoids a second blur submission; rejected blur restores
the latest displayed selection. Deferred selection captures the input node rather
than retaining a React event.

Three replacement-backed/focused UI tests, the app TypeScript build, repository
checks and the existing Bun.WebView navigation/named-range scenario pass. The
production hook retains its legacy session binding; this prepares the shared
name box consumer without claiming the runtime cutover is complete.

The interaction package now has a controller bound directly to `WorkbookSession`
for normalized selection, edit, focus and history intents. Selecting during an
edit uses the session's atomic edit-and-select command; a later selection during
commit supersedes the earlier destination. Rejections retain the draft and
selection. Focus updates respect newer reentrant intents, observer errors are
isolated, and disposal detaches subscriptions without disposing the shared
session. Command outcomes remain available to the host.

All 42 interaction tests and the interaction TypeScript check pass, including
six replacement-controller tests for atomic publication/history, pending pointer
navigation, edit rejection, observer isolation, disposal and reentrant focus.
This controller still needs keyboard/pointer normalization and production host
integration; it does not establish full interaction parity or runtime cutover.

The replacement session now owns directional selection navigation. It skips
hidden/filtered axes and collapsed outline spans, crosses merged regions, expands
ranges to complete merges, and retains an unexpanded focus for Shift shrinking.
Navigation leaves workbook/history unchanged and does not move an active edit.
Reentrant selection invalidates the saved focus.

The replacement interaction controller normalizes arrow keys, Shift arrows,
edit initiation, clear-content and undo/redo. It synchronously distinguishes
handled keys from host-owned keys while returning asynchronous command outcomes.
Modified navigation, Tab traversal, editor keyboard semantics and the remaining
pointer/keyboard behaviors still require migration before production cutover.

All 1057 session tests, 43 interaction tests, session/interaction/app TypeScript
checks and repository checks pass. New coverage exercises reverse Shift ranges,
merge expansion/shrinking, hidden axes, collapsed tails, reentrant navigation,
keyboard dispatch and edit/history coordination.

Editor Enter/Tab completion now uses session-owned `commitEditAndNavigate`.
The destination is captured from the edited cell using merged/visible navigation
and publishes with the accepted write. Duplicate pending submissions are ignored;
newer selection/draft intent wins, and rejection retains the old edit. Missing or
invalidated source sheets follow ordinary edit rejection without throwing during
destination construction.

The replacement controller distinguishes cell-editor Enter/Shift-Enter and
Tab/Shift-Tab from formula-bar Enter, which commits without moving. Escape
cancels; other editor keys remain host-owned for now. All 1060 session tests and
45 interaction tests pass, including merged/hidden destinations, duplicate
submission, exact undo selection, stale rejection, newer drafts, surface-specific
routing and cancellation. Session/interaction TypeScript and repository checks
pass. Formula-reference keys, soft-line-break insertion, grid Tab traversal and
remaining input/production integration are still unfinished.

Grid and cell-editor Tab now share table-aware session navigation. Within a single
table body cell, Tab/Shift-Tab traverse visible columns and wrap through visible
body rows. Forward traversal at the tail inserts a worksheet row and grows the
table, preserving totals and shifting neighboring cells, tables and references.
Outside that context, Tab uses horizontal merged/visible navigation. Grid growth
and its destination publish together with an input-revision guard; editor Tab
batches the write, row insertion and table growth into one reversible commit.
Rejection retains the draft and publishes no partial document change.

The adjacent-table regression exposed a runtime structural validator that treated
column identities as workbook-wide. Column identities are table-scoped, as the
public table creation API already produces them. Structural preparation now
validates uniqueness within each table while retaining global collision avoidance
for newly reserved identities. A public-API regression covers row and column
insertion across two tables with overlapping column IDs.

All 1907 runtime tests, 1068 session tests and 46 interaction tests pass, together
with runtime/session/interaction TypeScript and repository checks. Coverage
includes totals, neighboring tables, shifted references, exact undo/redo,
protected-growth rollback, duplicate queued growth, newer navigation, and grid/
editor routing. Remaining keyboard/formula-reference/pointer behavior and the
production runtime/persistence cutover remain unfinished.

Replacement edit snapshots now include UTF-16 selection offsets. The host can
report text and caret together or report a caret-only change; session insertion
replaces that span and publishes the resulting text/caret together. Offsets are
validated, clipped and normalized. Caret-only reports during a pending commit
are ignored, while newly inserted text becomes a newer draft protected from the
older completion. Rejected commits retain the draft's offsets.

Modified Enter now inserts a soft line break through this session command for
both cell and formula-bar editors. All 1072 session tests, 47 interaction tests,
session/interaction TypeScript checks and repository checks pass. New coverage
includes UTF-16 spans, reversed/out-of-range offsets, invalid report atomicity,
duplicate reports, commit races, rejection and both editor surfaces. Formula-
assist/reference input and production host migration remain unfinished.

Formula assist now queries an immutable workbook snapshot with its owned function
registry, dialect, names, sheets and tables. It reuses the existing formula-
language autocomplete and signature algorithms and returns frozen data. Invalid
coordinates/cursors reject; read-budget exhaustion is isolated from subsequent
queries. Older snapshots retain their original name and language context.

The session derives an assist read model only for an editable collapsed caret on
a valid visible sheet. It reports calculation limits without changing the draft.
Applying a completion key re-queries current suggestions and updates text/caret in
one publication, avoiding use of saved replacement offsets from an old menu.
Formula-assist keyboard state, signature-option submission, reference picking and
production binding are still unfinished.

All 1909 runtime tests, 1075 session tests, runtime/session/app TypeScript checks
and repository checks pass. Tests cover function-pack resolution, French names,
version isolation, signatures, completion application, stale suggestions,
selected/pending drafts and calculation limits. A concurrent full-suite run hit
an existing 5-second large-fill test timeout; the full session suite passed when
rerun without the runtime suite competing for CPU.

Formula-assist choice and dismissal state now belongs to the replacement edit
snapshot. Session handles arrows, Enter/Tab application and autocomplete Escape
dismissal; the interaction controller consults that path before ordinary editor
commit/cancellation. Signature options are validated against the current active
parameter, and application replaces only its current argument span. Text/caret
changes reset menu state, while accepted completions dismiss autocomplete unless
the suggestion explicitly requests continued completion.

All 1077 session tests and 48 interaction tests pass, along with repository
checks. New coverage includes completion cycling, dismissal/reopening, signature
option replacement and editor-key precedence. Formula reference picking and
production consumer/runtime migration remain unfinished.

The replacement snapshot now exposes localized cell-editor input using the
version's locale, decimal separator, function language and registry. Session
`beginEdit()` consumes that query, while explicitly supplied draft text is kept
verbatim. Canonical formula storage remains unchanged. Shared formula-language
rules also preserve quoted text and localize percentage and boolean literals.

All 1911 runtime tests and 1078 session tests pass. New coverage checks captured
English/French versions, canonical formula preservation, localized literals and
quoted text, and reopening/committing a localized formula with no new history
entry. Production editor binding and reference picking remain unfinished.

Replacement edit snapshots now track an owned formula-reference span, anchor,
current cell and target sheet. Explicit picking inserts or replaces that span;
extending changes its range without appending another reference. It reuses
formula-language naming and structured-reference rules, resolves merged targets,
and quotes cross-sheet names. Text/caret edits finish the tracked reference;
formula assist remains suppressed while reference picking is active.

The interaction controller forwards explicit reference picks and keeps newer
reentrant focus intent. Invalid targets and pending commits decline picking
without changing the draft. Tests cover range replacement, cross-sheet quoting,
named and structured references, merged targets, invalid picks, text/caret reset,
newer drafts during commit and focus reentrancy. Keyboard reference movement,
Pivot-specific labels and production pointer integration remain unfinished.

All 1083 session tests, 49 interaction tests, session/interaction/app TypeScript
checks and repository checks pass for this reference-picking milestone.

Session now owns formula-reference insertion-point eligibility and directional
movement. Eligibility requires a collapsed caret at an operator/argument
separator, or an active reference span; unfinished quoted strings, quoted sheet
names and structured-reference tokens do not capture text-editing arrows. It
uses the workbook dialect and preserves the picked sheet while moving/extending
references through merged/visible navigation.

The interaction controller gives formula-assist choices precedence, then routes
eligible arrows and single-cell grid selection into reference picking. Other
arrows remain with the text editor. All 1086 session tests and 50 interaction
tests pass, including hidden-row movement, range shrinking, French separators,
cross-sheet continuation, literal/token guards and grid-pick routing. Pivot
reference labels, remaining pointer mechanics and production cutover are still
unfinished.

Pivot-reference migration identified a missing prerequisite: replacement formula
evaluation does not yet implement `resolvePivotData`. The semantic query and
lookup index have now moved from the legacy workbook package into the independent
Pivot package. Legacy exports delegate to the shared implementation, whose query
input names only the retained semantic result, fields and optional lookup index.
No workbook engine or worksheet layout is required.

The extracted lookup now clones its captured result cells, in addition to cloning
query outputs. This closes an ownership gap where caller mutation could alter an
already-created lookup. All 121 Pivot tests and 1128 legacy workbook tests pass,
including shared-package tests for detail/grand-total queries, error results and
source/output mutation isolation. Pivot/workbook TypeScript and repository checks
pass. Replacement evaluator integration and Pivot reference labels remain open.

Replacement formula evaluation now resolves GETPIVOTDATA through invocation-local
semantic indexes over retained Pivot results and captured fields. Anchor reads
participate in formula/Pivot dependency planning. Refresh, movement and deletion
explicitly invalidate semantic-query readers, including hidden detail changes
that leave the projected layout unchanged. Manual-refresh reports retain their
previous query values until refreshed; downstream formulas update with the
accepted refresh and restore exactly through history.

The cycle regression exposed an unbounded settling-pass loop: a nonconverging
source could run until the large aggregate work budget expired. Pivot settling
now also respects the command's dynamic-depth limit and returns dependency-cycle
diagnostics where applicable, otherwise a non-settling rejection. No intermediate
source write, report or formula result publishes.

All 1916 runtime tests and 1086 session tests pass, with runtime/app TypeScript
checks and repository checks. Five new runtime tests cover semantic queries,
manual/automatic refresh, movement/deletion, hidden-detail invalidation, exact
restoration, cyclic source rejection and lookup budget limits. Pivot formula
reference labels and the wider production runtime cutover remain unfinished.

### Pivot reference picking in the replacement editor

Workbook snapshots now expose `pivotFormulaReference`, which derives a localized
GETPIVOTDATA expression from a clicked retained report value. It uses absolute,
properly quoted anchors and checks the semantic query before selecting this
representation. Headers, labels, unavailable function packs and queries that
cannot resolve fall back to normal cell references. The query respects snapshot
ownership and calculation budgets.

The replacement session now uses this query when picking a single cell. Extending
the selection switches to a normal range reference; shrinking back restores the
semantic expression. Runtime coverage checks detail/totals, fallback, snapshot
stability after deletion, and a French cross-sheet expression evaluated back to
the report value. Session coverage checks semantic picking and range transitions.
The production app still uses the legacy runtime; host migration remains open.

Validation: 1918 runtime tests and 1087 session tests pass, along with runtime,
session and app builds and repository checks. The initial concurrent session run
hit the existing 5-second large-fill timeout; the full isolated rerun passed
without timeout changes.

### Formula reference pointer lifecycle

The replacement interaction controller now owns beginning, extending and ending
a formula-reference drag. Hosts supply normalized cell coordinates and a pointer
ID; browser pointer capture remains host-owned. Other pointer IDs and worksheet
changes cannot extend the active drag. Release retains the picked formula span
for subsequent editor operations without committing the draft or moving the
worksheet selection.

Typing, cancellation and newer interaction intents invalidate pointer tracking.
A synchronous observer that replaces the edit/reference or ends the pointer
cannot have its newer state overwritten when the original move completes.
Focused interaction regressions cover these transitions. Production DOM pointer
wiring and the remaining session/renderer/app migration are still open.

Validation: all 54 interaction tests pass; interaction and app builds and
repository boundary checks pass.

### Replacement session to renderer window geometry

The renderer now exposes `createWorkbookGridWindowInput` over a captured
`WorkbookSessionSnapshot`. It derives dimensions, effective hidden/filtered/
outline rows and columns, zoomed layout and frozen-pane geometry from that same
version. Its output feeds the existing render transaction/window contract.
Layout calculation was extracted from the legacy session adapter into a shared
renderer helper so both paths use the same geometry algorithm.

Two replacement-session integration tests cover geometry, freeze panes, zoom,
filter visibility, collapsed outlines, active-sheet switching and old snapshots
after undo. All 414 renderer tests pass, with renderer/app builds and repository
checks. The production app's cell-read providers, frame binding and broader
runtime replacement remain unfinished; this entry point does not switch the app.

### Replacement session cell read model

`getWorkbookCellReadModel` now derives a cell's semantic read model from a
captured replacement session: merge bounds/anchor, selected/active/editing flags,
effective conditional formatting, localized display text, alignment and text
color. The cell retains plain immutable values, including stored errors. Existing
format algorithms receive only a temporary domain-value input; no error class or
mutable formatter object escapes in the read model. Hidden table headers retain
their content while their display is suppressed.

Four tests cover localized calculated values and conditional formats across
snapshot changes, merge coverage and selection, errors and format-only blanks,
spill results and hidden table headers. All 1091 session tests pass. Canvas cell
sources, checkbox/Pivot presentation metadata, batched read caching and production
frame wiring still need migration before this can replace the legacy grid read
provider.

### Batched replacement cell reads

`getWorkbookCellReadModels` expands a requested region to intersecting merges,
then reads its cells and effective formats through bounded workbook batch APIs.
Formatting shares an evaluation context across the region. Only merge anchors
are returned, in row-major order, with the same semantics as single-cell reads.

The session retains at most 128 batches and 50,000 read models per captured
snapshot in a weakly keyed cache. New selection/editing snapshots cannot reuse
stale session flags; cache eviction recomputes equivalent results. Tests cover
merge expansion, parity with individual reads, old/new session isolation,
eviction and oversized expanded regions. All 1094 session tests pass. Canvas
source and production frame migration remain open.

### Replacement session to canvas cell models

The renderer now provides `createWorkbookCanvasCellSource` and
`buildWorkbookCanvasCells`. They consume replacement session read models directly,
including plain stored error values, and use the shared canvas model and overflow
clipping algorithms. Paint helpers now depend on the cell fields they actually
paint rather than the legacy workbook's cell type. Existing legacy callers retain
their typed read-model contracts.

The new source captures display options, suppresses editing/hidden text, retains
bounded neighbor reads and uses session batch reads for regions. The window
builder derives table painting from the captured workbook inside renderer.
Three tests cover resulting canvas text/style/merge geometry, overflow blocking,
old snapshots, editing visibility, captured options and table header painting.
All 417 renderer tests, renderer/app builds and repository checks pass. Checkbox
and Pivot presentation metadata and production frame/DOM wiring remain open.

### Pivot cell presentation in replacement canvas output

Workbook snapshots now expose sparse `pivotCellStyles` metadata for a region.
It combines retained layout cell roles and row/column positions with the authored
report style, under a bounded read budget. Session single-cell and batch reads
carry this metadata; batches query it once for the region. Existing canvas Pivot
palette/role rendering and overflow-background checks now consume these reads.

Tests verify immutable sparse metadata, invalid range handling, old snapshots
after deletion and actual medium-green Pivot header/value canvas output. All
1919 runtime and 418 renderer tests pass. Runtime, session, renderer and app
builds and repository checks pass. Checkbox presentation and production frame/
DOM runtime migration remain unfinished.

### Replacement checkbox semantics

`getWorkbookCheckboxReadModel` resolves the latest covering boolean validation
rule, merge anchor and literal cell state. It exposes an owned
`session.toggleCheckbox` descriptor tied to the rule identity. Toggle commands
resolve state when they reach the serialized session queue, preserving repeated
toggles, normal protection enforcement and exact undo. Removed/replaced rules
and formula-valued targets reject without writing.

The French toggle regression exposed validation against English-only text after
localized input had already been parsed. Boolean validation now also accepts
parsed boolean literals while excluding formula results and quoted text. The
runtime's 1920 tests pass. Checkbox read models are not yet attached to replacement
canvas cells or DOM overlays; production migration remains unfinished.

All 1098 session tests pass, including four checkbox regressions. Runtime,
session and app builds and repository checks pass.

### Checkbox presentation through replacement cell reads

Checkbox derivation now reuses captured rules and cell values in both single and
batch session reads. The canvas contracts accept replacement checkbox command
descriptors without converting them to legacy commands. Valid checkbox states
paint glyphs while suppressing boolean text; invalid formula values retain their
text. Editing cells and hidden table headers suppress checkbox glyphs.

The integration check also exposed text overflow through a blank checkbox. Both
canvas sources now report rendered checkboxes as overflow blockers to the shared
clipping algorithm. Tests cover merged checkbox read parity, checked/unchecked/
blank/invalid canvas states, executing the emitted toggle descriptor, old snapshot
stability, editing suppression and overflow blocking. All 1099 session and 420
renderer tests pass. Production checkbox DOM overlays and full app runtime/frame
migration are still unfinished.

### Replacement checkbox overlays and DOM dispatch

`createWorkbookCheckboxOverlays` derives pane wrappers and local button rectangles
from captured session reads and a render transaction. Merged bounds center the
control consistently with canvas painting. Frozen and split panes retain separate
placement/identity, offscreen buttons are excluded, and wrappers provide clipping
without React calculating spreadsheet geometry. `createWorkbookGridWindow` also
exposes window/transaction creation directly from a snapshot and viewport.

The existing `CheckboxOverlay` component now accepts replacement models with an
explicit command dispatcher. It renders the supplied clipping/placement and
routes the descriptor to that dispatcher. Legacy callers retain their existing
path. Two renderer tests cover frozen merged controls, scroll exclusion and
split-pane copies; a DOM test clicks a real replacement-session checkbox and
verifies both split controls update without invoking legacy interaction or
propagating pointer/click events. All 422 renderer tests and the focused DOM test
pass, along with renderer/app builds and repository checks. Production runtime
and frame binding still use the legacy session and remain to be migrated.

### Replacement grid frame assembly

`createWorkbookGridFrame` captures one session snapshot and copies viewport facts
before deriving the shared grid frame: cell panes, header selection, borders,
selection outlines, table controls/regions, scrollbars and checkbox overlays.
It feeds the existing renderer frame model instead of assembling paint models in
React. A session spill-selection read model resolves child cells back to their
anchor extent for selection outlines.

Layout is cached by workbook snapshot, active sheet and zoom, with one retained
layout per weakly keyed workbook version. Sealed boundary arrays can be reused
across selection/draft changes without allowing callers to poison the cache.
Geometry or zoom changes rebuild it. Tests cover consistent frozen-pane cells and
checkboxes, editing suppression, old snapshots, copied viewport facts and layout
reuse/invalidation, plus selected-spill snapshot semantics.

The frame's replacement clipboard and formula-reference read models are still
pending; those overlay inputs remain empty. Editor/sheet-object overlays, other
controls and production host migration also remain open. This frame entry point
is not yet a full production replacement.

### Compact formula-reference extraction prerequisite

Formula-language reference extraction now accepts `compactRanges` so a range can
be represented by its normalized opposite corners. Complete and incomplete
formulas can highlight a full worksheet without allocating one coordinate per
cell. Existing callers retain enumerated ranges by default; defined-name and
structured-reference resolvers still own their returned coordinates.

Extraction also accepts an explicit function registry and passes it to parsing,
so lambda binding semantics follow the supplied workbook vocabulary. Regression
tests cover worksheet-sized ranges, reversed qualified ranges, singleton ranges,
legacy enumeration, and registries with and without lambda support. This is a
prerequisite only: the replacement session reference read model and its grid
frame integration remain outstanding.

Defined-name and structured-reference extraction callbacks can now return
multiple areas. Each nonempty area remains a separate reference with its own
sheet and coordinates; areas from one source occurrence share a span and color.
This avoids collapsing disjoint regions or cross-sheet targets into an invalid
bounding rectangle. Returned coordinates are copied. Tests exercise both AST
and incomplete-formula fallback paths, empty areas, shared colors and caller
ownership. Future editor text consumers must render each distinct source span
once; the replacement runtime/session highlight query remains to be connected.

### Captured workbook formula-reference query

`WorkbookSnapshot.formulaReferences` now resolves compact logical references
using the captured registry, settings, names and tables. Static named references
retain separate areas and worksheet qualification; structured references use
the established bounds resolver. Results are deeply owned and immutable, and no
referenced cell values are read. Input, resolver work and output coordinates
share a query budget. Limit exhaustion is rethrown after tolerant extraction so
its parser fallback cannot silently convert exhaustion into empty highlights.

Runtime tests cover old-snapshot stability, qualified local names, cross-sheet
named unions, full-sheet complete/incomplete drafts, immutable coordinates and
limit recovery. The session status read model and renderer frame binding remain
pending; production still uses the legacy highlight path.

### Replacement session/frame formula highlights

`getWorkbookFormulaReferencesReadModel` exposes available, inactive and
calculation-limit states from the captured editing draft. Selected text remains
highlightable; committing or unavailable editing worksheets are inactive.
Budget failures preserve the draft and later queries can recover normally.

`createWorkbookGridFrame` now feeds those references to the shared renderer
overlay derivation with the captured editing worksheet name. Renderer-owned
geometry filters references to the active worksheet. Tests cover draft changes,
retained snapshots, plain text, selected editor text, commit suppression and
budget recovery. All 1,102 session tests and 425 renderer tests pass, along with
session/renderer/app builds and repository checks.

The replacement frame no longer leaves edit-formula references empty. External
chart/conditional-format highlights, clipboard state, editor/object overlays and
production host migration remain outstanding.

The replacement formula-highlight frame is also exercised through the actual
canvas painter with two independently scrolled split panes. The painter already
fans shared sheet-coordinate commands out to each compatible pane; no new
placement implementation was needed. The regression verifies both painted
copies, the exact 20-pixel difference from pane scrolling and separate clip
rectangles. All 426 renderer tests and the renderer build pass.

### Replacement editor read model and overlay

`getWorkbookEditorReadModel` combines the captured draft, cell formatting,
formula-assist state and exact reference text segments without geometry. It
preserves leading whitespace and formula prefixes, and renders a multi-area
name's source text once. Highlight-limit failures retain plain draft text.

The replacement frame now includes an editor overlay derived by the established
renderer editor-placement helper. That helper accepts plain canvas presentation
data instead of requiring the legacy cell read type. Merged dimensions, text
alignment/color and formula help flow through to the overlay. Tests cover owned
segments, retained snapshots, plain/budget-limited drafts and merged editor
geometry. All 1,104 session tests and 427 renderer tests pass, with the relevant
builds and repository checks.

The app's `CellEditor` still obtains event/session wiring through its legacy
store hook. This overlay is ready for replacement host wiring, but that host
migration, clipboard semantics and object/external-reference overlays remain
unfinished.

The replacement cell editor now renders the existing completion and signature
widgets from its renderer model. Pointer hover updates validated session indices;
completion and signature selection dispatch semantic interaction intents and keep
text/caret together without committing the draft. Menus hide when the editor loses
DOM focus or is composing IME input. Display language remains an app prop. Session
coverage checks invalid/stale hover indices and keyboard acceptance after hover;
DOM coverage exercises completion and signature clicks, caret/focus retention,
composition hiding and blur hiding. Production root migration remains pending.

Real Bun.WebView coverage now exercises completion clicks and a scrolled signature
option, verifying menu positioning, draft text, caret, retained textarea focus and
unchanged history. Visual inspection exposed the Google Fonts CSS import delaying
local utility styles. Optional font loading now uses an independent nonblocking
stylesheet link in the app entry and replacement fixture; local layout styles no
longer wait on that external request. Both menu screenshots were inspected with
styles applied. These remain replacement-fixture checks, not production migration.

The replacement now has a `WorkbookGrid` DOM host joining its captured frame,
canvas and editor. Body pointer coordinates pass through renderer hit testing;
cell/shift selection, merged-region expansion, formula reference picking and
commit-before-selection are session operations. Interaction coordinates keyboard
targets and edit completion. The host handles focus, DOM keyboard events and plain
text clipboard events, and invalidates text painting when document fonts load.
The replacement browser fixture now mounts this host and exercises cell selection,
text entry, Enter commit and arrow navigation alongside the editor/menu checks.
Session tests verify merged selection and validation before committing; DOM tests
verify rejected edits retain their draft, selection and focus. This is not yet the
production grid: drag selection, scrolling controls, header interactions, remaining
overlays and rich clipboard integration are still required before switching roots.

Body dragging now uses interaction-owned pointer identities and captured session
state. It extends/shrinks merged-aware selection, routes formula reference drags,
and buffers the latest movement while a prior cell edit is committing. A normal
release retains that final destination; cancellation, newer commands, external
selection changes, rejected edits and host teardown invalidate it. The DOM host
wires pointer capture/release and movement/cancellation, while redundant focus
reports no longer cancel a newly started drag. Focused interaction and DOM tests
cover these lifecycles. Bun.WebView also exercises released-before-commit ranges
and formula picking through synthetic pointer events in the integrated fixture;
those tests do not establish native pointer-capture coverage. Edge autoscroll and
remaining header/scrollbar/overlay interactions are still pending.

The replacement grid now uses a renderer-owned viewport store for wheel scrolling,
scrollbar thumb dragging and track paging. It reuses the generic wheel/scrollbar
math, clamps against the captured frame, preserves local offsets across host size
changes, and cancels scrollbar drags when layout changes. Scrollbar tracks and the
corner no longer hit underlying cells. The app forwards normalized wheel input
through a non-passive DOM listener, leaves Ctrl-wheel available to the browser,
and renders the canvas/editor from the current viewport snapshot. The sheet host
clips editor overflow at its outer boundary. Renderer tests cover wheel units,
limits, resize, pointer identity, track paging and observer isolation; DOM/browser
checks confirm scrolled cell hits and editor movement without losing focus or
creating history. The scrolled-editor screenshot was inspected. Automatic cell
reveal, per-sheet scroll memory, pane-specific editor clipping and edge autoscroll
still need integration before production parity.

Session snapshots now publish an immutable `selectionFocus` together with selection
changes. Shift navigation updates this moving endpoint before notification, while
the active cell remains the anchor; old snapshots retain their previous focus.
Renderer frames derive its merged-cell rectangle. The viewport reveals changed
focus or a newly started editor, accounting for frozen areas, sheet chrome and
scrollbar space. Rebuilding a frame after manual wheel movement does not snap back
to the selection. Focused session/renderer tests cover publication consistency,
shift endpoints, frozen targets and manual scroll; DOM/browser checks verify that
keyboard destinations and new edits appear inside the visible body. Per-sheet
scroll restoration, pane-specific editor clipping and edge autoscroll remain open.

The renderer viewport now retains independent scroll offsets for existing sheets.
A sheet switch saves the outgoing offsets, restores the destination offsets (or
starts at zero), clamps to current limits, and cancels scrollbar dragging. It does
not immediately reveal the unchanged selected cell and overwrite the restored
viewport. Frames carry the live sheet IDs so deleted-sheet entries are discarded.
Renderer tests cover independent restoration, stale drag rejection and resizing;
DOM tests switch sheets and verify subsequent cell hits use each restored offset.
This remains in-memory renderer state, independent of workbook persistence.

The replacement editor now carries pane clip bounds from the renderer transaction.
Measured editor growth derives its CSS clip path and visibility from those bounds;
React applies the result mechanically. Body editors cannot paint or intercept
pointer input over frozen rows/columns, and fully clipped drafts remain mounted
and focused while formula menus hide. Renderer and DOM tests cover partial/full
clipping. Bun.WebView verifies hit testing on both sides of the frozen boundary;
the partial-clip screenshot was inspected. Remaining interaction and production
migration gates are unchanged.

The replacement grid now mounts checkbox controls over its canvas using a pure
app component and renderer pane placements. Click and native button keyboard
activation dispatch the session toggle descriptor, and undo restores the value.
Session cell read models expose `canToggle`; controls disable while a cell draft
is active, avoiding a user toggle that would invalidate that draft. The new host
does not invoke legacy checkbox interaction hooks. Browser verification caught a
canvas stacking interception; the checkbox control layer now sits above it, and
an explicit center-point hit test plus real clicks verify the fix. Session, DOM
and integrated browser coverage exercise availability, toggling and undo.

Replacement header selection now supports rows, columns, Shift extension and the
corner select-all target. Session validates header indices, expands intersecting
merges and commits an existing draft before publishing a header destination.
Selection focus carries an optional axis so row-header reveal preserves horizontal
scroll, column-header reveal preserves vertical scroll, and select-all preserves
the viewport. Renderer maps frozen/scrolled header coordinates to semantic targets;
React dispatches them mechanically. Session, renderer, interaction, DOM and browser
checks cover these paths. Header drag selection, boundary resizing and whole-axis
formula-reference picking remain pending.

Replacement header drags now extend whole rows or columns through header and body
hits, preserving their original axis. The shared interaction lifecycle handles
pointer identity, cancellation, external selection changes and buffered movement
across draft acceptance. Release between commit publication and buffered replay
now retains the final destination for both header and body drags. App hosts capture
the pointer and report renderer hits; session continues to own selection semantics.
Interaction, DOM and browser regressions cover dragging and release. Boundary
resizing, edge autoscroll and whole-axis formula-reference picking remain pending.

Replacement header boundaries now support row/column resize dragging. Renderer
captures pane and zoom geometry, publishes an immutable guide preview, clamps to
the workbook dimension minimums, and emits one dimension command on release.
Pointer mismatch, cancellation, Escape, scrolling, layout changes and an active
draft prevent stale resize completion. React handles capture/focus and mechanically
renders the guide; session dispatch supplies normal command validation and undo.
Tests cover no-write previews, fractional widths, frozen headers, zoom conversion,
clamping, cancellation, observer isolation, undo and browser editor alignment after
resize. Resizing remains disabled during a draft. Hover resize affordances,
automatic sizing, edge autoscroll and whole-axis formula picking remain pending.

Header hover now exposes resize cursors through the same renderer hit resolver
used to begin a resize. Frozen panes, zoom, scrollbar exclusion and active-draft
availability therefore agree between cursor and drag behavior. The app retains
only the pointer position and clears it on leave; frame changes rederive the
cursor. Unit, DOM and browser checks cover these affordances without mutations.

Replacement selection drags now autoscroll beyond the visible grid. Renderer owns
bounded elapsed-time scrolling, worksheet limits, frozen-pane hit resolution and
the resulting cell destination. Interaction exposes the live drag sheet and axis;
row/column drags preserve the other scroll axis, and formula reference drags use
the same geometry. The app supplies animation ticks, buffers pointer positions,
and cancels scheduled ticks on release, cancellation or teardown. Unit tests cover
axis constraints, frozen cells, invalid input and limits; controlled DOM ticks
cover cancellation/unmount; browser checks exercise continuous selection and
formula extension, release stability, focus and unchanged workbook history.

Formula header picking now inserts ranges spanning the picked worksheet rows or
columns, using explicit cell endpoints such as B1:D100. Session
tracks the reference axis in the draft, quotes cross-sheet names, preserves the
anchor while extending on that axis, and resets it when switching to cell picking
or another axis. Header gestures retain formula-reference pointer ownership and
editor focus; body movement and edge autoscroll preserve the picked axis. Keyboard
extension also retains the axis. Session, interaction, DOM and browser tests cover
these paths, and a committed cross-sheet column-range SUM verifies calculation.
The formula parser does not support whole-axis shorthand such as B:B or 2:4;
header-generated ranges therefore cover the worksheet dimensions at pick time.
The corner select-all target is still a worksheet selection rather than a formula
reference pick.

The replacement grid now mounts a totals-function picker for the active table
totals cell. Session supplies immutable choices with stable table/column command
identities, selected/custom-formula state and protection availability. Renderer
places the picker beside the value, including at frozen-column boundaries, and
clips it away from scrollbars. React renders a localized native select and submits
the selected descriptor through session. Tests cover calculated totals, exact undo,
captured reads, protected sheets, editing visibility, pane geometry, DOM changes
and browser hit testing. Visual inspection confirmed the calculated total remains
visible beside its control. Table filter menus and table resize handles still need
replacement-host integration.

Replacement table filtering now has session-owned header read models and stable
column commands for applying/clearing criteria and value sorting. Command execution
resolves the current table/column identity after earlier queued edits, merges with
the current criteria, and delegates validation/history to runtime. Captured clear
commands affect only their column, and sorting follows a column moved by structural
insertion. Tests cover concurrent criteria, exact undo, removed targets, visibility,
protection, draft availability and immutable captured reads. Replacement filter
menu contents, renderer buttons and the browser menu are still pending.

Table filter value menus now have a replacement session read model. Sparse reads
group calculated and authored values by filter equality, retain spreadsheet display
formatting, include filtered-out rows, and count blanks without expanding empty
rows. Headers and totals are excluded. Value selections produce stable-column
commands; all selected values clear the criterion, empty selection excludes all
rows, and unknown selection keys cannot accidentally clear a filter. Tests cover
numbers, formulas, errors, booleans, case-insensitive text, exact blank counts in a
100,000-row sparse table, captured reads and explicit query-limit results. Renderer
buttons, browser menu integration, condition controls and color choices remain
pending.

The replacement grid now renders table filter buttons with renderer-owned pane
clipping and scrollbar clearance. Opening a button queries the session value menu;
React owns search text, checkbox drafts, positioning and focus. Users can apply
value selections, clear a column filter and sort either direction. Workbook changes
invalidate an open menu, query limits disable value application, and editing or
protection disables the header controls. DOM checks cover filtering, clearing,
sorting with undo, Escape focus restoration and external-change dismissal.
Renderer checks cover frozen panes and offscreen headers; browser checks exercise
the visible menu, filtering, clearing and keyboard dismissal. Condition controls,
color choices, range filter menus and table resize handles remain pending.

Replacement table menus now include condition filters for text, numeric, boolean
and date columns, with optional AND/OR conditions. Session derives operators and
initial drafts, parses operands using captured workbook locale/date/separator
settings, and returns stable-column commands. Incomplete or unsupported drafts
cannot apply or clear a criterion. React owns the transient form and localized
labels; reopening a condition filter restores its fields and focuses its operator.
Tests cover compound visibility, undo, invalid drafts, blanks, localized decimals
and dates, and saved-condition round trips. DOM and browser checks cover applying,
reopening and clearing through the menu; visual inspection confirms the controls
fit. Color choices, range filter menus and table resize handles remain pending.

Replacement table menus now support cell/text color filtering and sorting. A
separate session query enumerates effective formats, including table banding,
conditional formatting and formatted blanks, and excludes headers/totals. It
retains an absent active color and offers explicit no-color choices. The bounded
query runs only when Color is opened; exhausting its budget does not invalidate
the sparse value menu. Session emits stable-column color-sort descriptors, and
React renders swatches, radio choices and sort controls. Tests cover effective
color membership, saved reads, absent colors, no-color filters, undo, queued column
insertion and independent query limits. DOM and browser checks verify applying,
reopening, clearing and sorting; visual inspection confirms the menu fits.
Range filter menus and table resize handles still need replacement integration.

Range-filter header semantics and session commands now cover per-column criteria,
clearing and sorting. Unlike table columns, range columns have no durable identity;
commands capture the workbook revision and reject stale coordinates at queued
execution, requiring the menu to be reopened. Sorting excludes the totals row and
lets the runtime record the primary sort key on the matching filter region.
Session tests cover retained criteria, exact undo, totals preservation, queued
column insertion, input ownership and editing availability. The range headers
and shared value/condition/color menu still need renderer and app integration.

Range filters now render through the shared filter overlay and menu. A session
filter-source abstraction resolves table or range targets and supplies body bounds;
value enumeration, condition parsing and effective-color enumeration use that
common source. Range color sorting emits revision-guarded range commands. Renderer
placement covers both sources in frozen/scrolled panes, and React passes target
descriptors without deriving filter semantics. Range labels use evaluated header
values. Tests cover range values/conditions excluding totals, pane placement,
color apply/reopen/clear/sort/undo, and a real-browser totals-preserving flow; the
captured range menu was visually inspected. Table resize handles and the broader
production-shell replacement remain pending.

The replacement session now exposes the active table's resize bounds and a
revision-guarded resize command. Both axes commit in one runtime batch and one
undo entry, contracting an axis before expanding the other. Newly included body
content is preserved; occupied totals destinations reject the whole operation.
Header-only tables remain supported. Session tests verify data preservation,
exact undo, rollback after a provisional column resize, stale queued commands,
invalid bounds and header-only shrink/restore. Renderer drag preview and DOM
pointer integration for this command remain pending.

The table-resize handle is now connected in the replacement grid. Renderer hit
 testing uses the same corner model as canvas painting, derives nearest-boundary
previews with semantic size limits, and emits the captured session command only
on a changed release. Previews render through the existing dashed canvas frame.
React handles pointer capture and forwards coordinates; Escape, pointer loss,
window blur and invalidating workbook/layout changes cancel. Protected tables do
not expose the resize handle. Renderer and DOM tests cover preview isolation,
release, undo, pointer identity, invalid coordinates, stale state and frozen-pane
geometry. A WebView flow verifies commit/cancel and its preview screenshot was
visually inspected. Edge autoscroll for table dragging and broader production
shell integration remain pending.

Table-resize dragging now autoscrolls at the grid edges. The host schedules clock
steps, renderer computes bounded scroll movement, and preview hit testing uses
the resulting scroll immediately, including release before the next React frame.
The active selection and workbook remain unchanged during the drag. Renderer
coverage verifies stationary-pointer progress and sheet-boundary clamping; the
browser flow holds the pointer beyond both edges, verifies a larger committed
range and one undo entry, and confirms the selection stays fixed. The scrolling
preview screenshot was visually inspected. Broader production-shell replacement
and its final integration audit remain pending.

The production-integration audit confirms that range copy/cut/paste/fill command
families are still absent from the replacement runtime. The current text-paste
path and rendered fill handle do not satisfy rich-transfer parity. Implementation
now starts with an exhaustive authored-cell transfer contract: copy/fill-copy
carry source formatting and annotations; series fill keeps destination
annotations while taking source formatting. Formula/series content must be
prepared explicitly by its participant, and calculated/spill/program data cannot
enter the record. The policy drives field selection and fails compilation if an
authored cell field is added without a decision. Tests cover copied notes,
threaded comments, hyperlinks, immutable ownership, series metadata and blank
replacement. All 1925 runtime tests and both runtime TypeScript builds pass.
Range-owner transfer, formula/reference translation, atomic command composition,
clipboard session state and fill pointer integration remain required before the
range-transfer completion gate can be satisfied.

Range-copy content preparation now translates relative A1 endpoints while retaining
absolute anchors and original qualifiers, including repeated qualified range
endpoints. It reuses the independent formula-language coordinate rewriter, leaves
strings and structured references untouched, and invalidates a whole reference
range when an endpoint leaves valid coordinates. Literal content and source
metadata remain owned data and are never reparsed as formulas. Coordinate checks
and conservative work reservation precede translation. Tests cover mixed anchors,
quoted qualifiers, repeated qualifiers, underflow/overflow, literal ownership and
work exhaustion; all 1929 runtime tests and both TypeScript builds pass. This is
the authored-content participant; historical formula bindings, range-owned
metadata and public atomic transfer commands still require composition.

The authored-cell range-copy participant now reads sparse source and destination
rectangles from immutable stores, clears destination records corresponding to
source blanks, and installs translated content through the exhaustive transfer
contract. Overlapping copies always read the original source. It validates both
sheet extents, charges traversal and materialization, and returns only actual net
cell changes; identical copies preserve the destination store identity. Tests
cover overlap, formula/annotation preservation, copied blanks, a million-row sparse
rectangle, no-op effects and budget failure after provisional destination clearing.
All 1933 runtime tests and both runtime builds pass; the final focused rollback
regression also passes. This participant is not a public copy command: protection,
generated ownership, formula bindings and range-owned metadata must be composed
before any copy result can be published.

Range-copy border preparation now transfers cell-owned contributions independently
on horizontal and vertical edges, retaining adjacent outside owners and source
precedence. Missing source contributions remove destination-owned sides. Reads
use original maps so overlapping copies cannot consume provisional writes, and
identical results retain destination identity. Sparse traversal and detached-map
materialization are budgeted. Cells and borders now share validated copy geometry.
Tests cover all four sides, neighboring owners, blanks, overlap, a million-row
sparse region and budget rejection; all 1937 runtime tests and both runtime builds
pass. Borders remain a private participant pending complete range-copy composition.

Range-transfer rule coverage now clips source intersections, translates their
union, and subtracts the destination overwrite area while retaining outside
coverage. It operates on rectangles, including reversed and overlapping input
ranges, without enumerating cells. Local-sheet coverage, bounds and work budgets
are validated. Seeded tests compare copied and retained coverage with independent
cell-membership checks, and a trillion-cell rectangle fits a small work budget.
All 1940 runtime tests and both builds pass; the final diversified seeded test also
passes in isolation. Rule identities, priority, formula anchors and historical
bindings remain separate participants; coverage alone does not enable copying
validation or conditional-format rules publicly.

Copied rule bindings now retain their historical coordinate basis and structural
edit chain, clip their coverage to the source selection, and append one displacement
per changed axis. Formula slot labels remain stable and empty slots stay explicit;
large coverage stays rectangular. Tests compare every copied instance against a
resolved source formula after row deletion, verifying that copying does not rebase
an already rewritten template or double-translate it. All 1942 runtime tests and
both builds pass. This participant handles coordinate transfer; cross-sheet host
rebinding and full validation/conditional-format rule assembly remain pending.

Historical rule programs now support an explicit cross-sheet host transition.
Replay retains the source reference context for earlier structural edits, then
switches unqualified references to the destination without renaming explicit
qualifiers. Subsequent source deletion invalidates explicit source references
without deleting the copied owner. The document codec validates transition chains
and affine displacement against the host active at each step, and sheet copying
remaps transition identities. Pivot-program decoding continues to reject this
cell-only transform. Tests cover historical source edits, later destination edits,
source deletion, JSON round trips and inconsistent transitions; all 1945 runtime
tests and both runtime builds pass. Full copied-rule assembly remains pending.

Validation-rule copying now assembles one caller-identified rule with clipped
coverage, preserved messages/list sources/checkbox presentation, and copied
formula bindings. Unbound formulas become explicit historical programs before
copying, retaining the original implicit numeric anchor; overlapping source
coverage is unioned before program construction. Cross-sheet copies switch hosts
after coordinate translation. Destination rules retain outside coverage and their
original formula basis, with historical bindings restricted accordingly. Tests
cover numeric formulas, list sources, checkbox rules, overwritten first rows,
repeated copies and restricted binding reads. The full 1948-test runtime suite,
both builds and boundary checks pass; the additional repeated-copy regression
passes in the four-test focused suite. Conditional-format assembly and public
range-copy composition remain pending.

Conditional-format copying now assembles range-owned rules with clipped coverage,
priority, stop behavior and styling intact. Formula-bearing conditions, including
visual thresholds, capture original anchors and copy historical bindings through
the shared rule-program constructor used by validation. Overlapping coverage
produces one logical copied population. Removing destination coverage retains its
original anchor and restricts existing bindings. Pivot-scoped rules remain with
the Pivot owner and do not transfer as ordinary range rules. Tests cover copied
formula programs, color-scale formula thresholds, outside coverage and Pivot
ownership; all 1952 runtime tests, both builds and boundary checks pass. Public
range-copy composition, protection/generated-owner guards and remaining transferred
owners still need integration.

Range-copy rule collection preparation now composes validation and conditional
formats using original source coverage, retained destination coverage, and one
provisional rule-ID cursor. The caller supplies the workbook-wide occupied rule
catalog; collision or exhaustion aborts preparation without exposing earlier
copied collections. Empty source coverage clears destination rules without
allocating IDs. Tests cover overlapping copies, late collision rollback, cursor
exhaustion and blank-source replacement. All 1955 runtime tests pass, with the
three focused tests rerun after correcting a fixture's literal operand tag; both
TypeScript builds and boundary checks pass. This remains a private participant:
public range-copy command composition and the remaining owner guards are pending.

Copy source preparation now captures sparse generated content. Isolated spill
children become literals; when the selected source includes their formula anchor,
children remain blank so the copied formula can regenerate its spill. Pivot
values and generated number formats become authored copy inputs, while blank
Pivot coverage masks underlying authored content and retains annotations/styles.
Tests exercise the source participant followed by cell copying, million-row
blank coverage with bounded work, and failure without source mutation. All 1957
runtime tests, both TypeScript builds and boundary checks pass. Public command
composition, destination guards, column-width transfer and session integration
remain pending.

Range-copy ownership guards now reject source/destination merge intersections
and every destination Pivot footprint, including unstored blank result cells.
Spill children require their full anchor footprint in the destination; replacing
an anchor alone remains allowed. Orphaned spill children reject preparation.
These checks read sparse owners and stored calculation cells, with bounded work
on large empty rectangles. Four focused regressions cover these cases; all 1961
runtime tests, both TypeScript builds and boundary checks pass. Protection,
column-width transfer, public command composition and session integration remain
pending.

The legacy clipboard audit confirms that column widths transfer only in the
dedicated width-paste mode, not ordinary rich paste. Its replacement participant
now copies sparse overrides, resets defaults, preserves outside widths, and reads
original source widths during overlap. Equivalent results retain destination
identity; invalid geometry, malformed widths and budget exhaustion reject without
mutation. Four regressions include a nearly million-column copy with two reads.
All 1965 runtime tests, both TypeScript builds and boundary checks pass. Public
copy/paste command composition, protection and session integration remain pending.

Cell input now uses a shared root preparation step for authored cell changes.
It preserves the existing table total/calculated-column overrides, header
normalization, structured-reference rewrites, grid/name growth and calculation
sequence. Rich content can use this step without passing through text parsing.
All 1965 existing runtime tests pass, along with a new focused regression for
literal formula-looking text, numeric content, recalculation and provisional-state
isolation. Both TypeScript builds and boundary checks pass. Public range-copy
composition and protection integration remain pending.

The public runtime now exposes `range.copy` with explicit source and target
worksheets and coordinates. Root composition captures the original source,
prepares cells, borders and rules, checks destination ownership/protection, then
uses the shared authored-change pipeline and outer candidate settlement. Validation
tracks copied coordinates even when a later batch command introduces a rule.
Public regressions cover overlapping formula/annotation copy, exact undo/redo,
rule identities, validation rollback, spill regeneration and original protection.
All 1970 runtime tests, both TypeScript builds and boundary checks pass. The
remaining integration audit includes border precedence against existing neighbors,
cross-sheet/table-header cases and broader generated-owner coverage. Session
clipboard, paste variants, cut and fill integration remain required.

The public border-copy audit found that preserving old source order allowed a
newer outside neighbor to override a pasted border. Copy preparation now reserves
fresh ordering for the copied contributions, preserving source order/ties and
retaining outside contributions. The root publishes the new border counter with
the copy. Tests cover conflicting neighboring borders, exact counter/history
restoration, ordering ties and exhaustion without mutation. All 1972 runtime
tests, both TypeScript builds and boundary checks pass. Cross-sheet/table/generated
copy integration and the session clipboard/cut/fill families remain under audit.

Cross-sheet copy/reload integration exposed a binding ownership bug: rehosting
retained the full worksheet argument instead of only its ID/name, producing an
invalid persisted record. Rehosting now explicitly captures those two fields.
Public regressions verify copied relative/qualified formulas, conditional-format
and validation semantics after reload and subsequent edits, plus table-header
copy with stable column identities and rewritten dependent formulas. All 1974
runtime tests, both TypeScript builds and boundary checks pass. Broader generated
copy coverage, grid-growth parity and session clipboard/cut/fill integration
remain pending.

Range copy now prepares destination grid growth instead of rejecting an otherwise
valid paste beyond the current bounds. Source geometry remains constrained to
its captured sheet. Checked destination extents feed every copy participant and
the shared authored-change pipeline, preserving name caller growth and atomic
calculation. Blank copies can grow the grid too; normalized no-op cell writes
still preserve pending metadata/growth. The public regression covers formulas,
blank growth, exact undo, late batch rollback and unsafe extents. All 1975 runtime
tests, both TypeScript builds and boundary checks pass. Generated Pivot copy
integration and session clipboard/cut/fill work remain pending.

Public Pivot copy integration now verifies an entire crosstab, including blank
coverage. Copied values become independent literals, generated measure number
formats survive, and the result reloads with the original Pivot definitions
unchanged. The copied cells remain editable. A separate regression pastes into a
blank Pivot-owned cell after a provisional batch write and verifies rejection
with exact rollback. All 1977 runtime tests, both TypeScript builds and boundary
checks pass. Session clipboard capture/paste, cut and fill remain pending.

Workbook snapshots now expose an immutable `captureRange` capability for
in-process rich clipboard state. Capture uses the retained version, validates
local geometry and merges, materializes generated source content, and retains
only selected sparse cell records. Storage remains behind an opaque token that
survives command ownership but cannot be forged by serializing its visible fields.
Tests verify copy-time content after source edits, unrelated-cell exclusion,
ownership and invalid ranges; the explicit snapshot API contract includes the
new method. All 1979 runtime tests, both runtime builds, the session build and
boundary checks pass. Captured-source paste, session clipboard behavior and browser
serialization remain pending; this capability is not the external clipboard format.

`range.paste` now consumes an opaque captured source through the same atomic
copy pipeline. It never rematerializes captured cells from live calculation and
does not mistake pasting onto the original coordinate for a live-copy no-op.
Captured rules remain eligible after their original owners disappear, with
collision-aware provisional allocation; historical border order can be rebased
after undo rewinds counters. Validation tracks paste geometry through batches.
Public regressions cover source edits, repeated paste, source-sheet deletion,
rewound rule/border counters, exact history and forged-token rollback. All 1982
runtime tests, both runtime builds, the session build and boundary checks pass.
Session clipboard commands and external clipboard serialization remain pending.

The replacement session now owns rich clipboard capture and its semantic read
model. `copySelection`, `pasteClipboard`, `clearClipboard` and the paste command
retain copy-time content, capture paste intent at submission, and select committed
or unchanged results only if navigation has not superseded the intent. Copy adds
no workbook history; paste uses one history step and preserves the clipboard for
repetition. Failed copy preserves the prior clipboard, and editing/disposal are
guarded. All 1154 session tests pass, plus the final focused four-test suite with
unchanged/rejected paste checks. Session, renderer and interaction builds and
boundary checks pass. Current capture accepts one rectangle; multiple selections,
browser clipboard transport, interaction/DOM wiring, cut and fill remain pending.

Session copy now returns copy-time TSV for browser handoff alongside the rich
clipboard read model. Text comes from the same retained workbook snapshot and
uses calculated values, canonical numbers, booleans and plain error labels.
Tabs, quotes and newlines use the shared TSV codec. Field and exact escaped-text
length limits are checked before serialization; failure preserves the previous
clipboard. The regression covers formula results, escaping, source edits and an
oversized field. All 1156 session tests, the session build and boundary checks
pass. Browser clipboard effects and rich-format transport remain pending.

Browser grid copy now captures rich session content and writes plain text plus
a per-capture browser marker. Paste uses rich content only when both the marker
and the current session clipboard identity match; foreign or stale markers use
text paste, and editor surfaces retain their text behavior. Host code owns the
DataTransfer effects and marker storage; interaction owns surface eligibility.
Five focused DOM tests, all 70 interaction tests, the app production build and
boundary checks pass. A focused Bun WebView test exercises browser ClipboardEvent
round-trip after source mutation and verifies the original translated formula.
This verifies browser event routing, not the operating-system clipboard; external
rich serialization, multiple selections, cut, fill and clipboard outlines remain
pending.

Grid Escape now dismisses the active copied range through a semantic interaction
intent and session clipboard clearing. It preserves the workbook, selection and
history, makes the old rich-paste identity unavailable, and leaves editor Escape
to the editor flow. Repeated dismissal is a no-op. All 72 interaction tests, the
interaction build and boundary checks pass. Clipboard outline rendering and the
remaining clipboard/cut/fill families are still pending.

Copied-range outlines now consume the captured session clipboard in the renderer
frame. Navigation preserves the source outline, clearing removes it, other sheets
omit it, and previously captured frames retain their clipboard geometry. A frozen
pane regression exposed that the shared clipboard overlay assigned a range crossing
freeze boundaries to one pane. It now emits the same outer edges for each pane to
clip, preserving hidden-row geometry without introducing seam borders. All 461
renderer tests, the renderer build, boundary checks and the focused Bun.WebView
copy/paste flow pass. The captured browser image was inspected and shows the copied
source outline separate from the pasted selection. Multi-selection clipboard,
external rich serialization, cut and fill remain unfinished.

Multi-selection copy/paste now coalesces overlapping selections into disjoint
regions, captures each region at copy time, and preserves relative positions and
unselected destination gaps. Rich paste submits one atomic workbook batch and
selects the translated regions; a later destination rejection discards the entire
paste, and undo/redo treats it as one history entry. Plain-text output leaves gaps
empty rather than copying unselected source data. Coalescing work, bounding area,
text size and a 1024-region cap bound capture; rejection retains the prior clipboard.
The renderer outlines each selected region and omits repeated labels that would
cover gap cells. Tests cover overlap normalization, relative formulas, source edits
after copy, gap preservation, atomic rejection, exact selection history and limits.
All 1159 session, 462 renderer, 72 interaction and five focused DOM tests pass,
along with session/renderer builds, the app build and boundary checks. Both single
and multi-range browser clipboard-event flows pass; the multi-range screenshot was
inspected after correcting label placement. External rich serialization, cut, fill
and the broader production migration gates remain unfinished.

Contiguous move preparation now has an authored-cell participant that reads only
the original sparse stores, clears source/destination before installing moved
records, and returns net changes for all affected sheets. It uses an exhaustive
move field policy for formatting and annotations, rewrites moved and surviving
formula references (including absolute anchors and cross-sheet hosts), and clears
destination cells corresponding to source blanks. Partial formula references reject
without changing inputs. Internal hyperlinks follow the move on both moved and
unmoved cells, including exact multi-area targets; partial direct references and
cross-sheet splits that the hyperlink model cannot represent reject. Work is
bounded before syntax expansion and during sparse traversal/materialization.
Tests cover both overlap directions, copied blanks, other-sheet dependents,
quoted/repeated qualifiers, annotations, literals, single/multi-area links,
million-row sparse ranges, invalid geometry and preparation exhaustion. All 1991
runtime tests, both runtime TypeScript checks and boundary checks pass. This is
detached preparation only: bindings, range metadata, generated-owner/protection
guards, atomic command composition and session cut/paste remain required before
exposing a public move command.

Detached move metadata now includes border contribution transfer. It clears source
owners before placing captured borders, preserves outside neighbors at shared
edges, assigns fresh destination precedence while retaining source ordering/ties,
and returns one shared edge map for same-sheet moves. Same-location moves preserve
identity and the order cursor. Tests cover forward/reverse overlap, all four sides,
blank clearing, cross-sheet neighbors, sparse ranges and work/order exhaustion.
Move ownership guards also reject source/destination generated Pivot footprints,
retain merge and destination spill checks, and require an entire source spill
footprint even when only the formula anchor is selected. The guards inspect sparse
calculated stores and region metadata rather than grid area. All 1998 runtime
tests, both runtime TypeScript checks and boundary checks pass. Rule/binding
transfers, table/protection checks, other reference owners and public atomic move
and session cut integration remain unfinished.

Move protection preparation now checks both vacated source and replaced destination
footprints against their original cells and policies. Editable-range grants are
honored, but transferred unlocked formatting cannot authorize its own destination
write. Format/protection-bit, annotation, hyperlink, rule and border changes retain
the established rich-replacement permissions on both sides. Automatic formula and
hyperlink reference rewrites outside the footprints remain semantic maintenance,
not manual edits requiring access to every dependent cell. Focused tests cover
both sides, grants, metadata permissions, automatic dependents and bounded scans.
All 2002 runtime tests, both runtime TypeScript checks and boundary checks pass.
This remains a private move participant; rule/binding/reference-owner composition
and the public atomic move/session cut path are still unfinished.

Rule move placement is now prepared independently of formula replay. It retains
the original rule and its historical basis, separates retained/moved coverage,
clears destination coverage even for source gaps, and preserves one identity for
same-sheet pieces. Whole rules keep their identity across sheets; cross-sheet
splits allocate exactly one fresh destination identity. Pivot-scoped rules remain
with their owner. Geometry, identity collisions and resource exhaustion reject
without changing captured rules. Tests cover overlapping coverage, multi-range
validation owners, unchanged anchors, sparse million-row ranges and same-sheet
grid growth. That growth check also corrected border move preparation to accept
planned larger dimensions while requiring the same captured edge map. All 2008
runtime tests, both runtime TypeScript checks and boundary checks pass. These are
placement plans only: binding replay and complete rule/reference-owner composition
must precede the public atomic move command.

Moved cell formulas now require an explicit captured name-scope plan and function
registry. Source-local names are qualified to their original sheet, workbook names
shadowed by destination locals use an unambiguous workbook qualifier, and an
actually referenced shadowed global rejects when no usable qualifier exists.
Missing source names that would resolve to destination locals remain qualified to
the source instead. The parser preserves LET/LAMBDA locals, strings, structured
references, already qualified names and registered function calls; user-defined
function names still follow scope. Stale host names/identities reject before cell
preparation. Scope capture and formula expansion share the preparation budget.
All 2015 runtime tests, both runtime TypeScript checks and boundary checks pass.
This closes the cell-formula name-scope participant; historical rule binding replay
and the public atomic move/session cut path remain unfinished.

Historical rule bindings now support a move replay step. Reverse replay recovers
the original instance/host; forward replay follows moved references while leaving
unrelated references fixed, then applies captured name scope when the owner moves
across sheets. Retained rule owners can replay reference changes without relocating.
The stored move decoder validates geometry, host transitions, full binding coverage,
scope-list consistency and workbook qualifiers without invoking accessors. The
scope contract now lives with runtime model data. Pivot programs explicitly reject
this cell/rule move step pending their own reference participant. Tests cover prior
copy displacement, later structural edits, sheet rename/deletion, save/load,
malformed programs, partial-reference replay and work exhaustion. All 2021 runtime
tests, both runtime TypeScript checks and boundary checks pass. Binding construction
from rule placement, preflight of all affected formula instances and full atomic
move/session cut composition are still required before exposing the operation.

Rule placement can now construct retained and moved historical binding programs.
It restricts original program coverage before displacement, preserves slot labels
and anchors, updates the moved owner host, and appends explicit move replay.
The result is checked for complete nonoverlapping coverage, valid host transitions
and grid bounds before returning. Tests cover retained and moved instances in an
overlap, third-sheet dependents, prior copies, cross-sheet names, serialization,
missing/duplicate coverage, wrong hosts, growth bounds and resource exhaustion.
A million-row rule still produces one binding through rectangle operations.
All 2026 runtime tests, both runtime TypeScript checks and boundary checks pass.
This proves construction and coverage, not preflight of every formula instance;
that validation and complete rule/public move composition remain unfinished.

Rule binding construction now requires semantic preflight before returning any
move program. Variable formula text is replayed at every covered instance under
the shared work budget; an interior partial-reference failure rejects the plan
even when its endpoints would pass. Proven instance-independent formula text
(absolute A1 references with no structured references) uses endpoint replay after
full geometry validation, keeping million-row absolute programs sparse. This
proves replay safety, not constancy of calculated values. Large variable coverage
may exhaust the budget and reject; validation is never silently skipped.
Tests cover interior failures, two-dimensional coverage, structured references,
constant programs, malformed geometry, work exhaustion and mandatory construction
integration. All 2031 runtime tests, both runtime TypeScript checks, boundary and
omitted-argument checks pass. Complete rule metadata composition, remaining
reference owners, the atomic public move command and session cut remain unfinished.

Conditional-format move placements now compose into complete per-sheet rule
collections. Retained and moved pieces with the same identity share one condition,
priority, stop behavior, style and statistical population, while exact historical
formula programs preserve their separate reference behavior. Cross-sheet splits
keep the placement allocator's identities. Threshold formulas receive the same
mandatory replay preflight as ordinary formula conditions. Empty collections
explicitly remove fully overwritten owners; malformed coverage, foreign hosts,
conflicting original identities and mismatched formula slots reject the plan.
Pivot-scoped rules require their own participant and currently reject this helper.
Tests cover overlapping moves, cross-sheet threshold references, disjoint duplicate
populations, interior formula failures, empty collections and bounded work.
All 2036 runtime tests, both runtime TypeScript checks and repository checks pass.
This is still a private composition participant: validation rules, other reference
owners, atomic public move and session cut are not yet integrated.

Validation move composition now combines complete per-sheet placement collections
with numeric/custom formula programs and direct list-source projection. Original
anchors, messages, invalid-input behavior, blank handling and checkbox presentation
survive. Retained third-sheet list owners follow moved source references too;
broken list tombstones remain broken. Partial direct references and interior
formula replay failures reject before returning a plan. Tests cover overlapping
pieces, reversed list references across sheets, retained dependents, checkbox and
tombstone metadata, slot mismatches and resource exhaustion. All 2041 runtime
tests, both runtime TypeScript checks and repository checks pass.
Named validation lists currently encode only a name and resolve against the owner
sheet. The private composer rejects cross-sheet cases involving source-local names,
shadowed workbook names or names unresolved in the source but local in the target.
Explicit persisted scope support and its resolution/lifecycle handling are still
required; this rejection is not the intended completed cut behavior. Other
reference participants and atomic public move/session cut integration remain open.

Named validation lists now reuse existing historical formula bindings to retain
scope, without adding a separate persisted scope field. The condition's name stays
the slot label; replay qualifies source-local, shadowed workbook and unresolved
source references as required. Command validation resolves the bound reference
before attempting owner-relative name lookup. This supports both static and
formula-defined names, including prospective edits in a batch. Copy and structural
preparation capture these list programs too. Integration tests load actual moved
rule output, validate writes through the runtime, round-trip documents, rename and
delete source sheets, recreate their names, copy moved rules and insert source
rows. Ordinary copied rules still use destination-local names and reject values
invalid under the copied rule. All 2049 runtime tests, both runtime TypeScript
checks and repository checks pass.
The formula lexer interprets some otherwise valid name labels as cell references
or localized booleans. Such labels are never synthesized into executable formula
text; scope-changing moves reject until explicit identifier representation is
supported. This rare name-syntax case, other move reference participants and the
public atomic move/session cut flow remain unfinished.

The ambiguous-name syntax gap is now resolved through explicit quoted identifiers.
Quoted tokens retain their source width, so parser name/callee spans and name
rewrites consume complete quotes and escaped apostrophes. Defined-name serialization
quotes labels that the lexer would otherwise classify as cells or booleans;
qualification, rename and sheet deletion preserve that representation. Named
validation lists use this serialization and no longer reject scope-changing names
such as A1048577, ABCD1 or VRAI. Runtime integration checks cover both local names
and shadowed workbook formula names across moves and source renames. Language
tests cover exact spans, escaped apostrophes, lexical LET bindings, qualification,
rename and deletion. All 209 formula, 131 formula-language and 2049 runtime tests
pass, as do all three package builds and repository checks. Public atomic move,
remaining reference participants and session cut integration remain unfinished.

Explicit chart references now have a private move participant. Main range sources,
categories, series values/X values/bubble sizes, series names, chart titles and all
axis titles follow moved data across sheets. Chart identity, anchor, z-order and
presentation remain intact. Multi-area sources preserve area order, orientation
and gaps; a cross-sheet move that would split one reference across multiple sheets
rejects because that reference model requires one sheet owner. Partial rectangle
references and resource exhaustion also reject without changing captured objects.
Table/name/Pivot identities remain with their own participants. Tests cover every
direct source family, reversed ranges, ordered areas, same-sheet partial area
movement, atomic failures, unrelated identities and sparse distant references.
All 2053 runtime tests, both runtime TypeScript checks and repository checks pass;
the focused chart suite also passes after removing an eager object-key allocation.
Other reference owners and the public atomic move/session cut flow remain open.

Direct defined-name targets now have a private move participant. Targets follow
the relocated cells, including reversed rectangle orientation, while name storage
keys, worksheet/workbook lookup scope, comments and other metadata remain intact.
A worksheet-scoped name can therefore continue to belong to its original sheet
while referring to cells on the destination sheet. Formula definitions, Pivot
result names and reference-error tombstones stay with their respective owners.
Partial targets and exhausted budgets reject without changing earlier names;
self-moves preserve identity and million-row targets require constant sparse work.
All 2057 runtime tests, both runtime TypeScript checks and repository checks pass.
Formula-name caller histories, other reference participants and atomic public
move/session cut integration remain unfinished.

Historical move bindings now distinguish caller relocation from reference-host
relocation. A local formula-defined name can move its caller to another sheet
while retaining the original reference sheet and lexical name scope. The optional
stored preservation mode is validated by the document decoder and used by both
replay and deleted-host checks. Ordinary rule relocation keeps its existing
behavior. Tests cover a third-sheet reference host, relative caller instances,
later structural edits, save/load, deletion of the reference versus source host,
invalid mode values and accessor rejection. All 2060 runtime tests, both runtime
TypeScript checks and repository checks pass. Complete formula-name caller
coverage construction and public move/session cut composition remain unfinished.

Formula-defined names can now construct complete historical caller coverage for a
move. Retained programs still cover vacated source cells; moved source histories
replace only the destination caller rectangle. Every caller sheet has complete,
nonoverlapping programs, with mandatory formula preflight before return. Local
names preserve their reference host; workbook names preserve each caller's prior
context through relocation. The name document decoder now follows reference-host
transitions before checking current scope, so valid moved histories round-trip.
Tests cover overlap, independent sheets, third-sheet local scope, repeated moves,
missing callers, unsettled grid growth, interior partial references and budgets.
A million-row absolute name uses at most three sparse programs. All 2066 runtime
tests, both runtime TypeScript checks and repository checks pass. Updating current
name definitions, settling growth and composing the remaining move participants
into the public atomic move/session cut flow remain unfinished.

Defined-name movement now composes direct targets with current formula definitions
and complete historical caller programs. Current workbook-scoped definitions use
the authoring reference sheet; local definitions use their scope sheet. Lookup
scope, authoring coordinates and metadata stay intact while explicit moved
references are rewritten. Existing callers keep their independently resolved
history under the updated definition label. Any later invalid name rejects the
whole prepared result. Tests cover mixed direct/formula owners, separate local
scope, document binding round-trips, atomic failure and an additional move after
explicit caller-grid growth. All 2070 runtime tests, both runtime TypeScript checks
and repository checks pass. This private participant still needs to be composed
with the remaining table/Pivot/reference work and public atomic move/session cut.

Table formula movement now rewrites calculated-column templates, custom totals
and formula total overrides, then reconciles the complete final data body against
the new templates. Unchanged cells that diverge from a rewritten template become
explicit overrides; matching cells lose obsolete flags and explicit blanks remain
authoritative. The participant never regenerates cells or moves table geometry.
Tests cover all definition families, unchanged-cell divergence, blank/obsolete
overrides, literal totals, metadata preservation, partial references and budgets.
All 2074 runtime tests pass, with the focused table suite passing again after test
fixture type corrections; both runtime TypeScript checks and repository checks
also pass. Physical table header/total edits, table ownership guards, Pivot work
and public atomic move/session cut integration remain unfinished.

Pivot source movement now handles legacy range sources and explicit region
geometry. Field identities/order, refresh policy and source revisions remain
unchanged in this preparation stage; final settlement owns revision advancement
and cached/manual result behavior. Regions can move data and headers together,
move headerless data, or move data rows independently on the same sheet when the
field geometry remains valid. Partial ranges, mismatched header/data sheets or
columns, overlapping field columns and headers colliding with data rows reject
atomically. Table sources and wholly empty geometry remain identity-owned.
Tests cover each source shape, revision change detection, schema preservation,
invalid geometry and bounded work. All 2079 runtime tests, both runtime TypeScript
checks and repository checks pass. Table ownership, Pivot-scoped formula owners
and the public atomic move/session cut flow remain unfinished.

Move ownership preflight now requires the captured table catalog and checks every
source worksheet range filter. It follows the existing cut contract: source
selections intersecting any table header/body/total cell or range-filter container
reject, including empty cells and selections covering the whole container.
Unrelated tables and destination table/filter intersections remain available to
the existing write-settlement logic. Tests cover all table portions, whole-table
selection, other-sheet ownership, multiple/reversed filter rectangles, distant
empty cells and work limits. All 2081 runtime tests, both runtime TypeScript checks
and repository checks pass. Pivot-scoped formula reference updates and public
atomic move/session cut composition remain unfinished.

Pivot formula programs now support retained-caller range-move reference history.
Generated offsets replay the move after instantiation; rule-wide thresholds keep
their independent anchors. Strict document decoding accepts reference-only moves
and rejects relocation of generated callers. Sheet copies remap historical move
owner IDs before applying their final rename. Tests cover per-offset references,
thresholds, report movement, later renames/deletions, JSON round trips, copied
owners, accessor rejection, partial ranges and budgets. All 2085 runtime tests,
both runtime TypeScript checks and repository checks pass. This is program
infrastructure: the Pivot-scoped rule participant must still preflight applicable
instances before publishing histories, and public atomic move/session cut
composition remains unfinished.

Sheet copying now also remaps historical range-move source/destination IDs in
ordinary formula bindings. Previously, a copied moved caller could retain the
old destination ID and fail persisted-history validation. Regression coverage
round-trips both same-sheet and cross-sheet move histories after copying, checks
multiple relative instances, and verifies original histories remain unchanged.
All 2086 runtime tests, both runtime TypeScript checks and repository checks pass.
Pivot-scoped rule preflight and public move/session cut integration remain open.

The Pivot rule formula transformer now applies a reference-only range move to
all operand programs under the shared budget and validates their final owner.
Stable operand labels and semantic scope survive, and a range move cannot change
report placement. Regression coverage checks both thresholds and generated
instances, document round trips, placement rejection and unchanged inputs on
failure. All 2087 runtime tests, both runtime TypeScript checks and repository
checks pass. Owner-level formula instance preflight is still required before the
public move coordinator can publish these candidate histories.

Pivot formula readers now offer exact preflight of current measure instances and
independent rule-wide thresholds. Scope settlement invokes it for rules carrying
range-move history, including subsequent refreshed membership, using the same
candidate budget and registry. New tests catch a partial reference exposed only
by a newly populated measure offset, verify removed/empty measure behavior and
threshold checks, enforce work limits, and verify failed scope settlement leaves
the candidate and published runtime unchanged. All 2090 runtime tests, both
runtime TypeScript checks and repository checks pass. The public range-move
coordinator and session cut integration remain unfinished; preflight errors also
need a dedicated command rejection mapping before public move publication.

Validated Pivot formula instance failures now carry a dedicated error and map to
an `invalidPivotFormula` command rejection at command/candidate boundaries.
Resource-limit errors retain their existing classification. Public regression
tests load valid persisted move histories, expand measure membership, and verify
both manual refresh and automatic source-change refresh reject without changing
the published document/revision or notifying subscribers. All 2092 runtime tests,
both runtime TypeScript checks and repository checks pass. The scoped-rule move
participant and public range-move/session cut composition remain unfinished.

The scoped Pivot conditional-format move participant now captures missing formula
bases, appends movement to every operand, validates owner/history, and preflights
the supplied current result before returning a candidate rule. Empty measures
retain their programs; formula-free rules preserve identity. Tests cover empty
coverage, repeated moves through saved histories, partial-reference rejection,
foreign ownership and work limits. All 2095 runtime tests pass, with focused tests
and both TypeScript checks rerun after final move-input validation; repository
checks pass. The root must still compose all scoped owners with ordinary rule
placements and implement the public atomic move/session cut flow.

Conditional-format move preparation now composes complete workbook collections:
ordinary rules use rectangle placement/reference replay, while every Pivot-scoped
owner uses the report participant independently of current coverage. Cross-sheet
splits allocate against all workbook rule IDs, including validation rules, and
incoming rules follow existing destination precedence. Integration tests cover
splits, retained destination priority, and populated/empty third-sheet Pivot
owners. All 2097 runtime tests pass; focused integration tests, both TypeScript
checks and repository checks also pass. The public atomic range-move coordinator
and session cut integration remain unfinished.

Move rule preparation now combines conditional formats and data validation under
one provisional identity cursor and work budget. It handles validation splits,
complete destination overwrites, and dependent list references on other sheets.
Integration coverage verifies distinct IDs across both families and unchanged
published state/identity counters on rejection. All 2099 runtime tests, both
runtime TypeScript checks and repository checks pass. Public atomic range-move
and session cut integration remain unfinished.

Authored-cell settlement now accepts a workbook-wide change set; the existing
single-sheet entry point delegates to it. All final stores and grid growth are
installed before table overrides/header normalization, one combined structured
reference rewrite, and calculation. A multi-sheet test renames two table headers
and installs a dependent third-sheet formula, verifying final names, rewritten
formula text and value. Existing normalized no-op and cumulative resource-budget
contracts remain intact. All 2100 runtime tests, both runtime TypeScript checks
and repository checks pass. This enables the pending atomic move coordinator;
public range-move and session cut integration are still unfinished.

A private range-move coordinator now composes geometry/ownership checks, grown
name caller grids, cell/reference movement, borders, both rule families, source
and destination protection, defined names, chart references, Pivot sources and
table formula definitions. It installs all final cell stores through workbook-wide
settlement and requests full calculation for changed dependency metadata. Tests
verify cross-sheet cells/references/names/grid growth through final candidate
settlement, overlapping moves, exact self-moves, and atomic partial-reference or
resource rejection. All 2103 runtime tests, both runtime TypeScript checks and
repository checks pass. The coordinator still needs public command wiring,
validation provenance, broader integration cases and session cut integration.

Range-move table integration tests now cover header normalization and dependent
structured-reference calculation, plus configured totals and direct total-cell
replacement. They exposed automatic reference rewrites incorrectly becoming
manual total overrides. Workbook-wide settlement now accepts a separate direct
write set for table overrides; range moves supply only destination-footprint
writes while retaining every dependent change for calculation. All 2105 runtime
tests, both TypeScript checks and repository checks pass; focused tests also
verify direct moves into totals still create the intended override. Public
command/validation provenance and session cut integration remain unfinished.

`range.move` is now exposed through the workbook command union and dispatcher.
It carries validation provenance: earlier inputs at vacated/overwritten locations
retire, and final destination coordinates are validated after outer settlement.
Public tests verify one publication, exact undo/redo state restoration, and
atomic batch validation rejection. Pivot integration also verifies manual caches
retain identity while source revisions advance, and automatic results refresh
from the moved source. All 2109 runtime tests, both runtime TypeScript checks,
the session build and repository checks pass; focused move tests pass after final
argument validation. Session cut capability/provenance and remaining end-to-end
runtime migration work are still unfinished.

The replacement workbook session now exposes `cutSelection()` and a cut clipboard
mode. Contiguous cuts retain their capture revision; queued paste rejects stale
workbooks and dispatches `range.move` when valid. Successful moves and exact
self-moves consume only the matching cut, preserving newer clipboard captures.
Tests cover dependent references, undo/redo, queued edits and duplicate pastes,
newer clipboard/selection intents, self-moves and fragmented-cut rejection.
All 1163 session tests, session/renderer builds and repository checks pass. Browser
cut handling and remaining end-to-end runtime migration work are still unfinished.

Browser grid cut events now route through interaction to session cut capture and
write bounded text plus the existing authenticated in-process clipboard marker.
Editor surfaces retain native text cutting. Grid copy/cut rejections reach the
host outcome handler. Tests cover interaction routing and browser cut/paste,
including stale-cut rejection without text fallback. All 73 interaction tests,
24 focused app tests, interaction/app builds and repository checks pass. A real
Bun.WebView run against the replacement grid verified native cut/paste events,
source clearing, the moved value at C6, dependent formula `=C6*2`, and consumed cut
state; `.tmp/workbook-cut-browser.png` was visually inspected. Remaining runtime
migration and completion-audit requirements are still open.


Empty range moves now preserve absent rule collections and return unchanged when
no cells, references, metadata, dimensions or identity cursors change. Regression
coverage verifies no publication/version change, while blank-source moves still
rewrite dependent references or clear occupied destinations. All 2110 runtime
tests, both runtime TypeScript checks and repository checks pass.

Directional fill migration now has compact, owned source/target geometry for all
four directions. Each destination resolves to its lane's captured source edge
and positive series distance; source-only selections have no target. This differs
from drag autofill's repeating-block contract, which remains separate. Tests cover
reversed ranges, all directions, no-op geometry, invalid destinations and constant
allocation for million-row selections. All 2116 runtime tests, both TypeScript
checks and repository checks pass. Series generation, owner transfer, public fill
commands and fill interaction remain unfinished.

Fill series input generation now covers numbers, dates, weekdays, months and
text-number suffixes as a private, budgeted feature. It preserves signed steps,
inclusive stops, locale-aware temporal stops, source-anchored month-end clamping,
and skipped unsupported/out-of-range values. Weekday arithmetic is bounded even
for million-day distances; an independent day-by-day oracle checks every starting
weekday in both directions. Text digit-run scanning and padded output are charged
before processing. The runtime suite passed 2124 tests; the subsequent calendar
oracle brings focused series coverage to nine passing tests. Both runtime
TypeScript checks and repository checks pass. Owner transfer, public fill commands
and fill interaction remain unfinished.

Directional fill now composes geometry and series input into a detached authored
cell participant. It reads the captured source edge, translates copy-relative
formulas, uses the explicit fill field policy, and takes settled numeric series
seeds through a narrow read capability. Blank copy lanes clear sparse stored
cells without walking empty coordinates; series skips preserve destinations.
Tests cover all directions, annotation/format behavior, formula seeds, inclusive
stops, sparse million-row clearing, no-op identity and budget failure isolation.
All 2132 runtime tests, both TypeScript checks and repository checks pass. This
participant is not yet a public command: protection, generated ownership, formula
bindings, borders and range-rule transfer must be composed before publication.

Fill border preparation now transfers cell-owned contributions from the captured
source edge, preserves outside neighbors, clears blank source sides and assigns
fresh precedence while preserving source-order ties. Series target membership
can exclude skipped cells. Sparse blank-source clearing scans stored edges rather
than empty coordinates. Coverage includes all four directions, shared edges,
skipped cells, precedence, million-row sparse clearing and failure isolation.
All 2139 runtime tests, both TypeScript checks and repository checks pass. Range
rules and public fill command composition remain open.

Fill cell preparation now returns owned semantic transfer coverage alongside its
net changes. Copy coverage includes blank destinations as a single rectangle;
series coverage contains contiguous successful runs per source lane and excludes
unsupported seeds or values beyond the stop. Identical cell contents still count
as transfer targets because borders and rules may change independently. Coverage
is shared with metadata preparation rather than inferred from authored edits.
Regression tests cover unchanged series values, upward stopped series, blank
copies and source-only selections. All 2142 runtime tests, both TypeScript checks
and repository checks pass. Range-rule and public command composition remain open.

Fill rule coverage and formula bindings now reuse compact rectangle membership
and donor-copy transforms. Each destination receives the resolved source formula,
including prior structural edits, while historical bases and slot labels remain
intact. This avoids one formula binding per filled cell and keeps million-row
coverage bounded. Tests compare all four directions against independently copying
the resolved donor formula after row deletion, plus skipped-lane coverage and
million-row compactness. All 2148 runtime tests, both TypeScript checks and
repository checks pass. Rule collection allocation/retention and public fill
command composition remain open.

Fill range-rule preparation now retains original validation/conditional-format
owners outside successful targets and allocates one fresh owner per copied source
rule. Disjoint targets remain one conditional-format population with compact
historical formula programs; pivot-scoped rules stay with their existing owner.
Blank source coverage clears target rules without consuming identities. Tests
cover skipped cells, copied formula resolution, million-row compactness and late
allocation/budget failures. All 2152 runtime tests, both TypeScript checks and
repository checks pass. Public fill command composition, protection/generated
ownership validation and session/browser integration remain open.

Fill ownership guards now validate the union of successful destinations. Complete
spill replacement can span several series lanes; a skipped hole or orphaned spill
child is rejected. Merges are checked at the source edge and successful targets,
and generated Pivot footprints are protected independently of stored result cells.
Sparse checks avoid enumerating empty million-row selections. All 2156 runtime
tests, both TypeScript checks and repository checks pass. These guards still need
to be composed with source capture, worksheet protection and the public command.

The public `range.fill` command now composes source capture, authored cells,
borders, range rules, ownership/protection checks and recalculation in one
provisional candidate. Copy and all five series types use explicit options;
invalid series steps are bounded no-ops. Captured generated values remain separate
from the destination store so filling from a spill child cannot author the source.
Prepared successful targets flow into final batch validation, including unchanged
filled values; skipped series cells are excluded. Command coverage checks atomic
publication/history, dependent formulas, metadata-only commits, source ownership,
protection and rules added later in a batch. The full runtime suite passed 2163
tests; the final invalid-step regression brings focused command coverage to eight
passing tests. Runtime and session builds and repository checks pass. Session/UI
fill commands, broader parity/scale auditing and the overall migration remain open.

The replacement session now exposes `fillSelection(options)` and the semantic
`session.fillSelection` descriptor. It requires a single selection, rejects grid
fill while editing, captures selection/options at submission and preserves later
navigation while queued workbook changes settle. A fill uses one undo entry and
preserves clipboard state. Four tests cover history, formulas, queue ordering,
option ownership, editing/disjoint guards, no-ops and disposal. All 1167 session
tests, session/interaction builds and repository checks pass. Keyboard/browser
fill integration and the overall migration remain open.

The replacement grid now handles Ctrl/Command+D (fill down) and Ctrl/Command+R
(fill right) through session commands, with grid-focus/editing/modifier guards.
Interaction tests cover formulas, numeric fill, undo and ignored host keys; a
permanent DOM test verifies browser default prevention and command outcomes.
All 75 interaction tests, 21 grid DOM tests, interaction/app builds and repository
checks pass. A Bun.WebView run verified both shortcuts, undo and repeat fill in
the actual replacement grid; `.tmp/workbook-fill-browser.png` was inspected.
Toolbar/series-dialog integration, drag autofill and the broader replacement
migration still remain open.

The session now exports a fill toolbar/series-dialog read model with directional
availability, semantic descriptors, range labels and source-based series defaults.
Editing, disjoint selections, merged cells and exhausted merge inspection disable
controls; final workbook execution still owns protection and validation checks.
Tests dispatch the supplied copy/series descriptors and cover numeric, temporal,
text-number, horizontal/vertical and unavailable states. All 1172 session tests,
the final focused tests, session builds and repository checks pass. Rendering these
controls in the replacement app and drag autofill remain unfinished.

The fill series dialog now shares a presentation component between the existing
shell and a replacement-session wrapper. The replacement wrapper subscribes to
the session read model, awaits commands, reports rejection text and closes after
successful outcomes. A synchronous submission guard prevents duplicate queued
fills; React owns only drafts, pending state and DOM focus. Three replacement DOM
tests plus the existing shell suite pass (63 tests total), as do the app build and
repository checks. Bun.WebView verified date defaults, selection labeling and the
rendered dialog (`.tmp/workbook-fill-dialog-browser.png`, visually inspected).
The replacement wrapper still needs a production host/menu entry; full app
migration and drag autofill remain open.

The shared fill dialog now traps Tab/Shift+Tab within enabled form controls and
closes at most once. A submitted fill completing after Escape or host unmount
cannot invoke a stale close/focus handler. Three new DOM regressions cover focus
wrapping and deferred completion; all 66 dialog/shell tests, the app build and
repository checks pass. The current-status section above now reflects the landed
fill command rather than retaining the obsolete missing-command gap. Production
host migration and the other completion gates remain open.

Shared fill presentation no longer imports the legacy store through localization.
Pure message lookup and explicit-language strings moved to `ui-messages.ts`;
`ui-i18n.ts` retains the existing shell's store subscription. Both dialog wrappers
pass display language at the app boundary. A regression fails if shared dialog
rendering attempts to load the legacy store and checks English/French updates.
All 67 dialog/shell tests, the app build and repository checks pass. This removes
a concrete replacement-host dependency; the production root still requires migration.

A development workspace now composes the replacement grid, copy-fill controls,
series dialog and undo/redo. `?workbookRuntime=1` selects this path in Vite development
mode; normal startup dynamically loads the existing app and store. The new host
owns session/controller lifetime outside React StrictMode and tears them down on
HMR. It does not read or overwrite the legacy persisted document. Remaining pure
translation imports in replacement overlays/formula assistance were separated
from the legacy subscription. A DOM test forbids legacy-store loading and runs
menu fill, series submit, focus return and undo. All 22 workspace/grid DOM tests,
the app build and repository checks pass. Bun.WebView exercised the real new entry
using native paste/selection/menu events and rendered A1:A4 as 1–4, with no legacy
store resource loaded; the screenshot was inspected. A separate browser check
verified normal startup after asynchronous initialization. Production persistence,
complete app chrome, drag autofill and the remaining completion gates stay open.

The development workspace now measures its actual grid container with
ResizeObserver rather than subtracting a fixed toolbar height from the window.
Toolbar wrapping and rejection feedback naturally reduce available grid space;
the host no longer rerenders the entire root on window resize. The observer is
revoked on unmount. DOM coverage checks changing dimensions and teardown; focused
tests, the app build and repository checks pass. A 360×640 Bun.WebView run exercised
paste/selection/series fill, checked that canvas and host sizes agree within the
window, and produced `.tmp/workbook-workspace-narrow.png` (visually inspected).
Production persistence and full consumer migration remain unfinished.


## Replacement workspace native autosave

The development entry now loads and validates its isolated native-v2 record before
exposing the session. Missing records start blank; failed reads and invalid records
fail startup without saving over the existing data. The browser backend accepts a
record key, retaining the legacy default while separating replacement autosaves.

The app-owned coordinator observes committed workbook revisions, ignoring selection
and draft edits. It serializes writes, skips superseded serialization, reports save
failures independently of command outcomes, and lets captured work finish on host
disposal. The workspace shows localized save status and the host guards navigation
while saving or after a failure. A later commit or the explicit Retry save control
retries a failed save. Existing
legacy documents, production startup, multi-tab conflict handling, and large-document
save responsiveness are not covered by this milestone.

Validation: seven focused persistence/workspace tests, nine legacy persistence
regressions, app build, repository checks, and a Bun.WebView regression pass. The
browser test pastes 42, waits for the native save, verifies the legacy record is
absent, reloads, and opens the restored cell editor with value 42. It also verifies
that the replacement entry never loads the legacy store.


## Save recovery control

The replacement workspace exposes a localized Retry save control after a storage
failure. Retry uses the latest committed snapshot, leaves history and selection
unchanged, and coalesces repeated requests while saving. Disposed coordinators
ignore retries. Exceptions from host status/error reporting cannot break the save
queue or turn a successful storage write into a save failure.

Ten focused coordinator/workspace tests, the app build and repository checks pass.
The real browser persistence regression now injects a single storage failure,
retries through the visible control, and verifies that reload restores the saved
cell while the legacy record remains absent.


## Replacement formula bar and name box

The development workspace now includes a formula bar and the shared asynchronous
name box. A session read model supplies authored editor input, active names and
formula assistance. The bar dispatches normalized editor intents, supports accept,
cancel, expansion, autocomplete and signature help, and preserves formula-bar
focus when the grid editor appears. The grid host takes an explicit browser focus
preference; spreadsheet editing remains session-owned. Late composition after
cancellation is discarded, and late commits do not steal focus from another control.

Validation: 1,173 session tests, seven focused workspace/name-box DOM tests, app
build and repository checks pass. The browser regression edits `=4+5` in the bar,
commits it, reloads, and verifies the restored authored formula; the screenshot
shows the calculated value 9. Production cutover, remaining chrome and migration
completion gates remain open.

## Replacement worksheet navigation

The development workspace now renders visible worksheet tabs, tab colors and an
Add sheet control. Session owns the unused default-name suggestion, creation,
activation and remembered selection. The tab list supports arrow/Home/End keyboard
navigation; repeated add clicks share one pending operation. Adding is unavailable
while editing, while tab switching preserves the current formula draft and origin.

Validation: 1,174 session tests, six focused app tests, app build and repository
checks pass. A real browser regression adds Sheet2, writes 17, reloads, selects
Sheet2 and verifies the restored content. The screenshot confirms the tab strip
and grid fit within the workspace. Sheet context menus and the production app
cutover still require migration.

## Replacement sheet management controls

The tab strip now exposes rename, duplicate, move left/right and hide/unhide.
Session derives command descriptors and availability, including visible ordering
across hidden sheets and the last-visible-sheet restriction. React keeps transient
rename text and pending state. Failed rename submissions stay open; successful
operations close the disclosure, and Escape restores summary focus. Operations
are disabled during cell editing and duplicate submissions are suppressed.

Validation: 1,175 session tests and eight focused app tests pass, with two control
tests rerun after the final focus change. The app build and repository checks pass.
The browser regression renames Sheet2 to Budget through these controls, waits for
autosave and captures the open controls within the workspace. Delete confirmation,
custom tab colors, full move/copy dialogs and production cutover remain open.

## Replacement deletion and tab colors

Sheet management now includes custom tab-color input, clearing a tab color, and
confirmed deletion. Session supplies color/delete command descriptors and disables
deletion of the last visible sheet. Confirmation captures the sheet ID and name;
changing the active sheet cannot redirect deletion. Rejection keeps the dialog
open, duplicate submissions are suppressed, and late completion after dismissal
cannot close a newer UI. Deletion and color changes use normal undoable commands.

Validation: 1,176 session tests, ten focused UI tests, app build and repository
checks pass. The browser regression applies a red tab color, confirms deletion,
and undoes it. A separate screenshot verifies the confirmation dialog layout.
Arbitrary-position move/copy dialogs, remaining app chrome and production cutover
are still outstanding.

## Replacement arbitrary sheet placement

The sheet controls now open a Move or Copy dialog using the existing replacement
session read model. Users choose a destination sheet or the end of the workbook,
and can create a copy at that position. Commands retain the source sheet ID when
active-sheet focus changes. If a selected destination disappears, submission stays
disabled until the user chooses another; a single visible sheet defaults to copy.

Validation: ten focused app tests, app build and repository checks pass. Tests
cover movement with undo, copying cell content, and a disappearing destination.
The browser regression moves Budget before Sheet1 and captures the dialog layout.
The remaining app migration and production cutover gates are still open.

## Replacement formatting toolbar

The workspace now exposes bold/italic/underline/strikethrough, horizontal and
vertical alignment, wrapping, currency/percent and decimal-place controls through
the existing session formatting read model. React renders active/disabled states
and dispatches descriptors; selection-wide formatting and undo remain session-owned.
Controls return browser focus to the grid after dispatch.

Validation: six focused app tests, app build and repository checks pass. Tests
cover range-wide formatting, active-state updates through undo, edit-time disabling
and preservation of numeric values. The browser regression applies bold and center
alignment, waits for autosave and captures the toolbar and formatted cell. Font,
color, border/merge controls and remaining production migration still need work.

## Replacement border presets

The formatting toolbar now exposes all/outer/inner/axis/side/none border presets
from the session border read model. Presets apply to the current selection and
remain undoable; edit/protection availability comes from session. The selector
returns to its placeholder after each command so the same preset can be reapplied.

Validation: seven focused app tests, app build and repository checks pass. Tests
apply outside borders to A1:B2, clear them and undo the clear. Browser verification
applies an outside border and moves the selection away for visual inspection.
Border style/color controls, remaining formatting and production migration remain
outstanding.

## Replacement border style controls

Border options now expose thin/medium/thick/dotted/dashed/double strokes and a
validated color draft. Session derives stroke selection from width and line style;
changing preferences does not rewrite workbook edges or add history. Subsequent
border commands capture the selected style. The options panel clamps horizontally
to the browser viewport and preserves invalid color drafts for correction.

Validation: 1,177 session tests, eight focused app tests, app build and repository
checks pass. Browser verification shows the options panel on screen and red double
borders on A2, while the earlier black border on A1 remains intact. Other formatting
controls and production migration remain outstanding.

## Replacement font and color controls

The formatting toolbar now includes font family/size, text color and background
color. Each field submits a separate session formatting patch, preserving unrelated
formatting across mixed selections. Empty input removes that authored property.
Invalid submissions keep their drafts and display the rejection; successful
changes use normal selection-wide undo. The panel clamps to the viewport and uses
compact field/apply rows.

Validation: nine focused app tests, app build and repository checks pass. Tests
cover field isolation across differently colored cells, clearing fill, undo and
invalid color drafts. Browser verification applies yellow fill and inspects the
font/color panel. Merge controls, remaining app features and production migration
are still outstanding.

## Replacement merge controls and revision-bound confirmation

The formatting toolbar now supports merge all/horizontally/vertically and unmerge.
Covered content requires explicit confirmation. The discard descriptor is now a
session.confirmMerge command carrying the captured workbook revision; session checks
that revision in its ordered command queue before dispatching the destructive merge.
A newer queued edit therefore invalidates the old confirmation without removing
its contents. Safe merges proceed without a prompt, and undo restores discarded cells.

Validation: 1,178 session tests, ten focused app tests, app build and repository
checks pass. Tests cover a queued newer edit, stale dialog submission, cancellation,
merge/unmerge and undo. Browser verification confirms discarding covered content
and captures the warning dialog. Remaining app features and production migration
are still open.

## Replacement sheet-view controls

The toolbar now exposes freeze at active cell, freeze top row/first column,
unfreeze, and sheet-local gridlines. React dispatches the session read model's
explicit descriptors, suppresses overlapping submissions, and disables controls
during cell editing. Pane boundaries and drawing remain renderer-owned.

Validation: nine focused app tests, app build and repository checks pass. Tests
cover freeze/unfreeze with undo, independent gridline settings across sheets, and
editing availability. Browser verification freezes the first row and hides
gridlines; the screenshot shows the pane boundary while authored borders remain.
Remaining app features and production migration are still open.

## Replacement clear and range-filter controls

The toolbar now exposes clear content/formatting/all and create/remove range
filters using existing session descriptors. Content clearing preserves formatting;
format clearing preserves values. Renderer-owned filter headers appear when a range
filter is created, and removing it remains undoable.

Validation: nine focused app tests, app build and repository checks pass. Tests
cover independent clears with undo and filter-header creation/removal/restoration.
Browser verification clears and restores D1:E3, then creates its two filter headers.
The remaining table/app features and production migration are still open.

## Integrated range-value filtering verification

The replacement workspace regression now opens a generated range-filter header,
deselects A, applies the filter, verifies the hidden row, and undoes it before
removing/restoring the filter. The browser regression exercises the same checklist
and captures both the selected values and resulting row visibility. Five workspace
DOM tests and the browser suite pass; no production behavior change was needed.
This establishes integration evidence for the existing filter menu, rather than
only checking that header buttons render. Remaining migration gates stay open.

## Replacement workspace table creation

The formatting toolbar now opens a table-creation dialog backed by the existing
session read model and `createTableFromReference` API. It supports current-region
prefill, editable references, optional headers, validation recovery, focus trapping,
and dismissal while an asynchronous submission is pending. Duplicate submissions
are suppressed and dismissed dialogs ignore late completion.

Seven focused UI tests pass, including creation/undo without data loss, invalid
range correction, edit-state availability, and Escape during submission. A dedicated
Bun.WebView regression verifies the toolbar/dialog flow, rendered table styling and
filter headers, local-save completion, and undo. The app build and boundary checks
pass. Table management and the remaining production migration gates remain open.

## Replacement workspace table management

An active-table panel now exposes the existing session descriptors for header and
filter visibility, row/column banding, first/last column emphasis, totals, and
conversion to range. Table-name drafts submit through `table.rename`; rejected
names remain editable. The panel follows active-table identity, suppresses pending
duplicate commands, and disappears outside tables or during editing.

Ten focused UI tests pass, including rename rejection, exact conversion undo, cell
data preservation, option changes, and navigation availability. The dedicated table
browser regression now also renames, enables totals, converts to range, and undoes
conversion. The panel screenshot fits the 800×600 viewport. App build and boundary
checks pass. Table sorting/deduplication and other production migration gates remain
open.

## Replacement workspace multi-column table sorting

The active-table panel now has an ordered sort-level editor with column selection,
ascending/descending order, and add/remove controls. Its new session command resolves
stable table-column identities after preceding queued edits, rejects missing or
duplicate columns and malformed orders, and executes one atomic table sort.

All 1,179 session tests pass, including a queued column insertion followed by a
multi-key sort and exact undo. Four table-panel UI tests pass, including primary and
secondary ordering and restoration of the original document. The browser regression
sorts descending and reads the resulting first data row through the formula bar.
Session/app builds, boundary checks, and screenshot inspection pass. Deduplication
and the remaining production migration gates remain open.

## Replacement workspace native file download

The development host now wires Save a Copy to the runtime-native version-2 adapter.
The host captures the committed immutable document before serialization and owns the
Blob/download/URL cleanup effects. The UI suppresses duplicate downloads and shows
a retryable export failure independently of autosave status. Export leaves history,
selection, and edit drafts untouched.

Eight focused host/UI tests pass, covering readable native round trips, draft/history
preservation, browser-effect failure propagation, and retry. A Bun.WebView regression
intercepts the actual download Blob and reads its cell content through the native
adapter and replacement session loader. App build and boundary checks pass. Native
file opening, legacy document migration, XLSX migration, and production cutover
remain open.

## Replacement workspace native file opening

The development host now opens native-v2 files through the adapter and replaces
the complete session/controller binding. Persistence validates the candidate before
switching ownership, resets history, and saves the new initial document through the
same queue as old in-flight writes. Pending old versions cannot overwrite it.
Malformed/oversized files, stale loads after edits, superseded requests, and host
disposal are handled before publication. The file picker supports retry after failure.

Seventeen host/persistence/workspace tests pass, including delayed old storage writes,
invalid replacement preservation, intervening edits, and byte-limit enforcement.
The browser regression saves 42, edits it to 99, opens the saved file, verifies 42
after a fresh page reload, and rejects a malformed file without replacing it. App
build and boundary checks pass. Legacy native migration, XLSX migration, and full
production cutover remain open.

## File replacement save-failure verification

New persistence regressions confirm that an opened workbook stays live after its
initial save fails, retry saves that same version without changing history, and
multiple replacements behind an old in-flight write persist only the latest one.
Fourteen persistence/open tests pass. The native browser regression now injects a
storage failure during opening, verifies the opened cell remains visible, retries
the save, reloads the page, and checks the saved cell again. It passes without a
production-code change; this adds integration evidence for the replacement queue.
The remaining format and production migration gates stay open.

## Native envelope separation and migration diagnostics

Shared native format identity, MIME/extension constants, and the public error class
now live in a document-version-independent module. The runtime-v2 adapter no longer
imports the legacy native document parser. Both public entry points retain the same
error-class identity. All 43 native-format tests and the format build pass.

Opening reports distinct localized errors for invalid JSON/envelopes/documents,
unsupported versions, oversized files, and a workbook changed during loading.
Unsupported-version text now covers older as well as newer files accurately. Five
focused host/UI tests, the app build, and boundary checks pass.

Source comparison confirms legacy migration cannot be an envelope-version rewrite:
legacy cell maps carry combined input/value/source/spill data; runtime documents
separate authored cell content from retained results. Runtime documents also require
explicit grid defaults/settings and retained evaluation/Pivot inputs. Legacy native
conversion remains open until these owners are mapped and validated without loss.

## Legacy native cell mapping stage

A private migration stage now translates parsed legacy cell ownership into separate
runtime authored content and cached result records. It preserves literal numeric,
text, boolean and error values, formula text, formatting and annotations, and spill
metadata. Explicit text beginning with `=` stays literal. Spill children contribute
cached values while retaining empty authored content; conflicting authored child
input rejects rather than being discarded. The stage owns input data without
invoking getters and rejects unknown value encodings.

Fixtures serialize real legacy-engine cells and compare their mapped authored and
cached records with equivalent replacement-runtime cells. All 47 native-format tests,
format build and boundary checks pass. This is an internal migration stage, not an
enabled legacy-file importer: complete worksheet/owner mapping and reconstruction
of calculation inputs and retained Pivot results remain required.

## Legacy native worksheet mapping stage

The private worksheet migration stage now composes cell mapping, canonical sparse
coordinates, explicit worksheet grid dimensions, and preserved worksheet metadata.
It separates cached filter visibility from manual hiding and maps the legacy single
range filter to an explicit `default` identity with its header/totals semantics.
Unknown worksheet/filter fields, ambiguous coordinates, out-of-grid cells, and
cell-limit overflow reject instead of silently dropping content.

Real legacy literal worksheets and a range-filter fixture pass through the complete
replacement document loader, including independent filter-visibility validation.
All 50 native-format tests, format build and boundary checks pass. Whole-workbook
metadata/owner mapping, formula evaluation migration and retained Pivot migration
remain open; legacy-file opening is not enabled by these private stages.

## Legacy native workbook draft composition

The private workbook mapper now composes all worksheet stages, preserves sheet
order and identities, moves grid/settings fields into their replacement owners,
and retains names, tables, sheet objects, and custom colors. Grid/setting defaults
are supplied explicitly by its caller. It rejects unknown root/config owners,
invalid catalogs/orders, identity mismatches, and workbook-wide cell-limit overflow.

The draft separately exposes formula locations, legacy Pivot sources/results, and
cached cells/visibility. It does not claim these are verified replacement results.
A real two-sheet legacy fixture with a table, named range, French locale, euro
currency and custom color maps into a document accepted by the replacement loader.
All 53 format tests, format build and boundary checks pass. Formula evaluation and
retained Pivot conversion are still required before enabling legacy-file import.

## Import formula calculation stage

Formula bootstrap calculation is now a private reusable stage, separate from native
cached-result verification. Native reconstruction passes retained evaluation records
and still requires exact cached agreement, grid bounds and dependency-cycle checks.
A future import composition can calculate from an explicit evaluation stamp without
pretending legacy cached values are verified native results. The helper does not
validate all owners or authorize runtime publication.

A regression checks deterministic RAND, dependent formulas and spills after replacing
a legacy-like cached value with 999 and omitting retained evaluation records. Import
calculation rebuilds the values; strict native replay still rejects missing retained
inputs, and the original runtime remains unchanged. All 2,165 runtime tests, 53 native
format tests, runtime builds and boundary checks pass. Complete import composition
and retained Pivot conversion remain open.

## Private workbook import composition

A private import transaction now validates authored owners and complete retained
Pivot captures, calculates formulas from explicit evaluation inputs, settles
visibility/Pivot dependencies, and verifies the result through strict native
reconstruction. Formula caches are excluded from the import input contract. All
stages share one calculation budget and no runtime or notification is published.

Regressions cover deterministic formulas/spills, a numeric manual Pivot capture
retained after its source changes, filter-dependent SUBTOTAL settling, malformed
owners/records/accessors, and exhausted budgets. All 2,169 runtime tests, both runtime
build configurations and boundary checks pass. This transaction is not yet exposed
to adapters; legacy retained Pivot conversion and adapter integration remain open.

## Public adapter import factory

`importWorkbookRuntime` now exposes the validated import transaction through the
same frozen command/snapshot facade as creation and native loading. Its typed input
separates authored data, retained Pivot results, and explicit evaluation inputs.
Preparation finishes before constructing a runtime; rejection returns no runtime
authority. The existing native loader remains strict and distinct.

Public tests verify initial revision zero, detached input ownership, notifications
only for later commands, exact undo, native reloadability, and rejected inputs.
A real legacy-formula mapping fixture now calculates SUM/RAND through this public
factory and reloads its output with the strict native loader. All 2,171 runtime tests,
54 format tests, runtime/format builds and boundary checks pass. Legacy Pivot
conversion and full file-adapter integration remain open.

## Explicit Pivot initialization for legacy imports

Source inspection and a real legacy serialization fixture correct an earlier
migration assumption: native-v1 Pivot persistence stores definition schema v6 and
result revision metadata, but no retained report results or source captures.
Those absent captures cannot be preserved during migration. Native-v2 captures
continue to support exact retention.

The public import contract now accepts an explicit `rebuildPivots` list for owners
whose source format lacks captures. Retained and rebuilt owners must be disjoint
and cover every Pivot; unknown, duplicate and missing identities reject. Selected
reports are initialized and settled before strict native verification. A manual
report rebuilt from changed source cells produces a reloadable native document.
All 2,172 runtime tests, 55 format tests, builds and boundary checks pass. Legacy
Pivot definition/source mapping and file-adapter integration remain open.

## Legacy Pivot definition/source mapping

The private legacy Pivot mapper now preserves range/table source identities,
references and refresh policies, applying the historical manual-refresh default
when absent. It removes only the version-6 definition envelope and computed result
revision from the authored owner, then explicitly selects all legacy reports for
initial rebuilding. Unknown owner payloads, missing sources, invalid revisions and
unsupported definition versions reject.

A real serialized legacy manual Pivot whose source changed from 10 to 99 maps
through the workbook draft and public import factory. Its rebuilt capture contains
99, retains the report/source identities and manual policy, and passes strict native
reload. All 57 format tests, format build and boundary checks pass. File-adapter
integration and broader legacy compatibility coverage remain open.

## Legacy native files reach the replacement host

The replacement native adapter now accepts version-0 and version-1 envelopes,
converts their authored workbook and Pivot owners through the private migration
helpers, and submits the draft through the public runtime import factory. Formula
values and Pivot captures are rebuilt with a fresh host evaluation stamp. Successful
imports return a migration diagnostic; the browser host displays a localized notice
that formulas and Pivot reports were recalculated.

Adapter coverage includes actual legacy serialization for both envelope versions,
strict version-2 re-export/reload, and the everyday-workbook golden fixture. All 59
native-format tests and eight focused app tests pass, along with format/app builds
and boundary checks. The Bun.WebView file flow passes download, reopen, failed-save
retry, reload, malformed-file rejection, and legacy golden-file migration with its
notice and successful local save. Its final assertion uses the replacement tablist's
actual accessible tab controls. Broader legacy corpus compatibility, XLSX migration,
and production cutover remain open.

## Combined legacy owner compatibility

The legacy serializer and replacement importer now share the existing rich workbook
fixture, exercising actual legacy output containing a filtered table, named range,
chart, print settings, conditional formatting, custom color and cross-sheet Pivot.
The migration regression compares complete preserved owner payloads, recalculated
formula value 35, derived filtered rows, all three captured Pivot source amounts,
and exact version-2 reload. All 60 native-format tests and the format build pass.
This proves the combined fixture, not exhaustive compatibility with every historical
owner variation; that broader migration audit remains open.

## XLSX independent domain imports

The XLSX bridge now imports print/protection/comment normalization directly from
core, and Pivot calculation, grouping, source resolution and generated-region
layout directly from the independent Pivot package. These were previously reached
through legacy workbook re-exports. The package manifest, lockfile and boundary
allowlists declare the direct Pivot dependency. The bridge's build target now
matches the ES2022 session/runtime sources reached by its integration tests.

All 97 XLSX bridge tests (including corpus smoke), the bridge build and repository
checks pass. This removes redundant legacy routing but does not complete adapter
migration: its document type, validation normalization, chart resolution and Pivot
persistence translation still use legacy workbook APIs. Replacement import/export
must preserve existing format diagnostics and supported features while consuming
public runtime documents and retained results, before production cutover.

## Independent data-validation domain

The pure validation module now lives in `@msheet/data-validation`, depending only
on core, formula display and formula-language algorithms. It owns normalization,
cloning, condition rewriting, source resolution and input checks. The legacy
workbook module re-exports it, and XLSX consumes normalization directly. No workbook
engine or storage model is used by the new package. Source and manifest boundary
rules enforce its dependencies and browser-free implementation.

Four direct domain tests cover legacy-list normalization/ownership, numeric bounds,
formula-operand rewriting and missing named sources. Those pass alongside all 1128
legacy workbook tests, all 97 XLSX bridge tests, three affected package builds and
repository checks. XLSX still requires document-model, chart-resolution and Pivot
persistence migration before its replacement adapter is complete.

## Independent chart resolution

Range/table/named-range chart resolution and the Bubble durable/visible pipeline
now live in `@msheet/charts`, depending only on core. PivotChart projection lives
in `@msheet/pivot`; its input contains only source fields, result, layout and region,
with no legacy report lifecycle state. Legacy modules re-export the same algorithms.
XLSX imports chart and Pivot projection directly and no longer constructs unused
legacy revision metadata when projecting a PivotChart.

Direct tests verify filtered row provenance and exclusion of Pivot grand totals.
All 53 chart, 122 Pivot, 1128 legacy workbook and 97 XLSX bridge tests pass, together
with affected package builds and repository checks. XLSX's only remaining runtime
import from legacy workbook is persisted Pivot restoration; its document and
persisted-owner types still require migration as well.

## XLSX no longer executes legacy workbook code

Pivot export now validates the persisted definition version and normalizes its
independent Pivot definition directly. The prepared export owner contains only
identity, source, placement and definition, without restoring a legacy report or
carrying result revisions. A regression checks that export leaves owners intact,
is independent of saved result revision counters, and rejects unsupported definition
versions. All 98 bridge tests, bridge build and repository checks pass.

A Bun browser bundle of the XLSX public entry point contains 214 input modules and
zero legacy workbook runtime modules. The codec still accepts the legacy document
shape through type-only imports; this bundle check does not establish replacement
runtime document mapping, retained-result export or production adapter cutover.

## XLSX import into replacement runtime documents

The `@msheet/workbook-xlsx/runtime` entry now exposes `parseRuntimeXlsxWorkbook`.
It reuses the established format feature codec, separates authored cell content from
cached values, maps worksheet filter ownership and Pivot definitions, and submits
an explicit fresh-evaluation import through the public runtime factory. Returned
compatibility warnings remain those of the XLSX feature mapping. No legacy workbook
engine executes, and the produced document passes strict native runtime reload.

Regression coverage exercises stale cached formulas, formula errors, Pivot capture
reconstruction, and five Excel/LibreOffice corpus files covering notes, hyperlinks,
tables/totals, visibility, dates, dimensions and worksheet metadata. All 105 bridge
tests, build and repository checks pass. A browser bundle of the new entry also
contains no legacy workbook runtime modules. Runtime XLSX export, retained Pivot
result handling and browser file-flow integration remain open.

## XLSX retained Pivot export preparation

The XLSX serializer can consume report-specific retained source/definition/result/
layout captures instead of recalculating reports from current cells. Captured
reports use separate cache identities, preventing two reports sharing an authored
source from accidentally sharing different historical captures. Their caches disable
refresh-on-open. Cache source metadata comes from the capture, and missing retained
report data rejects instead of silently falling back to a refresh. Disjoint or
unavailable captured sources use the existing materialized-output warning path.

A regression exports two captures over one source (10 and 99) while the worksheet
contains 99. It verifies separate cache records, refresh flags and the old report's
materialized values. The standalone XLSX reader intentionally validates and discards
cache records, so this check resolves serialized record indexes against decoded
shared items. All 106 bridge tests, build and repository checks pass. Connecting
validated runtime documents to this export path and browser file flow remains open.

## Runtime XLSX adapter import and export

The runtime entry now exports `serializeRuntimeXlsxWorkbook` and the complete
`RuntimeWorkbookXlsxAdapter` contract. Export first validates the committed native
runtime document, then reads sparse visible content and authored metadata through
public snapshot APIs. Formula caches, dynamic-array spills and retained Pivot
captures reach the existing XLSX feature writer. Materialized Pivot cells retain
authored formatting and annotations. No legacy engine executes.

Disjoint hyperlinks retain exact membership through collision-free XLSX defined
names. Worksheet filter limits, historical rule/name bindings, hidden total
overrides and disjoint chart references produce explicit compatibility warnings.
Visible total overrides are emitted as displayed content; import now reconstructs
unconfigured total-row overrides rather than rejecting them against regenerated
labels. This fixes an actual round-trip failure for a directly edited total of 19.

All 111 bridge tests, the bridge build, repository checks and browser-target bundle
inspection pass. Coverage includes formula/error/spill caches, invalid native-result
rejection, manual Pivot value 10 over source 99 with formatting, disjoint hyperlinks,
multiple-filter visibility, table-total overrides and five Excel/LibreOffice files
through import/export/re-import. The runtime bundle contains no legacy workbook
runtime modules. Browser registration, open/download warning presentation and
production cutover remain open; this does not establish exhaustive format parity.

## Replacement browser native/XLSX file flow

The host now owns a native/XLSX format registry with lazy XLSX adapter loading.
Generic file-open/download helpers replace the native-only names. Selection uses
case-insensitive XLSX extensions or its MIME type, and native remains the default.
Open retains byte limits, stale-version rejection, supersession and disposal checks.
Downloads capture their committed document before asynchronous adapter loading.

The replacement workspace accepts both formats and exposes Download as XLSX beside
native Save a Copy. Open/download diagnostics appear in a collapsible compatibility
notice with worksheet context, independently of local-save errors. A newer workbook
cannot receive diagnostics from an older download. Native legacy migration retains
its localized recalculation notice.

Eleven focused app tests, app build, repository checks and the Bun.WebView file
flow pass. The browser check covers native save/reopen, failed autosave and retry,
reload, malformed native input, legacy migration, XLSX download, an intervening edit,
XLSX reopen and successful local save with compatibility notices. The fixture sets
one explicit column width to make the warning path deterministic. Production remains
on the legacy host; broader UI parity and production cutover are still required.

### Replacement workspace Find/Replace

The replacement workspace now opens Find and Replace from its toolbar and dispatches the public session search commands. Shared panel presentation receives display language explicitly; only the legacy wrapper subscribes to the legacy UI language hook. Closing the panel restores grid focus. Integration coverage runs with legacy store loading forbidden and verifies replacement, close/reopen, and focus restoration. Existing panel tests cover delayed responses, changed criteria, duplicate requests, and calculation-limit errors. Go To and keyboard entry points are covered by the subsequent integration below.


### Replacement workspace navigation dialogs

Go To and Go To Special now bind to the replacement session's public navigation commands and read model. Shared presentation receives display language explicitly, including the nested Special dialog; the legacy wrapper retains its existing hook. Workspace integration tests forbid loading the legacy store and verify address navigation, constants selection, dialog closure, and grid focus restoration.

Workspace keyboard entry points open Find (Ctrl/Cmd+F), Replace (Ctrl/Cmd+H), and Go To (Ctrl/Cmd+G or F5). These chrome handlers leave text fields, active dialogs, composition, and modified variants alone. Opening a navigation/search panel through these shortcuts closes the other panel and the fill-series dialog.

### Replacement workspace settings

The replacement workspace exposes the existing settings form through a shared, legacy-store-free view. Applying the form awaits the session settings command, preserves rejected drafts, disables duplicate submissions, and restores grid focus after success. The browser host loads and saves display language through the existing UI preference helper; workbook locale and function language remain durable workbook settings. UI tests cover successful settings changes with exact undo, rejection without preference changes, and workspace opening/closing. The production shell's focused settings tests also pass with the shared form.

### Browser navigation and settings verification

The replacement browser smoke suite now exercises paste → keyboard Replace All → grid focus return → keyboard Go To → settings apply → autosave → reload with French UI preferences. Screenshots verify the settings dialog and restored workspace. The shared settings form now stays within the dynamic viewport and scrolls internally; a 480×600 browser regression verifies its Apply button remains reachable and restores grid focus after a real click. These checks cover the new navigation/settings flow, not full production cutover.

### Replacement conditional-format management read model

The replacement session now exposes immutable conditional-format rule management data: ordered rules, selection intersection, formatted ranges, settings/custom colors, protection/editing availability, and captured remove/reorder/clear commands. Range parsing follows the workbook formula separator and active sheet bounds; create/update command construction captures the active worksheet and requested or selected ranges. Tests cover navigation after descriptor creation, exact undo, partial-range clearing, and protection revalidation. The replacement panel, duplicate semantics, Pivot scope presentation, and formula-reference editing still require integration.

### Conditional-format duplication preserves captured semantics

The runtime now owns a conditional-format duplicate command. It allocates a fresh identity and inserts the copy immediately after its source, retaining historical formula binding programs, formula anchors, Pivot scope and retained Pivot formula basis. Missing owners, protection, calculation limits and failed batches reject without consuming identities or publishing partial state. Public-runtime tests cover structural binding retention, exact undo/redo, strict reload, Pivot capture preservation, and identity rollback. Session descriptors expose duplication; rule-management availability now matches the runtime's definition-protection rule, including when a protected sheet allows ordinary cell formatting.

### Conditional-format editor async lifecycle

The shared rule editor accepts synchronous legacy results and asynchronous replacement commands. It captures each submission, blocks duplicates, preserves rejected drafts with localized feedback, and ignores stale settlements after close/new/edit or unmount. Pending submissions disable draft fields and Apply. The editor's language is explicit rather than subscribing to the legacy store. Three new hook tests use the actual rule-form hook to verify rejection/retry, overlapping lifecycle changes, and thrown/rejected commands; the existing conditional-format form and production-panel tests continue to pass. The replacement panel binding remains outstanding.

### Shared conditional-format presentation language

Nested conditional-format form and list controls now receive app display language through a dedicated presentation context. The legacy panel supplies its current UI preference; a replacement panel can supply its own without loading the legacy store. The shared display-format picker has an explicit-language view and a thin legacy wrapper. A store-blocking DOM test verifies French nested controls and popup menus, then updates an open menu to English without changing workbook formatting settings. Existing rule-form, editor and production-panel regressions pass.

### Conditional-format editor semantic reads

Immutable workbook snapshots now expose bounded conditional-formula draft normalization and authored-formula localization using the captured function registry and dialect. Draft and authored inputs are distinguished so canonical comma-separated arguments are not reinterpreted as French input. A second reader resolves Pivot value scopes from retained measure coordinates or explicit scope identities and returns owned measure/report labels. The session panel read model exposes the active cell's scope option. Public-read tests cover French formulas, malformed input, calculation limits, retained scope labels after deletion, and unknown measure/owner identities. This is preparation for the panel binding; external reference highlighting and the replacement panel still remain.

### Session-owned panel reference highlights

The replacement session now owns transient conditional-format reference sources, with explicit worksheet/origin identity and owned range or formula input. Setting or clearing them publishes only session state, leaving workbook versions and history unchanged. The shared highlight read model prioritizes cell-edit references, resolves compact panel ranges/formulas through the bounded runtime reader, preserves source ownership across navigation, and suppresses missing owners. The renderer consumes this read model directly.

Frozen-pane regression coverage exposed reference outlines being assigned to one pane. References now emit their outer edges for each canvas pane, which clips them without introducing internal border lines. Tests cover million-row compact ranges, input ownership, old snapshots, deleted sheets, read limits, editor precedence and frozen-pane rendering.

### Replacement conditional-format panel integration

The replacement workspace now opens the shared conditional-format panel with explicit session data, commands, and display language. Its session-owned editor retains the rule's worksheet and selection while users navigate to pick references on another sheet. Formula normalization, reference labels, Pivot scope reads, rule commands, and highlight cleanup use replacement APIs. Shared inspector presentation no longer requires a legacy-store subscription; the production panel remains a thin legacy wrapper around the same form.

Asynchronous rule commands disable repeat submissions and report failures without discarding drafts. Editor subscriptions and highlight ownership are cleaned up across panel closure, session replacement, and React Strict Mode. Tests cover cross-sheet reference ownership, disposed owners, actual create/edit/duplicate/delete commands and undo. The 1,187 session tests and 55 focused app tests pass, along with session/app builds and the repository check. A real-browser regression verifies rule creation, duplication, deletion/undo, autosave/reload and grid focus restoration; its screenshot confirms the styled cell and side panel. Full production cutover and the remaining feature panels are still outstanding.

### Replacement data-validation selection commands

The runtime now exposes `dataValidation.clearRanges`, using the existing bounded coverage-subtraction implementation to preserve surviving formula bindings and anchors. Command preparation validates worksheet/range ownership and geometry, applies definition protection, avoids identity allocation, and publishes through ordinary atomic history. Public-command tests cover reversed ranges, retained formula behavior after structural row deletion and strict reload, exact undo/redo, untouched coverage, malformed inputs, failed batches, protection and calculation limits.

The session now supplies an owned validation selection read model with active-rule precedence, intersecting rules, localized range labels, command availability and a captured partial-clear descriptor. Create/update descriptors capture their worksheet, ranges and definition data. Session tests verify cross-sheet navigation after capture, exact undo, immutable drafts, editing/protection availability and runtime revalidation. All 2,180 runtime tests and 1,189 session tests pass, as do their builds and the repository check. The replacement validation dialog, dropdown and feedback integration remain outstanding.

### Shared validation dialog and asynchronous command lifecycle

The validation dialog now has an explicit-language view with supplied read data, semantic command ports and browser focus callbacks. The production wrapper obtains its language through the existing focused model hook. Nested reference controls can render without the legacy store. Apply and Clear await commands, prevent duplicate submissions, preserve rejected drafts, handle thrown/rejected operations and ignore settlements after closure or unmount. Clear no longer closes unconditionally on failure. The form disables fields while pending and scrolls within the viewport.

Three new DOM regressions block legacy store loading and cover duplicate submission, rejected draft retry, thrown/rejected clears and stale settlements. The existing 60 shell regressions also pass with the shared dialog. Replacement session draft/source services and workspace mounting remain to be connected.

### Replacement validation dialog integration

The replacement workspace now opens the shared validation dialog. A session-owned editor captures its target worksheet/selection while reference picking visits other sheets, normalizes numeric/date/time/formula drafts with workbook settings, supplies scoped names and authored operand labels, and dispatches commands. The session directly uses the headless data-validation domain package for draft normalization; its dependency boundary explicitly permits that package.

The runtime's new `dataValidation.apply` command atomically replaces selected coverage while preserving outside rule portions. Reapplying a rule can retain its source formula/name bindings instead of silently selecting a shadowing name after a move. A bounded snapshot `dataValidation` reader uses the same retained-name resolution as enforcement and exposes rule/list data for dialog and future dropdown use. Source-read resource failures remain visible without preventing the dialog from correcting the rule.

Validation includes the 2,183-test runtime suite plus a focused apply rollback/protection regression, 1,194 session tests, 12 focused app tests, runtime/session/app builds and the repository check. A real-browser test verifies create → autosave → reload → reopen → clear → undo → reopen, with focus restoration and a reviewed screenshot. Dropdown, checkbox and validation-feedback presentation still need replacement-grid integration; full production cutover remains incomplete.

### Replacement validation list controls

The grid now renders a validation list dropdown from a cached session read model and renderer-owned trigger, menu and message rectangles. It respects merge anchors, hidden/offscreen cells, editing state, frozen panes, protected cells and scrollbar boundaries. The trigger follows a merged cell's right edge when the merge crosses a frozen column. Input help and source-read failures are presented beside the cell.

Choosing a value dispatches a session command that revalidates the captured rule, merge owner and current list values when dequeued, including for permissive validation rules. Source changes, rule removal and editing races reject without overwriting another cell. Menu keyboard navigation, Escape/Tab focus, rejected-operation retry, duplicate submission and late completion are handled app-side; wheel events inside menus no longer scroll the grid.

The 1,197 session tests, 464 renderer tests and 23 focused app tests pass, with additional focused merged-pane/focus checks after refinement, all affected builds and the repository check. The expanded browser flow verifies list selection and persistence plus checkbox creation/toggling through the dialog; the dropdown screenshot was reviewed. Checkbox rendering already existed and is now verified with dialog-created rules. General validation warning/rejection feedback and non-list input-help presentation remain outstanding.

### Replacement validation outcome feedback

The session now exposes transient validation feedback for rejected transactions and accepted warnings. Runtime issues carry the actual candidate rule constraint, so a rolled-back batch still reports the rejecting rule correctly. Permissive rules stay silent. Feedback does not enter workbook history; new commands and history transitions clear it, and dismissal IDs prevent an older notification timer from clearing a newer message.

The replacement workspace presents localized error/warning messages, custom rule messages and source failures without duplicating its generic command error. Rejected edits retain their draft; warning edits retain their committed value. The full runtime suite (2,184 tests), session suite (1,201 tests), 10 focused app tests, affected builds and repository checks pass. A real-browser test verifies rejected paste leaves the cell empty and warning paste commits the value with visible feedback; its screenshot was reviewed. Non-list input help, remaining feature panels and production cutover remain open.

### Validation input help across rule types

The session validation-control read model now supports both list choices and input help for other rule types. It uses the same last-rule precedence and merge ownership as validation enforcement, keeps captured snapshots stable, and suppresses empty help and help during editing. The renderer positions help independently of dropdown-button visibility, including a partially visible cell at the viewport edge. React renders a dropdown only for list rules.

The complete session suite (1,202 tests), renderer suite (465 tests), 24 focused app tests, affected builds and repository check pass. The browser validation flow now creates checkbox input help and verifies it appears beside the checked cell without a list dropdown; its screenshot was reviewed. Remaining feature panels and production cutover remain open.

### Shared chart object presentation

Chart object content is now a store-independent view with explicit display language, supplied chart geometry and a narrow object identity/pivot-field model. The legacy wrapper retains its language subscription; print rendering imports the shared content directly and passes its display language. New DOM coverage blocks legacy store loading and verifies localized empty states, ready chart content and pivot field command dispatch.

The existing chart UI suite exposed an outdated expectation that extra series values were discarded when category labels ran out. The point-data contract intentionally preserves those samples. The UI assertion now verifies the extra value, and the English/French editor hint describes the source-label count without incorrectly claiming fewer plotted points. All 23 focused chart UI tests, the full 1,202-test session suite including the point-data contract, the app build and repository check pass. Replacement chart object placement/selection, chart editor services, pivot panels and production cutover remain outstanding.

### Replacement grid chart objects

The replacement grid now mounts chart content from renderer-owned anchor placement, viewport clipping, zoom, stacking and frozen-anchor behavior. Offscreen charts are culled before reading data. Session chart reads cache samples and their value-cell format by immutable workbook version, expose resource failures without mutating state, and provide protection-aware deletion commands. Catalog read failures leave the cell grid available.

Object selection is transient session state. Cell selection, editing, worksheet changes and object removal clear it. Chart pointer/focus events select the object without selecting underlying cells; Delete/Backspace dispatch its deletion command and Escape restores grid focus. Undo restores deleted chart content. Rendering consumes the runtime's point data directly, including compact split sources, through the shared chart presentation API.

The full session suite (1,206 tests), renderer suite (466 tests), 24 focused app tests, affected builds and repository check pass. A browser test imports a native chart workbook, reloads persisted data, selects/deletes the chart and restores it with Undo. Screenshot review caught and corrected a default axis format that initially printed “General”; the test now checks numeric ticks and the corrected screenshot was reviewed. Chart insertion/editing, movement/resizing, pivot field controls, other sheet objects and production cutover remain outstanding.

### Replacement chart insertion

The workspace toolbar now inserts charts through a session command with a captured workbook revision. Session chooses source range/orientation, expands a single cell to its current region, recognizes an exact pivot result, allocates a unique display name and supplies availability. Renderer chooses an unzoomed anchor beside the source, avoiding existing objects. The command rejects stale revisions, hidden targets and editing races; successful creation selects the chart only if navigation has not superseded the request.

The button blocks duplicate submissions and ignores asynchronous settlements from an old session or unmounted host. Selected chart content receives DOM focus, making immediate Delete operate on the object. Blank selections create an empty chart for later source editing. Pivot-result sources continue following report movement.

The full session suite (1,209 tests), renderer suite (467 tests), 31 focused app tests, affected builds and repository check pass. Browser checks cover both native import and toolbar insertion, including focus, numeric samples, autosave and reload; the insertion screenshot was reviewed. Chart editing, movement/resizing, pivot controls, other sheet objects and production cutover remain open.

### Replacement chart movement and resizing

Charts now support pointer movement and eight resize handles. Interaction owns pointer identity and gesture deltas; renderer derives preview rectangles, handle placement, zoom conversion and durable anchors from the captured frame. Session applies an anchor-only command while retaining the existing chart definition. Revision checks reject stale gestures, and source removal, hidden worksheets, editing and object protection are enforced before mutation.

Previews do not create history. Pointer release commits once; Escape, cancellation, capture loss, selection changes and frame invalidation discard the preview. Other pointers cannot complete the active gesture. The app owns capture/focus mechanics, and gestures pause while a prior submission is pending.

The session suite (1,210 tests), interaction suite (76 tests), renderer suite (468 tests), 32 focused app tests and a focused foreign-pointer regression pass, together with affected builds and repository checks. Browser tests verify moved/resized chart previews and persistence after reload, with a reviewed screenshot. Browser drag events are synthetic and bypass native capture registration; native event handlers and pointer-ownership behavior are covered by the integration tests. Chart editing, pivot controls, other sheet objects and production cutover remain open.

### Chart editor presentation services

Nested chart series/axis controls now read an explicit app-language context; the legacy panel supplies its current language. The controls can be used without importing the legacy store. A focused DOM test checks French/English axis presentation and unchanged semantic option patches, alongside the existing chart UI suite.

The replacement session now accepts revision-checked chart presentation patches for title/visibility, legend, axes, data options/labels and style. Group updates preserve unspecified settings; explicit null resets a group or axis. Source/type changes are excluded from this command. Unknown fields/axes and invalid values reject atomically, while source membership (including split areas), series specifications and object placement survive valid edits. Chart creation/type/source and series editing retain separate semantic responsibilities.

The 1,212-test session suite, 22 focused app tests, session/app builds and repository check pass. Replacement editor panel binding and its asynchronous form lifecycle remain to be implemented, along with source/type/series commands, pivot controls, other objects and production cutover.

### Shared chart editor panel

The complete chart editor UI is now a separate view with explicit model, selection snapshot, capture/restore service, display language and DOM focus callback. The legacy wrapper supplies its existing session hooks. The view uses the store-independent inspector header and chart control language provider, retaining its existing source, series and customization UI.

A DOM regression blocks legacy store loading, renders a real chart read model, submits a title command and verifies that range picking retains the panel when object selection disappears, then restores the captured selection on Escape. The 21 existing chart UI regressions pass, and the new standalone panel regression, app build and repository check pass after test cleanup. Its command ports remain synchronous; asynchronous lifecycle handling and replacement session binding are still required before mounting it in the replacement workspace.

### Asynchronous chart range submissions

The shared editor now accepts synchronous or asynchronous source/category/series range commands. Deferred commands keep the draft and selection capture until confirmed success, suppress duplicate submission, expose busy state, and retain invalid drafts for retry after false results or rejection. Cancellation, newer text, command-service replacement and unmount invalidate pending UI settlements. Existing synchronous command behavior remains supported. A request already admitted by a session is not cancelled by invalidating its UI settlement.

Seven deferred-command DOM cases cover success, false/rejection with retry, newer text, service replacement, cancellation and unmount. Together with the standalone view and existing chart regressions, 29 focused tests pass across the final runs; the app build and repository check pass. Other editor command ports, replacement read models and session source/type/series services still need integration before the replacement workspace can mount the complete editor.

### Remaining chart command ports

All chart mutation callbacks now accept boolean or Promise<boolean> results through an explicit panel model. A shared app hook observes pending commands, reports thrown/rejected commands with localized text, and suppresses late settlements after the command service or chart owner changes or the panel unmounts. Read/selection/highlight callbacks retain their synchronous contracts. False results retain their existing no-change meaning; range editing also marks its draft invalid.

Series move/remove commands share a pending guard and update expansion only after confirmed success, preserving a subsequently changed expansion. DOM tests cover duplicate suppression, rejected structural edits, successful retries and synchronous title failure/recovery. The 31 focused chart tests pass across final runs, along with the app build and repository check. Replacement session editor read models and source/type/series semantics remain outstanding before mounting the full panel in the replacement workspace.

### Replacement chart source editing

The replacement session exposes revision-checked commands for replacing/clearing a chart source, setting a picked rectangle, changing source orientation and setting/clearing category references. Source replacement resets source-dependent category/series mappings while retaining presentation, object identity and placement. Category edits retain series definitions. Split source/category membership stays explicit; category areas must each be one-dimensional. PivotChart source editing remains controlled by its PivotTable. A cached semantic source read model exposes authored membership and editing availability without resolving chart data.

Four integration tests verify exact split membership and values, captured caller inputs, retained snapshots, exact undo, picked-range normalization, orientation/reset, table/named/Pivot sources and report movement, PivotChart locking, and atomic invalid/stale/editing/protected rejection. All 1,216 session tests, session/app builds and the repository check pass. Complete editor read models, type/series commands and replacement panel binding remain to be implemented.

### Complete series definitions and presentation editing

The runtime now exposes retained chart series definitions independently of visible samples. Inferred definitions include hidden series and later series omitted by Pie rendering; authored definitions retain exact range areas. Implicit Bubble charts identify the Y presentation slot while preserving all three X/Y/size roles. Source-matrix classification is shared with chart-data reads, including the existing reader during Bubble rendering, and remains budgeted and read-only.

The session accepts revision-checked series presentation patches for name overrides, color, style, axis group and series type. Ordinary targets use retained presentation indexes; PivotChart targets use semantic keys. Implicit Bubble edits address its logical Y presentation without materializing or losing auxiliary roles. Source references, sibling definitions, object metadata and exact undo are preserved. Unsupported fields/combinations, stale revisions, editing and protection reject atomically; combination type changes reconcile axis assignment.

Three runtime tests and four session integration tests cover hidden/Pie definitions, split authored references, retained snapshots, read limits, Bubble role stability, captured patch values, combo/reset behavior, invalid/stale/protected edits, exact undo and semantic Pivot identity through report movement. All 2,187 runtime tests and 1,220 session tests pass, together with runtime/session/renderer/app builds and repository checks. Series role/name-cell editing, structural add/move/remove, whole-chart type transitions, complete editor read models and replacement panel binding remain outstanding.

### Chart series structure and role editing

The replacement session now supports adding, moving and removing ordinary chart series, replacing Y/X/size references, and switching between literal, cell-bound and automatic names. Commands retain hidden and unrepresented definitions, exact split references, and effective series colors/styles through ordering changes. Pivot-managed data/order remains locked. Invalid targets/ranges, removal of the last series, stale revisions, cell editing and protection reject without publication.

The runtime exposes exact unfiltered implicit Bubble role references, including split areas, blanks and hidden cells. Source category classification now remains stable when those roles become explicit; it no longer changes merely because a series definition was authored. Role edits/addition materialize one logical Bubble series from its three retained roles and preserve the original source. Name edits can retain the implicit role layout. Rendering and session authoring share style merging and color fallback helpers.

Five session tests cover Bubble sample/category preservation, split values, live name cells/reset, hidden-series reordering with styles/colors, exact undo, invalid/stale/editing/protection handling and Bubble add/move/remove. Runtime cases cover split Bubble role references in both orientations; Pivot tests also reject structural edits. All 2,189 runtime tests, 1,225 session tests and 53 chart tests pass, with relevant builds and repository checks. One concurrent session run timed out in an existing 5,000-row autofill test; the final isolated full run passes. Whole-chart type transitions, full editor read models and replacement panel binding remain outstanding.

### Chart-type transitions and retained source layout

The session now supports revision-checked whole-chart type changes. Pie chooses the first currently visible durable series while retaining dormant definitions and their effective colors/styles. Returning to Bubble restores canonical inferred role order; explicit split values, auxiliary roles and name bindings remain authored. Combination overrides reconcile to the destination family's axis/type capabilities. Pivot Pie selection is stored by semantic identity and survives measure reordering; a missing selected identity stays empty rather than silently selecting another series.

Range chart sources can retain `layout: "bubble"`, separating numeric role-band interpretation from the visual chart type. This prevents headerless Bubble-to-Pie changes from treating a numeric sample as a header or shifting its labels. The strict runtime decoder, sparse matrix reader and native adapter preserve the layout. The source-definition read exposes exact role/category/name references for adapter use. Runtime XLSX export materializes those references for other visual types; the generic bridge now supports charts whose series all have explicit value references without requiring an artificial main range. Existing disjoint-reference and Pie dormant-series compatibility limits still apply.

Five session tests cover visible Pie selection, dormant restoration, headerless/blank/hidden samples, explicit split roles, combo normalization, atomic guards and semantic Pivot reorder/removal. Runtime tests cover split source layout in both orientations and strict reload/validation. Native and XLSX round-trips verify values and labels through the public loaders. All 2,191 runtime, 1,230 session, 112 XLSX bridge and 61 native tests pass, as do relevant builds and repository checks. Full editor read models, reference-picker/session binding and mounting the panel in the replacement workspace remain outstanding, along with the remaining production cutover work.

### Chart category colors

The replacement session now owns Pie and Doughnut category color commands and a cached category read model. Categories retain their unfiltered source indexes, so hiding a slice does not redirect its color edit to another slice. Reset removes only the color override and preserves fill, line and marker metadata, exposing the existing fill or palette fallback. Commands use revision checks and the existing editing/protection guards. Empty or unreadable chart data disables editing without preventing other object operations.

Three integration tests cover hidden category identity, owned retained read models, style preservation, reset and exact undo, invalid/stale/protected edits, empty charts and read-budget failures. All 1,233 session tests pass, along with session/app builds and repository checks. Full editor read models, reference-picker binding and replacement panel mounting remain outstanding; this completes the category command surface, not the production cutover.

### Chart series editor read model

The replacement session exposes cached, owned series editor entries with durable command targets, type/axis capabilities, effective colors/styles, exact source references, and revision-bound reset/move/remove descriptors. Hidden and dormant ordinary series remain present. Implicit Bubble exposes its one logical Y presentation and all three raw roles. Pivot entries target semantic identities and disable source/order edits. Editing, protection and bounded read failures disable the relevant commands.

The runtime's complete series definitions now include ordinary source vectors and category references as well as retained Bubble layouts. Split references stay split, and source indexes retain precedence over dormant explicit value references. Ordinary series names resolve through the shared runtime label reader even when Pie does not render that series. The editor keeps authored definitions separate from effective styling.

Two runtime orientation cases and five session integration tests cover split membership, dormant live names, hidden/Pie definitions, Bubble roles, indexed precedence, Pivot style/identity, command dispatch, retained snapshots, undo, protection and read limits. Full runtime/session suites pass at 2,193/1,238 tests; final focused tests pass after the source-name lookup and Pivot style refinements. Runtime/session/app builds and repository checks pass. The full panel model, source catalogs, reference-picker binding and replacement panel mounting remain outstanding.

### Chart source catalog

The session now provides cached source choices with revision-bound selection commands for tables, static names and retained Pivot results. Name resolution uses the chart owner's worksheet scope even while the grid visits another sheet; local names shadow workbook names. Computed/unresolved names are excluded. Static multi-area names preserve every area and sheet identity. Source-read failures are reported per name or Pivot catalog, while independent table choices remain available. Source commands accept immutable references so descriptors can be dispatched directly.

The runtime exposes owned Pivot report identity and retained result extents without workbook serialization, cell materialization or refresh. Catalogs follow report placement changes and retained snapshots remain unchanged. Cross-sheet chart vectors no longer attempt to manufacture a single-sheet editable reference: the source name retains its exact multi-sheet membership and chart data stays readable.

Three session integration tests cover name shadowing during sheet navigation, executable table/name/Pivot choices, stale revisions, editing guards, split cross-sheet names and moved reports. Runtime tests cover retained report metadata and cross-sheet series metadata. The full session suite passes 1,241 tests; the runtime suite passes 2,193 tests before the two added regressions, with all 10 final focused runtime tests passing. Runtime/session/app builds and repository checks pass. Full panel composition, reference picking and replacement mounting remain outstanding.

### Composed chart editor data and reference input

The replacement session now composes presentation defaults, type-choice commands, colors, source/catalog data, complete series and circular categories into one cached editor read model. It follows the selected chart by default and accepts an explicit chart identity during cross-sheet reference picking. All command targets retain the captured workbook revision. Read failures remain explicit, with unavailable counts represented as null; presentation and source repair controls remain available independently of failed data reads.

The chart reference parser accepts exact ordered/repeated areas, absolute references, scoped static names and quoted worksheet names. It validates every area against its worksheet and rejects cross-sheet role vectors without collapsing them. Source rectangles, one-dimensional role areas and exact single-cell name references have separate validation. Local reference formatting round-trips with explicit worksheet identity retained by the caller.

Thirteen new tests cover editor composition, cached ownership, selected/explicit targets, executable type choices, undo/stale revisions, protection, read limits and reference parsing/formatting. The full session suite passes 1,254 tests; all 18 final focused tests pass after adding explicit unavailable counts. Session/app builds and repository checks pass. The shared panel still needs its replacement binding, exact-reference submission path and reference-highlight integration before production mounting.

### Shared chart reference submission

The shared chart panel accepts a replacement reference-command service and submits raw text, explicit worksheet identity and displayed series position to it. The session prepares revision-bound commands from those drafts, preserving split areas and resolving the displayed Bubble entry to its durable Y slot. It handles source/category/value/X/size/name-cell edits, explicit category/auxiliary resets and adding series. New-series options copy only supported name/color fields. The panel preserves existing asynchronous draft, duplicate-submission and selection-restoration behavior, and ignores settlements from a replaced reference service.

Four session tests cover exact-source execution and undo, stale revisions, Bubble role preservation, invalid cell/vector drafts, editing guards and supported new-series options. A DOM integration test submits split text through the replacement session and verifies resulting chart values, then verifies invalid input stays in the field without publication. Another DOM case replaces a pending reference binding. All 1,258 session tests pass; 32 combined chart DOM tests pass before the added replacement case, and all 12 final shared-panel tests pass. Session/app builds and repository checks pass. Full replacement presentation binding, exact reference highlights and production mounting remain outstanding.

### Session-owned chart reference highlights

Chart editor references are now transient session state. The session derives solid background outlines from exact category/series/name references and dashed draft outlines from the chart reference parser. Split areas remain separate; cross-sheet source names retain each worksheet's area. Draft outlines suppress the selection overlay. Cell-edit references retain priority, clearing the chart reference restores other panel behavior, and missing/deleted owners become inactive. Source-range drafts stay compact even when chart data exceeds its read budget.

The shared panel can forward its chart owner and reference draft to this service. It clears the service on replacement/unmount and avoids clearing/reinstalling highlights merely because a read model updates. The existing renderer consumes the resulting compact references and their line/selection metadata mechanically.

Four session tests cover exact outlines, ownership/idempotent publication, workbook/history isolation, navigation, cell-edit priority, invalid drafts, deleted owners, multi-sheet names and large-source picking. A renderer integration test verifies separate dashed outlines and selection suppression; the shared-panel test verifies forwarding and cleanup through the actual session. All 1,262 session tests, 469 renderer tests and 12 shared-panel DOM tests pass, together with session/renderer/app builds and repository checks. Full presentation binding and mounting the replacement chart editor remain outstanding.

### Replacement data in the shared chart panel

The session now adapts the composed editor model to the shared panel's immutable contract. Split sources and role ranges retain comma-separated area text, with no fabricated single-range envelope. Bubble retains its durable Y index in one displayed row. Category references keep their own worksheet identity, and named-source choices expose every referenced worksheet. Manual names, effective series styling, source options, presentation defaults and read-failure counts remain session-derived.

The shared panel and series rows accept immutable models from either session implementation. Protected models disable the editor fields, while close/navigation controls remain available. Data-read failures use a localized message, and unavailable counts do not produce misleading mismatch hints. The replacement DOM integration test now obtains all presentation data directly from the new session, removing its legacy engine fixture.

Three session tests cover complete/split data, snapshot ownership, manual names, Bubble roles and cross-sheet categories/names. The panel test additionally covers French read-error presentation and protected controls. All 1,265 session tests pass; 33 combined chart DOM tests pass before the final presentation case, with all 13 final shared-panel tests passing. Session/app builds and repository checks pass. The remaining chart step is the complete command/host binding and mounting it in the replacement workspace, followed by browser verification.

### Mounted replacement chart editor

The replacement workspace now opens the shared chart editor for selected charts. A stable session-owned editor service supplies presentation and reference commands, maps displayed series positions to durable targets, rejects stale revisions, and restores captured selection after range picking. React owns mounting, focus and close behavior. The editor retains its chart owner while the user picks a range on another worksheet, and cleanup removes only that editor's highlights. StrictMode remounts and snapshot publications preserve the reference submission lifecycle.

Three service tests cover presentation changes, stable ports, stale revisions, disposed owners, Bubble role targeting and selection restoration. A workspace DOM test edits a title, picks a source on another sheet, restores the original active cell and selected chart, then closes the editor and checks highlight cleanup. All 1,268 session tests and 10 final workspace DOM tests pass. Session/app builds and repository checks pass. Both chart browser tests pass, including title editing, moving/resizing, reload persistence, imported-chart deletion and undo; the resulting screenshot was visually inspected.

This is mounted in the replacement development workspace. Production cutover remains open. PivotChart conversion is explicitly unavailable until a replacement command preserves its semantic series and category mapping; the disabled control is not a completed conversion implementation.

### Chart editor workbook replacement lifecycle

The chart host now binds its editor to both session identity and chart ID. Replacing a workbook that reuses an object ID drops the previous editor before rendering the new session. Child highlight cleanup tolerates an already retired workbook, and disposed close callbacks cannot close the replacement panel. Closing a live editor still succeeds when range picking has already cleared object selection.

A DOM regression replaces the workbook with an identical chart ID while the retired host rejects reads, then edits the new title and verifies the first workbook remains unchanged. Removing the session identity guard reproduces the failure in the old editor's read method. Session coverage also checks closing with no selected object. PivotChart conversion remains open: the ordinary pivot-result reader interprets rendered report cells, whereas a semantic PivotChart derives categories and series from the retained pivot tree; simply flipping the flag is not a fidelity-preserving conversion.

### Replacement PivotTable inspector data and management commands

The runtime exposes a focused PivotTable inspector query containing authored report/source metadata and a separate retained definition, effective field schema, result/source revisions, semantic locale and current report extent. It does not return source records or rendered cells and never refreshes implicitly. Manual source changes remain distinguishable from the retained result, and captured reads preserve their original metadata after refresh, movement and deletion.

The session selects an inspector owner from the active report cell or an explicit identity retained during cross-sheet navigation. It supplies revision-bound refresh/delete descriptors and accepts rename commands. Admission rechecks the visible owner, editing state and PivotTable protection permission before dispatch through the existing command/history owner. A source-change refresh is undoable back to the exact stale retained document.

Two runtime tests cover metadata shape, ownership, missing/inherited identities, manual staleness, refresh, movement and deletion. Four session tests cover active/explicit ownership, editing guards, stale rejection, refresh undo, rename/delete undo and protected command rejection. All 2,197 runtime tests and 1,272 session tests pass, together with runtime/session/app builds and repository checks. The replacement PivotTable panel and field editing remain to be connected; this is their headless data and basic management foundation.

### Replacement PivotTable field placement

The session now prepares add, move, reorder and remove commands for rows, columns, values and item filters. Commands target field/item identities and a captured workbook revision. Numeric values default to Sum, other field kinds to Count; new measures and filters receive unique identities and captions. Reordering preserves the existing measure/filter object. Cross-area movement creates the destination entry and prunes only features whose axis or measure owner has disappeared, including grouping, sort, subtotal, no-data, value-filter and value-calculation references.

The inspector read model supplies source-field choices, area entries and add/remove/reorder/move descriptors. The runtime distinguishes retained source fields from effective grouped fields so derived grouping identities do not become ordinary source choices. Session now declares a direct dependency on the headless Pivot domain for canonical grouping identities, with corresponding manifest/lockfile and boundary-contract entries.

Six session tests cover numeric/text defaults, duplicate filters and axes, unique identities/captions, exact undo, stale descriptors, measure identity preservation, axis-feature pruning, grouped-field movement/removal and measure-dependent rules. The panel still needs to consume these commands; aggregation/settings/filter/grouping editors and the remaining production cutover are not complete.

### Mounted replacement PivotTable field panel

The replacement workspace opens a PivotTable inspector for the active report and offers a toolbar control to reopen it. The panel consumes session descriptors for adding, moving, reordering and removing fields across all four areas, plus rename, refresh and delete. It shows a localized manual-source-change notice, retains rejected name drafts, guards duplicate submissions and ignores settlements from replaced workbook owners. Inspector navigation uses a lightweight active-report query rather than materializing field metadata just to identify the selected report. The nullable inspector API now states its missing-owner result accurately in its public type.

Three DOM tests cover StrictMode workspace edits/refresh/delete/undo/reopening, French rejection feedback, duplicate clicks and replacement during an outstanding operation. All 13 combined panel/workspace DOM tests and 1,278 session tests pass. Session/app builds and repository checks pass. A Bun.WebView test imports a native PivotTable, renames it, adds a measure, moves an axis, reloads persisted edits, deletes and restores it with undo. It also checks scrolling to the last measure; both top and scrolled screenshots were visually inspected.

The mounted panel is in the replacement development workspace. PivotTable creation, advanced field settings, grouping/filter dialogs, report presentation controls, PivotChart conversion and the remaining production cutover still require work.

### Replacement PivotTable layout and style controls

The session now accepts a revision-bound presentation patch for grand totals, report layout, repeated labels and table styling. Supported keys and values are checked before preparing a definition update; unrelated source/field settings cannot be overwritten. Style patches preserve omitted values, ignore explicit undefined entries and support an explicit reset. The inspector supplies localized-option identities and command descriptors, including the semantic rule that repeated labels are effective only in tabular layout.

The mounted panel exposes those controls under Layout and style. Three session tests check compact-report width, removal of grand-total rows, stale rejection, exact undo, style merge/reset, unrelated-field preservation, invalid input and protection. All 1,281 session tests and 13 combined panel/workspace DOM tests pass, as do session/app builds and repository checks. The Bun.WebView test now applies Medium green styling and verifies it after reload; the screenshot confirms the styled report and mounted controls. Advanced measure/filter/grouping settings, creation and the remaining cutover remain outstanding.

### Atomic PivotTable creation on a new worksheet

The runtime now supports creating a PivotTable and its destination worksheet as one private composition. Worksheet creation and report preparation share the original command base, calculation budget and final publication. Invalid sources, incompatible fields or conflicting worksheet names leave no worksheet, report, consumed identity or separate history entry. Successful undo/redo restores both owners together.

A captured source-preview query uses the same resolver as creation for ranges, tables and explicit regions. It returns normalized source metadata, field profiles, row count and source geometry, without exposing source records or its temporary internal identity. It reads formula results from the captured version and reports source/budget failures without publication. Table previews retain column identities and exclude the totals row.

The full runtime suite passed 2,201 tests before the final table-preview case; all five focused creation/source tests pass after that addition. Runtime/session/app builds and repository checks pass. The creation dialog and session selection/activation flow still need to consume these APIs; the browser creation flow is not complete yet.

### Replacement PivotTable creation flow

The replacement toolbar now opens a session-owned source preview and a browser-owned creation dialog. The session resolves a selected table, range or current region once against a captured workbook version. Creation supports a new worksheet or an existing worksheet address, with empty fields by default and optional automatic placement. Revision checks reject changed sources; destination failures retain the dialog draft. Creation activates the report unless newer navigation has taken ownership, and undo/redo restores the worksheet/report and selection together. Empty reports expose their authored anchor so the inspector can open before fields are placed.

Range previews now allocate default field identities under the runtime materialization budget. Session tests cover new/existing destinations, table sources, automatic and empty definitions, stale/disposed requests and navigation during queued creation. DOM coverage checks StrictMode mounting, field defaults, invalid-destination retry, stale-source guidance, focus and undo. The full session suite passes 1,285 tests; the runtime suite passed 2,202 before the final focused budget case, and all eight focused creation/report-metadata tests pass. Seven combined creation/panel DOM tests, two Bun.WebView creation/editor tests, package builds and repository checks pass. Browser screenshots confirm the creation dialog and generated report; reload verification reopens the saved Pivot worksheet because active-sheet navigation is not persisted.

Advanced measure/filter/grouping settings and the remaining production cutover are still outstanding.

### Replacement PivotTable value aggregation, captions and formats

Value field controls now expose all six supported aggregations, a custom caption and an explicit number-format string. Session commands validate the measure identity and a whitelist of editable fields, reject empty/duplicate captions and unsupported aggregations, and preserve measure identities, source references, value calculations and unrelated report settings. A null format restores automatic formatting. Every edit uses the existing revision/protection checks and atomic definition preparation; undo restores the exact retained report.

Browser-owned caption/format drafts capture their command target and revision, retain rejected input and can be cancelled to recover current settings. Drafts and asynchronous settlements cannot transfer to a replacement session. Three session tests cover each aggregation's numerical output, stale rejection, exact undo, format merge/reset, calculation preservation and protected/invalid requests. The full session suite passes 1,288 tests. Eight creation/panel DOM tests cover the mounted controls, rejected drafts and stale-draft recovery. Both Bun.WebView PivotTable tests pass, including caption/aggregation/format persistence after reload; visual inspection confirms formatted results and accessible value controls. Session/app builds and repository checks pass. Show-values-as editing, filter/grouping settings and production cutover remain outstanding.

### Replacement PivotTable show-values-as controls

The value inspector now offers all twelve calculation modes, including base-field selection and previous/next/explicit base items. Session read models supply complete revision-bound command descriptors; React renders their labels and selections. Member enumeration is a separate budgeted runtime query, invoked only for open difference editors and cached by session snapshot. It returns effective members and counts from the retained source, without refreshing manual reports or exposing source records. Grouped/temporal labels use the shared Pivot formatter, and the retained effective measures identify transformed base fields/items correctly.

Authoring validation now accepts explicitly declared date/numeric/manual grouping levels as calculation bases while rejecting undeclared levels and fields outside the axes. This closes a gap between authored definitions and the already-supported effective computation pipeline. Domain tests cover those accepted/rejected bases. Session tests verify percentage/running/rank outputs, differences against an explicit item, stale rejection, exact undo, axisless availability and grouped member labels/selection. Runtime tests verify immutable retained members across source edits and refresh, historical snapshot stability and missing/prototype identifiers.

All 123 Pivot domain tests, 1,290 session tests and 2,204 runtime tests pass; after the final effective-measure metadata addition, twelve focused runtime snapshot tests and five focused measure tests pass. Nine creation/panel DOM tests and both Bun.WebView PivotTable tests pass. Browser checks persist an explicit difference-from base after reload, and the inspected screenshot shows the expected formatted differences. Runtime/session/Pivot/app builds and repository checks pass. Pivot filtering/grouping controls and the remaining production cutover are still outstanding.

### Replacement PivotTable report item filters

Report-filter fields now expose a searchable member checklist, counts and a tri-state Select All control. Session read models provide revision-bound toggle/all/none commands; include/exclude modes and retired selections remain part of the authored filter. Member equality uses the Pivot domain's canonical value keys. Commands validate the filter owner and member position, retain worksheet protection checks, preserve unrelated filters and use the normal atomic definition/undo flow.

The runtime member query additionally supports original-source scope for report filters, distinct from effective grouped members used by calculation editors. Original members come from the retained capture and are budgeted before materialization; manually stale reports do not silently read current source cells. React owns only expansion/search and renders session descriptors.

Three session tests cover toggles, empty/all selections, exact undo, stale commands, grouped sources, manual refresh and protected/invalid edits. The full session suite passes 1,293 tests and the runtime suite passes 2,204 before the final focused source-scope test. Ten creation/panel DOM tests and both Bun.WebView tests pass, including persisted exclusions after reload. Visual inspection confirms the checklist and filtered report. Runtime/session/app builds and repository checks pass. Axis filters, label/value/rank conditions, grouping controls and production cutover remain outstanding.

### Replacement PivotTable axis filters and conditions

Row and column fields now expose member checklists and label/value/top-or-bottom conditions. The session owns effective grouping identities, filter creation/replacement, numeric input parsing, validation, member-selection status and revision-bound commands. Conditions compose; clearing one condition preserves the others, and clearing an axis leaves report/slicer filters intact. Existing authored filters mapped to grouped axes are edited through retained effective filter identities while keeping their durable ids. The inspector's retained metadata includes effective filters for that purpose.

The domain authoring validator now permits declared derived axis fields for axis filters while keeping report-filter sources restricted to the source schema. Tests cover grouped identities, invalid derived references and grouped-filter save/load. Five session tests cover combined conditions, selective clearing, member toggles, empty/all selections, stale rejection, exact undo, protection and French decimal input/readback. All 1,298 session tests, 2,205 runtime tests and 124 Pivot domain tests pass. Eleven creation/panel DOM tests verify the forms and rejected-draft recovery. Both Bun.WebView tests pass, including an axis condition saved and restored after reload; the screenshot confirms the mounted condition form and filtered report. Runtime/session/Pivot/app builds and repository checks pass. Sorting/subtotals, grouping controls and the remaining production cutover are still outstanding.

### Replacement PivotTable sorting and subtotals

Axis controls now offer source order, ascending/descending labels, ascending/descending measure values and automatic/no subtotals. Options are built lazily for an opened field and cached by session snapshot, avoiding a field-by-measure option expansion in the ordinary inspector read. React renders command descriptors; session validation, revision checks and atomic definition preparation own the edits.

Authored grouping rules map sorting to the innermost level and subtotals to the outermost level. Explicit edits can target any declared effective level; replacing an authored rule removes its mapped predecessor rather than creating duplicates. Domain validation accepts these declared derived targets and rejects undeclared/non-axis references. Clearing sorting restores source order, and disabling subtotals removes the rule.

Four session tests verify actual label/value order, source-order reset, subtotal expansion/removal, stale rejection, exact undo, protection and grouped-rule save/load. All 1,302 session tests, 2,205 runtime tests and 125 Pivot domain tests pass. Twelve creation/panel DOM tests and both Bun.WebView tests pass; browser checks reopen the controls after reload and verify persisted sorting/subtotals. The browser test now scrolls back to the layout control after the sort-control screenshot. Runtime/session/Pivot/app builds and repository checks pass. Grouping controls and the remaining production cutover are still outstanding.

### Replacement PivotTable items with no data

Opened axis display controls now include Show items with no data. The session derives the current state, validates boolean edits and sends revision-bound commands through atomic definition preparation. For a grouped source setting inherited by multiple date levels, disabling one level expands the inherited setting and preserves its siblings. Derived no-data field references are validated against the declared grouping levels.

Two session cases verify restoration of source members omitted by report filtering, exact undo and independent date-level inheritance with save/load; invalid boolean input is also covered. The setting preserves known source combinations rather than inventing a Cartesian product. All 1,304 session tests and 125 Pivot domain tests pass. The runtime suite passes all 2,205 tests when run alone; a first concurrent run hit the existing five-second timeout in the unrelated seeded sort-sequence test. Twelve creation/panel DOM tests verify checkbox changes. Runtime/session/Pivot/app builds and repository checks pass. Grouping controls and the remaining production cutover are still outstanding.

The two Bun.WebView PivotTable tests also pass with the checkbox enabled and restored after reload. Visual inspection confirms the selected no-data control in the opened field settings.

### Replacement PivotTable date grouping

The replacement field panel now exposes supported date grouping combinations for date and date-time row/column fields. Session commands validate retained source kinds and axis placement, retain report filters, and clear obsolete axis filters, sort, subtotals, no-data settings, and collapsed identities when grouping changes. Relative value calculations rebind to the source field; explicit grouped base items are removed when their grouping changes. Unchanged grouping preserves existing settings. Changes use the normal atomic definition transaction and exact session undo.

Validation covers changing/removing grouping, aggregate output, persistence, stale and protected commands, invalid levels/fields, related-setting cleanup, calculation rebinding, and explicit grouped base-item removal. The panel DOM test exercises grouping changes and undo; the Bun.WebView smoke test changes and removes grouping, then verifies restored grouping after reload.

### Replacement PivotTable numeric grouping

Numeric row/column fields now expose start, end, and interval drafts in the replacement panel. Session commands parse workbook number separators, reject invalid/reversed bounds and nonpositive intervals, and apply or clear grouping atomically. Equivalent numeric settings preserve dependent features; changed boundaries use the same cleanup rules as date grouping. Drafts retain revision-checked command targets and reset after successful submission or explicit cancellation.

Session coverage verifies bucket sums, changing/clearing groups, exact undo, retained-document reload, invalid inputs, protected/stale commands, unchanged-setting preservation, and comma-decimal parsing/presentation. Panel DOM and Bun.WebView tests cover submission, clearing, undo, and reload. Manual member grouping remains pending.

### Replacement PivotTable manual grouping

Manual grouping controls now load retained source members only when opened. Users select at least two unassigned members to create a named group, rename the grouped field and existing groups, and ungroup individual groups. Session commands validate member indices, disjoint membership, unique names, conflicts with ungrouped source labels, axis eligibility, protection and command revisions. Date/numeric grouped axes do not offer manual grouping until those groupings are cleared. Group creation is hidden when insufficient unassigned members remain.

Stable group IDs survive renaming. Removing a group drops explicit value calculations based on that group; removing the last group clears obsolete grouped-axis settings. Report filtering does not remove members from the grouping editor, and grouping preserves report filters. Changes use atomic definition transactions and exact undo. Session tests verify aggregation, multiple groups, names, invalid/overlapping members, retained-source semantics, dependent calculations, undo and reload. Panel DOM and Bun.WebView tests exercise creation, rename, ungrouping and persistence.

### Replacement PivotTable placement

The replacement panel exposes worksheet and single-cell destination inputs for moving an existing report. Session preparation resolves references against the command revision, restricts destinations to visible sheets with PivotTable permission, and delegates collision and placement checks to the runtime. A successful move selects the new anchor unless navigation changed while the command was running. Report placement and selection participate in the same session undo/redo entry.

Coverage includes cross-sheet move and aggregate output, removal of the old generated footprint, exact document and selection undo/redo, occupied/source destinations, malformed references, stale ownership/revisions, and protected destinations. The panel DOM test moves and undoes a report; Bun.WebView verifies the moved name-box location and persisted placement after reload. Report duplication and source editing remain pending.

### Replacement PivotTable duplication

A dedicated `pivot.duplicate` runtime command copies the published layout, retained source capture, authored definition and scoped conditional formatting. It shares the source owner, allocates new report/filter/rule identities, checks both worksheets' Pivot permissions and destination collisions, and publishes one history entry. The existing retained-result hint prevents manual reports from refreshing during command finalization. Automatic sources continue to follow their refresh policy. Copied slicer selections become independent report filters rather than inheriting another report's control ownership.

The panel exposes name, worksheet and location inputs. Session commands resolve the destination at the captured revision and select the created report on success, with selection and document undo together. Runtime tests cover changed manual source data, retained results, exact history, scoped formatting, independent filters, slicer selection ownership and native reload, protection and failed allocation. Session, DOM and Bun.WebView checks cover copying, selection, undo and persisted placement. Source editing remains pending.

### Replacement PivotTable source editing

The replacement field panel now edits the source worksheet/range and automatic-refresh policy. Source edits preserve field IDs by matching resolved header names, allocate distinct IDs for added fields, and refresh all reports sharing that source atomically. The panel identifies other affected reports and disables source changes if any linked report denies PivotTable edits. Unchanged ranges preserve their current source kind, including table and region sources. Invalid or incompatible sources leave the source, reports and selection intact.

The lightweight report summary now includes source identity so shared-source relationships do not require materializing every field inspector. Session tests cover reordered/added columns, shared report refresh, stale commands, incompatible/empty ranges, linked protection, automatic refresh, persistence and exact undo. DOM and Bun.WebView tests exercise source submission, shared-report presentation, refresh settings and reload.

### Replacement slicer selection session integration

The replacement session exposes a lazy slicer read model with retained source members, selection state, and revision-bound single-member, toggle, clear, and empty-selection command descriptors. Preparation resolves member identities in the captured workbook revision and rejects stale ownership, missing members, active cell editing, and protected slicer/report owners. Runtime selection updates all connected reports in one history entry. Session tests cover shared-report output, exact undo/redo, immutable earlier snapshots, empty versus cleared filters, and protected owners. The session suite passed 1,325 tests before the final protection case; all three focused slicer tests, the session build, and repository checks pass. Grid overlays, timeline grouping, creation/presentation/connection controls, and remaining production cutover work are still pending.

### Replacement slicer grid overlays

Imported list slicers now render in the replacement grid with single-member selection, Ctrl/Command toggles, clear-filter controls, and Escape focus restoration. Session read models own member labels and commands; the renderer shares pane-aware placement with charts and culls objects before loading their members. Read failures appear within the overlay. Renderer tests cover placement, zoom, frozen panes, lazy reads, and failures; the 470-test renderer suite, focused DOM test, and real Bun WebView selection/save/reload/clear test pass. Creation, dragging/resizing, presentation and connection controls, and timeline-specific UI remain pending.

### Replacement slicer drag and resize

Slicer headers support dragging and selected slicers expose eight resize handles. Shared renderer geometry converts gestures captured at the current zoom into revision-bound session placement commands; member buttons remain independent filtering controls. The session preserves connections and selection, supports exact undo/redo, and checks worksheet ownership, editing state, revision, and object protection. Presentation remains movable when a connected report is protected but the object owner permits edits. The full session and renderer suites passed 1,327 and 471 tests respectively before the additional focused protection case; both focused placement tests and two DOM tests pass, and Bun WebView verifies moved/resized placement across reload. Creation, presentation/connection controls, timeline UI, and the remaining cutover gates are still pending.

### Replacement slicer creation

The PivotTable panel now offers per-field slicer insertion. Session read models provide field/source identities, a unique name, and command availability; renderer placement finds space beside the report while avoiding existing sheet objects. Insertion selects the created object only when navigation has not changed and participates in exact undo/redo. Tests cover invalid fields, editing, protection, stale revisions, preserved navigation, and creation through the panel; the Bun WebView flow now creates its slicer through the UI before exercising selection, drag, resize, save, and reload. Timeline-specific insertion/presentation and report-connection editing remain pending.

### Replacement slicer report connections and editor

Selecting a slicer opens an editor for its name, compatible report connections, and deletion. Session read models own candidate compatibility, minimum-one-connection availability, and protection checks. Revision-bound commands reuse atomic runtime connection/filter updates; renaming preserves slicer state, while deletion removes owned filters and refreshes surviving reports. The grid Delete/Backspace command uses the same session descriptor. Name drafts retain their original revision and can be cancelled after a stale submission. Session tests cover retained selection propagation, disconnection, deletion, exact history, invalid inputs, and protection; UI tests and Bun WebView verify editing and persistence across reload. Timeline UI and remaining production cutover gates are still pending.

### Replacement timeline integration

Date and date-time report fields now offer timeline insertion. Session read models group retained members by year, quarter, month, or day, format period labels, and provide revision-bound single-period and inclusive Shift-click range commands. Interval changes preserve the underlying filter; selecting a bucket includes all its timestamps. Renderer placement supplies timeline dimensions, and the grid renders the period controls while retaining slicer connections, rename/delete, and placement behavior. Session, DOM, and Bun WebView checks cover grouped counts, reverse ranges, stale endpoints, interval changes, exact undo, and persisted timeline state. PivotChart parity, remaining integration gaps, and production cutover gates still require completion.

### Replacement sheet-object integration hardening

Charts and slicers now share one browser stacking context. Renderer models assign their presentation order from the complete workbook object ordering, so authored z-index and object-ID ties work across object kinds rather than being overridden by separate DOM layers. A Bun WebView hit-test covers higher, lower, and equal indices. Slicer placement/deletion availability now comes from its independent editor model, preserving those controls when member-data reads fail; renderer regression coverage exercises this failure path. Remaining PivotChart and production cutover gates are unchanged.

### Replacement PivotChart creation and conversion

The PivotTable panel now inserts a managed PivotChart with semantic report samples, a unique name, and renderer-suggested placement. The chart editor's conversion control dispatches an explicit revision-bound session command that releases Pivot-managed editing while retaining the source and presentation, matching the existing conversion behavior. Regular source changes become available afterward; undo restores the exact previous chart. Tests cover semantic samples without totals, editor dispatch, preserved report state, history, stale ownership, protection, creation through the panel, and browser persistence after conversion. PivotChart field buttons and remaining production cutover gates are still pending.

### Replacement PivotChart field navigation

Managed PivotCharts now show session-derived filter, axis, legend, and value buttons, including filtered-state labels. Buttons open the current owning report, including after it moves across worksheets, without mutating the workbook or adding history. Commands validate revision, chart/report binding, active sheet, visibility, and editing state; converted charts reject old descriptors. Renderer field-read failures remain visible without discarding usable chart samples. Session, renderer, DOM, and Bun WebView checks pass, including chart-to-report navigation followed by conversion and reload. Remaining production cutover gates still require a full audit.

### Replacement embedded image overlays

Imported images now render in the replacement grid with their title and description, shared pane-aware placement, viewport culling, and authored stacking alongside charts and slicers. Selection, drag, resize, deletion, and undo use the existing object interaction controller and revision-bound session commands. Placement updates preserve image bytes and metadata; worksheet protection disables object mutations. Session and renderer suites, focused DOM tests, package/app builds, boundary checks, and a Bun WebView import/decode/reload test pass. The browser screenshot confirms the image and selection handles render correctly. Production cutover and legacy persistence migration remain pending.


### Replacement browser-save migration

The replacement host now reads legacy browser saves only when its native-v2 record is absent. It honors the authoritative localStorage recovery marker, otherwise reads IndexedDB before falling back to an existing localStorage save, and never modifies the original records or marker. The native adapter validates and migrates the durable document; obsolete session navigation is omitted. Startup waits for the first native save attempt, surfaces save failure with retry, and retains the loaded workbook. Existing native records always take precedence, including invalid records that must fail startup rather than trigger fallback. IndexedDB now rejects non-text saved records instead of treating them as absent. Unit tests and browser migration/reload checks cover recovery precedence, retained originals, failure handling, and corrupt-record protection. The production entry point still uses the legacy app pending remaining consumer parity and retirement gates.

### Shared utility ownership during consumer retirement

The CSV/TSV parser and serializer, together with their complete existing test suite, now live in `@msheet/core/delimited-text`; the old workbook implementation and root exports no longer own this utility. Session consumers import it directly from core. Session currency, data-validation cloning/normalization/intersection, and pivot value/grouping/definition helpers now import their existing domain implementations directly instead of going through the legacy workbook barrel. Core, session, and legacy workbook suites pass after the move. This removes avoidable legacy dependencies, but does not retire `SpreadsheetSession` history, clipboard/transfer preparation, or the remaining legacy consumer paths.

### Replacement hyperlink authoring and navigation

The replacement workspace now uses the shared hyperlink dialog for URL, email, sheet, range, and named-range destinations. Session read models and revision-bound commands own validation, merge ownership, selection checks, and protection availability. Text and annotation changes commit and undo atomically; changing only a destination preserves existing formulas, while new display labels are literal text. Multiple range areas remain exact. The app owns external navigation through the shared safe browser URL helper, and internal destinations use session selection. Dialog drafts retain their opening snapshot so intervening workbook changes reject stale saves. Focused session tests, the remaining session suite, browser URL helper tests, app/session builds, boundary checks, and a Bun WebView create/edit/follow/reload/remove/undo flow pass. Browser inspection confirms the dialog renders correctly without importing the legacy store. Production cutover and the remaining legacy consumer retirement gates are still pending.

### Replacement print preview

The replacement workspace exposes the shared print preview without loading the
legacy store. Session owns transient selection/active-sheet/workbook scope,
immutable print controls, and revision-bound settings commands. Print areas,
repeat titles, manual page breaks, layout settings and individual header/footer
fields commit through workbook validation and session history. Stale selection,
queued navigation and protected edits reject; empty clears do not create metadata.

Page-content read models consume retained workbook versions, including formatted
blank cells, calculated/spilled values, merged anchors, pivot results, tables,
charts and embedded images. Hidden, filtered and outline-collapsed axes are honored.
The renderer accepts immutable read models and derives page placement. Shared
presentation receives explicit UI language and preserves browser print/focus
mechanics. Wide landscape pages remain reachable from the preview's left edge.

The replacement preview bounds cells, page count and axis materialization; an
oversized read fails entirely, disables printing and lets the user reduce scope.
It does not return partial pages. The current sparse styled-cell enumeration uses
format-neutral document export; a dedicated sparse presentation query remains a
possible performance improvement before the broader scale gate is closed.

Validation: the full session suite (1,357 tests) and renderer suite (476 tests)
passed before the final visibility/image and preview-limit additions. The final
focused content/renderer checks passed 28 tests; shared/replacement DOM checks
passed 15 tests. Session, renderer and app builds and repository checks passed.
A Bun.WebView test covers settings edits, browser print invocation, undo, scope,
reload persistence, landscape alignment and absence of the legacy store; its
screenshot was inspected. Production cutover and retirement gates remain open.

### Replacement drag-autofill workbook operation

`range.autofill` captures a source block and extends it toward a worksheet cell.
It infers arithmetic numeric/temporal lanes from all their seeds; other lanes
repeat the block, translating formulas from the actual donor. The shared plan
and series algorithms now live in core and remain used by the legacy session.

The operation reuses the fill coordinator for owner/protection checks, validation,
cell transfer policy, borders and rule ownership. Repeated rule coverage keeps
one copied statistical population per source rule. Historical formula bindings
retain donor transformations across partial blocks in every direction; a repeated
single-row/column source stays compact. Series retain destination annotations,
while copy lanes inherit source annotations. Failures discard the whole candidate.

Validation: 86 core tests, 2,218 runtime tests and 1,355 session tests passed before
the final compact-binding/date cases; the final focused autofill/binding suite
passed 16 tests. Runtime/session/app builds and repository checks passed. Session
revision-bound drag commands and renderer/app pointer wiring are now implemented.

The session captures source selection and workbook revision, rejects stale or
queued/displaced gestures, and expands selection only after a successful fill.
The renderer owns handle hit testing, pane-aware cell targeting, preview bounds,
and cancellation when selection, revision, sheet, or layout changes. The app
forwards pointer events, captures/releases the pointer, and drives edge scrolling;
Escape, pointer loss/cancellation, and window blur discard the preview.

Four focused session cases and 481 renderer tests pass, along with 24 grid DOM
tests. A Bun.WebView check verifies the painted A1:A5 preview, series extension,
one history entry, and Escape cancellation. The screenshot was visually checked.
Renderer/app builds and repository checks pass. Broader replacement completion
gates remain open.


### Browser clipboard marker and text binding

The app now binds each in-process rich clipboard marker to the exact plain text
written with it. Paste requires both to match before restoring the captured cells.
If another application changes the text but leaves the custom marker, the app
pastes the supplied text instead. This also prevents an altered cut payload from
moving or deleting its original source. Five focused browser-event tests pass,
including matching rich formula copy and altered copy/cut text. This does not
establish portable rich clipboard serialization or operating-system compatibility.

### Selected metadata ownership in captured clipboard sources

Captured ranges now retain only the fields consumed by range paste, selected
cell-owned border contributions, intersecting validation/conditional-format
coverage, and the original formula anchors/bindings. Unrelated sheet metadata,
outside rules and neighboring border owners are excluded. Pivot-scoped rules
remain outside ordinary cell-copy ownership. Source dimensions and formula host
identity remain available for correct coordinate translation.

The capture regression checks the retained field set, omitted outside messages,
adjacent border ownership, clipped coverage, preserved formula anchors, and
identical authored-sheet results for direct copy versus captured paste. All 2,222
runtime tests and 1,359 session tests pass; runtime build and repository checks
pass. This establishes isolated capture data, not a portable clipboard codec.

### Format-neutral range document boundary

`exportWorkbookRangeDocument` emits logical selected cells and isolated metadata
from a captured range; `importWorkbookRangeDocument` validates that data and
creates a detached copy capability. Format envelopes and JSON serialization stay
outside workbook. Import reuses authored-cell, border and rule decoders, rejects
outside cell/border/rule ownership, duplicate rule identities, unknown fields,
accessors and Pivot-scoped rules, and uses calculation budgets. Imported data
cannot grant cut/move authority or publish workbook changes by itself.

Cross-workbook tests also cover reused sheet IDs with different sheet names.
Copied rule bindings now transition their host in that case; persisted formula
history accepts that transition and round-trips again. All 2,225 runtime tests,
runtime builds and repository checks pass. Session/browser portable clipboard
transport and compatibility with the legacy clipboard envelope remain pending.


### Portable clipboard session and browser wiring

The session exports captured range documents and accepts detached multi-area
paste. A shared runtime import budget covers all regions; source worksheet
identity/dimensions must agree, areas cannot overlap, and the bounding selection
retains the existing clipboard cell limit. The session builds one atomic paste,
preserves gaps and expands the resulting selection only through its normal
completion handling. Portable cut data grants copy authority only.

The app writes a version-1 `application/x-msheet-ranges+json` envelope alongside
plain text and the in-process marker. Envelope parsing has an eight-million-
character bound and checks its version and accompanying text. Unsupported,
malformed or altered envelopes fall back to supplied plain text; recognized
range documents undergo full semantic validation and reject atomically on error.

Validation: 2,226 runtime tests, 1,362 session tests, 76 interaction tests and 30
focused app tests pass. Runtime/session/interaction/app builds and repository
checks pass. Bun.WebView copies two areas, reloads into a new page context, and
pastes the serialized data with translated formulas and correct values. This
checks browser event transport, not the operating-system clipboard. Legacy
`application/x-msheet` compatibility remains a separate migration requirement.

### Shared rule ownership across multi-area paste

The legacy clipboard audit found a semantic gap in separate-area paste: one
source conditional-format rule was becoming one copied rule per area, splitting
statistical populations. `range.pasteRegions` now composes detached region writes
and retains one copied owner for each original validation/conditional-format
rule. It unions selected coverage and retains every region's formula bindings;
source gaps remain untouched. Overlapping regions, inconsistent source sheets,
and conflicting definitions of a shared rule reject the entire candidate.

Session internal and portable multi-area paste use this command. Tests verify
that copied values 1 and 9 share one above-average population (only 9 formats),
formula bindings and validation owners combine, exported results decode again,
and undo restores the exact prior document. The full 2,226-test runtime suite
and 1,363-test session suite passed before the final two focused runtime cases;
those two cases also pass. Runtime/session/app builds and repository checks pass.
Legacy clipboard-envelope mapping remains pending; this correction closes a
behavioral parity gap found during that audit.


### Legacy browser clipboard import

The `@msheet/msheet-format/clipboard` entry point now owns portable envelope
encoding/decoding and compatibility with legacy `application/x-msheet` payloads.
The app forwards browser data to these codecs and routes mapped range documents
through the existing session importer. No legacy engine is loaded by the codec.
Legacy copy/cut payloads import as detached copies, map relative cell/border/rule
coordinates to their captured source position, preserve shared multi-area rules,
and keep materialized formula-looking text literal. Parsing and mapping have
size/work limits; runtime decoding validates the resulting domain data.

Tests use actual legacy-produced payloads for formulas (including the plus
prefix), formatting, borders, validation, disjoint statistical populations and
cut behavior. Additional tests cover materialized text and malformed data. All
63 format-package tests and 11 focused app tests pass, along with format/app
builds and repository checks. Bun.WebView verifies legacy MIME paste and formula
translation. This covers ordinary legacy-to-replacement paste; legacy column
width metadata is not applied by ordinary paste, and reverse-format export,
external Paste Special integration and operating-system clipboard checks remain
outside this verification.

### Copy-time values and widths for Paste Special

Range captures now retain sparse copy-time values separately from authored copy
content, including formula results, spill children and generated Pivot values.
Selected column-width overrides are captured without retaining unrelated widths.
The range document preserves these optional fields; older documents without
materialized results remain distinguishable from a captured blank selection.
Import validates value/width ownership and budgets their reconstruction. The
legacy clipboard adapter also retains cached/materialized values and widths.

Tests cover later source edits, spill children whose ordinary copied content
remains blank, selected-width isolation, serialization round trips, and rejected
outside values/widths. All 2,229 runtime tests, 1,363 session tests, 63 format tests
and nine focused app tests pass, with runtime/format/app builds and repository
checks. Paste Special commands and UI still require implementation.

### Paste Special cell preparation

The runtime now has a provisional cell participant for values, formulas and
formats. It uses captured values, preserves destination annotations, retains
literal parsing metadata, translates formulas after transpose, tiles complete
source regions, preserves disjoint gaps, supports skip-blanks and all four
arithmetic operations, and bounds the work with the command budget. Arithmetic
uses original destination values and propagates spreadsheet errors.

Focused tests cover captured values after source edits, transpose and tiling,
formula anchors, spill children, formula-looking text, blank/false/empty-string
distinctions, format replacement, percentage metadata, arithmetic failures and
budget exhaustion. This participant does not publish state: command ownership,
protection, validation, range metadata, session integration and dialog wiring
must be composed before Paste Special is available in the replacement UI.

### Atomic Paste Special content command

`range.pasteSpecial` now exposes values and formula modes through the runtime
command coordinator, including arithmetic, transpose, tiling and skip-blanks.
Prepared membership drives protection, merge/Pivot/spill ownership and final
batch validation. Gaps and skipped blanks are excluded from writes; they cannot
complete a destination spill footprint. Settlement uses the shared authored-cell
path, so table normalization, recalculation and exact history remain atomic.

Runtime integration tests cover one publication, exact undo/redo, protected
selection gaps, final-batch validation, partial spill rejection, original values
for overlapping arithmetic, translated formula recalculation, merged/Pivot
owners and bounded work with no partial publication. Formats, validation and
column-width modes still need metadata command composition; session and dialog
integration remain pending.

### Paste Special column widths

Column-width mode now runs through the atomic Paste Special command. It applies
one captured source footprint from the target column, restores defaults where
selected columns had no override, preserves disjoint gaps, and rejects missing
or conflicting captured widths. Transpose, arithmetic and skip-blanks do not
change width behavior. Column growth uses the shared workbook settlement path;
row dimensions and cell content remain intact. Protection uses formatColumns,
and width changes do not introduce cell-validation writes.

Tests cover copy-time widths, defaults, gaps, shared columns, exact history,
column-only growth, merged cells and validation rules, protected batch rollback,
and budget exhaustion. Formats and validation modes, followed by session and UI
integration, remain open.

### Paste Special validation rules

Validation mode now copies and replaces only validation coverage through the
atomic command. A shared captured rule remains one owner across disjoint areas
and repeated tiles. Translation units preserve historical formula bindings
under transpose, including cross-workbook host changes. Selected blank cells
clear destination rules; skip-blanks leaves their previous coverage intact.
Existing values are not revalidated by metadata-only paste, while earlier cell
writes in the same batch are checked against the final pasted rules.

Tests cover shared coverage, gaps, cell/conditional-format preservation, exact
history, transposed formula enforcement across colliding sheet IDs, merged and
protected destinations, conflicting definitions, legacy captures without values,
grid growth and budget rejection. All 2,264 runtime tests pass, with runtime and
session builds and repository checks. Format-only paste and session/UI wiring
remain unfinished.

### Paste Special formats

Format-only paste now composes cell formatting, conditional formats and borders
in one runtime command. It retains destination content and annotations, preserves
one conditional-format population across disjoint tiles, and translates formula
bindings under transpose. Border contributions transpose their sides, retain
source precedence, receive fresh write order, and preserve adjacent unselected
owners. Blank and skipped coverage applies consistently to all three participants.

Formatting respects formatCells permission without requiring unlocked content;
lock-policy changes and conditional-rule changes remain forbidden on protected
sheets. The shared settlement receives no table content overrides or validation
write targets. Tests cover exact history, source border precedence, neighboring
owners, statistical populations, formulas, skip-blanks, table totals, merged
cells, spill children and atomic rejection. All 2,272 runtime tests pass. All five
Paste Special modes now have runtime commands; session and UI integration still
need implementation and browser verification.

### Paste Special session commands

The session now exposes `pasteSpecial`, `pasteSpecialDocuments` and the
`session.pasteSpecial` descriptor. It normalizes mode options, resolves selection
tiling, bounds large selections, captures queued source/selection/options, and
completes selection through existing history ownership without overriding newer
navigation. Whole-row, whole-column and incompatible selections use one source
tile from the active cell. Column-width completion clips rows without preventing
column growth. Imported documents remain detached from the local clipboard.

Paste Special treats cut captures as copies even after workbook changes. A
successful operation converts only the matching retained cut clipboard to copy;
newer clipboard state remains untouched. Tests cover all five modes, exact
undo/redo selection, disjoint transpose tiling, unchanged completion, queued
navigation/options, imported data, cut conversion and editing/empty rejection.
All 1,376 session tests pass, along with session/app builds and repository checks.
The replacement UI and browser Paste Special path remain to be implemented.

### Paste Special replacement controls

The replacement formatting toolbar now opens a localized, keyboard-contained
Paste Special dialog. A session read model supplies mode and operation options,
normalization, availability and the command descriptor. The browser owns drafts,
pending/error presentation and focus restoration. Rejected operations keep the
dialog open; empty clipboard and editing states disable entry.

Eight focused app tests and all 1,377 session tests pass, along with the app build
and repository checks. Bun.WebView verifies opening the dialog, initial focus,
pasting copy-time formula results after source edits, closing and grid focus
restoration. The dialog screenshot was inspected. This verifies the local captured
clipboard path; external system-clipboard Paste Special and any keyboard/menu
entry points beyond this toolbar remain outside this verification.

### Retained external source for Paste Special

Successful rich clipboard imports now retain a separate session source for
subsequent Paste Special. The semantic `pasteSpecialClipboard` read model exposes
availability without installing a foreign source as the grid clipboard overlay.
Later local copy/cut/clear operations take precedence over queued imports. Failed
imports keep the previous successful source; unchanged imports still update
availability. Plain-text paste suppresses stale rich-source fallback until a new
copy or supported rich import supplies a source.

All 1,382 session tests and nine focused app tests pass, along with session/app
builds and repository checks. Bun.WebView verifies a portable clipboard copied
in one page, imported in a fresh page, then used through the Paste Special dialog
without a local copy capture. This covers browser clipboard-event transport;
plain-text-only Paste Special and native OS clipboard interoperability remain
outside the verified scope.

### Paste Special asynchronous dialog checks

The replacement dialog now has focused coverage for duplicate submission,
Escape during pending work, failed preparation followed by retry, and late
failure after unmount. Pending work keeps the dialog open without returning
focus to the grid; successful completion publishes one outcome. All seven
dialog DOM tests and the app TypeScript build pass.

The legacy plain-text path (`commitPreparedTextPaste`) does not retain a new
Paste Special source. The replacement deliberately suppresses stale rich
sources after plain-text paste; adding a new plain-text capture is not needed
to preserve that flow. The legacy command registry also has no dedicated
Paste Special keyboard shortcut. Its menu entry and quick-mode commands still
need coverage in the broader replacement command-menu migration.

### Quick Paste Special toolbar commands

The replacement toolbar now offers all five quick modes through a native select.
Session read-model entries supply immutable command descriptors with neutral
operation, transpose and skip-blank defaults, independent of dialog drafts.
The host dispatches the selected descriptor, prevents overlapping submissions,
reports rejection in place, and returns focus to the grid after success. The
options dialog remains available separately.

All 1,382 session tests and 17 focused app tests pass. Coverage includes each
quick-mode dispatch and retry after a merged-target rejection. Bun.WebView
verifies values and formulas, selection reset and focus restoration without a
dialog. Session/app builds and repository checks pass. Grid context-menu and
command-palette integration remain part of the broader consumer migration.

### Repository-wide verification and shared-view isolation

A full `npm test` run passed every build and package suite, then found app
failures that focused feature tests had missed. `HyperlinkDialogView` still
called the legacy store's localization hook even when mounted by the replacement
workspace. The shared view now receives language explicitly; the legacy wrapper
owns its store subscription. The existing tests that prohibit loading the legacy
store from the replacement workspace now pass again.

App assertions were also brought into line with the established contracts:
effective cell reads include generated PivotTable results, fully cleared cells
are absent from authored storage, a single blank TSV field is quoted, and a
portable rich clipboard envelope remains usable independently of a local marker.
All 654 app tests pass after these fixes, together with the app build and
repository checks. No failing assertion was removed; the clipboard fallback
fixture now explicitly removes the independent rich payload before testing text.

Source inspection confirms that the replacement grid still has no context-menu
host. Row/column structural operations and several data-tool entry points also
remain absent from its toolbar. Those consumer flows, full browser release
verification, scale checks and production cutover remain unfinished.

### Row and column structural controls

The replacement toolbar now exposes insertion before/after and deletion for
rows and columns. Session-owned descriptors capture the selected rectangle, or
the active cell for a disjoint selection, and prepare against the committed
workbook when their queued turn runs. The existing atomic workbook splice moves
cells, references and other durable owners. Insertion after the final row or
column appends beyond it; deletion cannot remove the entire axis.

Completion selects the inserted or replacement band, expands through affected
merges, and limits whole-axis focus scrolling to that axis. Later navigation
supersedes completion while retaining normal structural rebasing. Rejections
preserve workbook/history, and undo/redo restore the corresponding selections.
The toolbar prevents duplicate pending submissions and displays rejection.

All 1,396 session tests and 663 app tests pass, along with session/app builds and
repository checks. Bun.WebView verifies formula reference movement, undo/redo,
focus return and persistence after reload through the actual replacement host.
The resulting toolbar/grid screenshot was inspected. Context-menu integration,
other data-tool entry points and the broader production cutover remain open.

### Manual row and column visibility controls

The row/column toolbar controls now hide selected whole-axis bands, or the active
entry for a cell selection, and show manual overrides within or immediately
adjacent to that band. Showing never clears filters or collapsed outline groups.
Hide completion uses the committed effective visibility, skips hidden runs in
either direction, preserves merged-cell semantics, and records the resulting
selection for undo/redo. Later navigation takes precedence. The session refuses
to hide the final visible entry and respects axis-formatting permissions.

The workbook's new `sheet.setAxisRangeVisibility` command keeps range requests
compact. Preparation merges overlapping ranges and charges hiding work against
calculation limits. Showing visits existing sparse overrides instead of every
grid coordinate; a billion-row regression verifies that behavior. Row changes
publish recalculated visibility-sensitive formulas atomically.

All 2,276 runtime tests, 1,405 session tests and 665 app tests pass. Runtime,
session and app builds and repository checks pass. Two Bun.WebView structural
smokes verify insertion/deletion as well as hiding, reload persistence, keyboard
skipping and restoration; the hidden-axis screenshot was inspected. Outline
authoring controls, context menus and remaining consumer migration are still open.

### Outline grouping and level controls

The replacement row/column controls now group and ungroup the selected whole-axis
band, or the active entry for cell selections. Session preparation rejects
crossing, duplicate and whole-axis groups. Ungrouping removes the exact group,
otherwise the smallest containing or largest contained group. Outline popovers
expose collapse/expand and hierarchy levels through revision-bound session
commands, with localized row/column labels and exclusive opening.

`outline.setCollapsedMany` validates and applies all group states atomically,
including visibility-sensitive recalculation and one history entry. The session
prevents collapse from hiding the final visible entry, preserves manual/filter
visibility, and reconciles hidden active selections using sparse intervals.
Later navigation supersedes completion. Undo/redo restore document and selection.
Hierarchy derivation uses a sorted stack and never walks the worksheet grid.

All 2,278 runtime tests and 1,412 session tests pass. Thirteen structural-control
DOM tests and three Bun.WebView structural smokes pass, including grouping,
collapse, reload, expansion and ungrouping for both axes. Runtime/session/app
builds and repository checks pass. Browser inspection found overlapping outline
popovers; exclusive opening fixes that layout. Renderer outline gutter controls,
context menus and broader production cutover/legacy retirement remain open.

### Grid outline gutters and compact visibility input

The replacement grid now reserves outline gutters and renders brackets, group
collapse buttons and level buttons beside row/column headings. Shared renderer
geometry handles frozen panes, scrolling and zoom. Captured session read models
supply commands, availability and labels; React renders the rectangles and manages
pending submissions/focus. Collapsed ancestors suppress child controls. Gutter
hits cannot select or resize headers, and hidden headings omit outline controls.

Outline geometry now derives hierarchy, ancestor visibility and the selected level
in one sorted traversal instead of repeated pairwise containment scans. Grid
layout accepts compact hidden ranges alongside sparse manual/filter maps, so
collapsed groups no longer require an expanded per-entry visibility map. The
replacement border overlay derives visibility from the same captured layout and
binary-searches the next visible boundary. Axis-boundary arrays remain dense;
this change does not establish arbitrary-size sparse rendering.

Renderer coverage verifies captured commands, stale rejection, header-hit
exclusion, frozen/zoomed placement, collapsed ancestors, editing and protection.
Layout tests cover overlapping ranges and sparse overrides. A border regression
projects across 99,998 hidden rows with fewer than 50 boundary reads. Browser
checks click both gutter axes and level controls, verify selection/focus and
persistence, and the resulting screenshot was inspected. Context menus,
production cutover, legacy retirement and the broader completion gates remain open.

Final validation for this stage: all 13 grid-layout tests, 485 renderer tests and
668 app tests pass. Grid-layout/renderer/app builds, the repository boundary and
omitted-argument checks, and all three structural Bun.WebView smokes pass.

### Replacement grid context-menu foundation

Right-click and keyboard menu opening now use session-owned target selection.
Targets inside selected cell areas or whole-axis bands preserve the selection;
outside targets select the cell/merged region or axis. Formula editing commits
before opening, with stale edit rejection and newer-navigation protection.
Keyboard menus derive their kind from the current selection. Renderer helpers
own header/body hit targets, keyboard anchors and measured viewport placement.

The menu exposes native copy/cut, system paste, retained Paste Special modes,
row/column insertion/deletion/visibility/grouping, clear, directional fill and
range-filter commands. It reuses existing session read models for availability
and dispatches their descriptors. Menus close on selection/workbook/viewport
changes, support arrow/Home/End navigation and Escape, and return grid focus.
Each opening has a distinct component identity so an older pending command cannot
close a newly opened menu; initial focus does not scroll the document.

Copy/cut uses the existing native rich clipboard event path. Asynchronous system
paste feeds available capture/native/legacy data through the existing decoder,
falls back to plain text when that is all the browser supplies, and rejects a
changed destination. Tests exercise captured formula rebasing and delayed reads;
real operating-system clipboard interoperability remains a separate unverified
gate. Browser checks cover menu grouping/ungrouping, keyboard opening, viewport
containment and undo; the resulting menu screenshot was inspected.

Specialized table/PivotTable, hyperlink, cell-shift and data-cleanup context-menu
entries remain to be migrated, alongside the broader production cutover gates.

Validation: all 1,419 session tests, 486 renderer tests and 674 app tests pass.
Session/renderer/app builds, repository checks and four structural Bun.WebView
smokes pass. These establish the migrated entries above, not full menu parity.

### Hyperlink context entries and whitespace cleanup

The cell menu now inserts/edits hyperlinks through the shared dialog, follows
session-resolved destinations, and removes annotations through revision-bound
commands. Protected cells retain follow-link availability while editing/removal
are disabled. The dialog receives focus without the closing menu reclaiming it;
wheel events inside dialogs retain native scrolling.

Whitespace cleanup is exposed in the toolbar and cell menu through a new session
read model and revision-bound command. Selection areas are coalesced with bounded
work, keep the existing 100,000-cell authoring limit, and disable cleanup when they
intersect generated PivotTable output. Runtime execution retains its existing
atomic literal-text preparation, validation, protection and recalculation. Text
that resembles a number or formula stays literal, formulas remain intact, and
undo/redo restore the document and selection exactly.

Session coverage verifies hyperlink menu descriptors and protection, overlapping
cleanup ranges, stale revisions, editing rejection, huge-selection refusal and
PivotTable exclusion. DOM tests cover dialog focus, internal link navigation,
removal and cleanup. Browser checks use both the existing toolbar flow and new
menu flow, verify safe external navigation, removal and cleanup persistence after
reload. The resulting worksheet screenshot was inspected. Specialized table and
PivotTable entries, cell shifts and remove-duplicates authoring remain open, as do
production cutover and the broader completion gates.

Validation: 1,423 session tests and 676 app tests pass; the final focused menu/grid
checks, session/app builds, repository checks and both hyperlink Bun.WebView
smokes pass. Operating-system clipboard parity and remaining menu migrations
are not established by these checks.

### Fixed-grid cell-shift projection participants

The replacement runtime now has private cell-shift geometry, formula-reference
projection and sparse authored-cell relocation participants. These are not yet
registered commands or available through the replacement UI. Unlike whole-axis
splices, the transform preserves worksheet dimensions and applies only within an
orthogonal lane. It supports deleting the entire lane, rejects authored insertion
overflow (including blank cells carrying formatting), and retains source stores
when preparation fails or exhausts its budget.

Range projection uses constant-time endpoint arithmetic. It preserves the legacy
bounding-rectangle behavior for partially intersecting references and retains
endpoint orientation, absolute markers and sheet qualifiers. Small-grid exhaustive
tests compare projection against enumerated survivors for both axes and edit
directions; billion-cell coverage verifies that range length does not cause
materialization. Sparse relocation retains cell-owned records and clears all
affected destinations before repopulating from the original store.

Validation: all 2,285 runtime tests pass, as do the runtime build and repository
checks. Command integration still requires the remaining owner projections,
protection, validation receipts, generated output checks and atomic recalculation;
these helpers alone do not establish cell-shift parity or production readiness.

### Cell-shift local owners and formula histories

The private local sheet stage now composes authored-cell relocation with borders,
merges, filters, print areas and editable-range coverage. Border contributions
follow their owning cells without changing precedence. Partial merge/filter
intersections and insertion overflow reject; deleting merge anchors removes their
content, and deleted filter header/total rows do not promote data rows into those
roles. Worksheet dimensions, outlines, freeze boundaries, sizes, hidden flags,
print titles and page breaks retain their axis ownership.

Protection checks use the original sheet and require the relevant axis permission;
deletion additionally requires complete editable coverage of the selected lane,
including blank cells. Sparse open ranges and unlocked cells combine without
enumerating a large grid. A generated-owner participant rejects affected spills
and edits inside or across Pivot output, while allowing complete reports to move.
It receives only spill anchors, report owners and retained layout dimensions.

Stored structural formula histories can now describe fixed-grid lanes. Binding
preparation splits only where caller displacement changes, preserves surviving
instance programs and inherits interior inserted rule cells from resolved donors
within the lane. Reference projection remains distinct from rule coverage: it uses
the compatibility bounding behavior, while caller programs retain exact surviving
and inherited coverage. Import proves each historical displacement over its entire
rectangle and rejects lane crossings, deleted instances, overflow and incompatible
generated-region overrides. Replay composes local shifts with existing whole-axis
edits, sheet renames and sheet copies.

Validation includes actual spill/Pivot results, sparse protection, local metadata
round trips, repeated formula histories and public reload followed by validation
writes and a whole-row command. All 2,300 runtime tests and 63 native-format tests
pass, along with the runtime build and repository checks. The final focused tests
also pass after narrowing the generated-owner input. Remaining cell-shift work
includes table/Pivot-source projection, workbook-wide rule/name/object orchestration,
validation receipts, atomic command publication and session/UI integration.

### Cell-shift table composition

The private table stage now reserves inserted column identities, projects only
contained table owners, and composes cell relocation, workbook-wide authored
formula/hyperlink rewrites, calculated-column templates, inserted body formulas,
headers and totals. Its net cell changes describe the original document through
the final prepared result. Other-sheet tables and tables outside the shift lane
retain their geometry. Surviving formulas and explicit blanks remain authoritative
and receive override flags when they differ from the projected template.

Contained owners share the existing table-axis policies through a coordinate-only
projection interface. The fixed-grid implementation supports complete-lane deletion
and maximum-safe dimensions without constructing an artificial growing worksheet.
Partial table intersections and insertion overflow reject before identity
reservation. Existing column names and identities remain stable.

Table/column reference invalidation and dependent retirement are shared with
whole-axis structural edits. References are invalidated in original coordinates
before movement, including implicit table references and stored rule programs.
Charts drop retired column selections while retaining presentation. Unused table
sources can retire; surviving PivotTables or slicers reject deletion of required
table/field owners. This stage still does not project ordinary rule/name/object
geometry or Pivot range/region sources, so it is not registered as a command.

Integration tests recalculate and publicly reload prepared table changes, verify
subsequent edits, cross-sheet formulas and hyperlinks, deleted-reference errors,
unaffected neighboring tables, exact net cell changes and failure isolation.
Shared whole-axis table tests also pass after extracting common reference and
dependent-retirement policies.

Validation: all 2,312 runtime tests pass. The runtime build, app TypeScript build
and repository checks pass. Cell-shift command/UI availability and the remaining
production cutover gates remain unproven and incomplete.

### Cell-shift Pivot sources

The private shift pipeline now projects range and explicit-region Pivot sources
and complete generated reports. Deleting a range header captures its original
calculated field names before relocation, preserving records without promoting
the first surviving record to a header. Explicit regions retain their schema
when all records disappear; gaps between separate headers and records own no
cells. Shifts that separate field headers from records, split source rectangles,
overflow occupied owners, or edit inside generated reports reject.

Interior column insertion reserves fresh range-field identities while explicit
schemas retain their declared fields. Required report and slicer fields cannot
retire. Public reload and refresh tests verify header deletion, fresh identities,
unchanged aggregate output after naming an inserted column, and movement of
manual reports with retained data. An unnamed inserted range column continues
to reject refresh under the existing empty-header policy.

Validation: all 2,319 runtime tests pass, as do the runtime build, app TypeScript
build and repository checks. This remains private preparation: ordinary
rule/name/object projection, scoped Pivot formula histories, validation receipts,
atomic command publication and session/UI integration remain incomplete.

### Cell-shift ordinary rules

Private validation and ordinary conditional-format preparation now share exact
cell coverage and operand histories. Partial-lane edits retain unchanged side
strips without admitting cells from a bounding reference rectangle. Interior
insertions inherit only where logical coverage exists on both sides of the
boundary. Formula and nonformula coverage use the same insertion-band policy.

Validation list sources follow their own worksheet and retain deleted-source
markers across later insertions. Conditional formats retain one identity,
priority, stop policy and statistical population; deleted formula threshold
anchors move to surviving coverage. Scoped Pivot rules still require their
separate semantic projection and cannot enter the ordinary helper.

An independent cell-by-cell oracle checks both axes, small-grid boundaries,
complete-tail edits and overlapping/disjoint coverage. Integration tests verify
actual formatting outside and inside shifted lanes, validation after public
reload, and subsequent whole-axis commands. Billion-cell coverage stays bounded.
These helpers are not yet composed into a complete cell-shift command.

Validation: all 2,324 runtime tests pass. Runtime and app TypeScript builds and
repository checks pass. Scoped Pivot histories, names and objects, command
validation/publication and session/UI integration remain open.

### Cell-shift scoped rules and workbook composition

Pivot formula programs now retain fixed-lane structural steps as plain data.
Generated callers follow report origins and offsets, including offsets beyond a
historical report's dimensions; rule-wide thresholds retain their independent
bases. Replay, placement recovery, strict decoding, report moves, sheet copies
and renames all preserve the ordered history. Deleted report origins and
insertion-clipped threshold bases reject. Lane histories cannot carry whole-axis
generated-region overrides.

The private workbook rules stage composes table/source/report preparation with
validation, ordinary conditional formatting and scoped conditional formatting
on every worksheet. It uses original and projected report placements and keeps
empty semantic scopes alive. All operands transform together under their original
labels. Names, chart references/object anchors and final command preparation
remain separate unfinished work.

Tests verify source and report shifts through actual format evaluation, public
reload, refresh and rename; all threshold operands; distant generated offsets;
mixed whole-axis/cell-shift/copy/move histories; malformed/accessor-owned data;
and bounded work. All 2,331 runtime tests and 63 native-format tests pass, as do
runtime/app builds and repository checks. No cell-shift command is published yet.

### Cell-shift names, objects and reference composition

The private authored-reference pipeline now includes named targets/formulas,
chart reference families and object anchors. Formula names consider relative
coordinates on both axes because lane membership can depend on either one.
Surviving callers retain their histories; new leading or tail callers inherit
resolved neighboring formulas. A fully replaced lane starts its new callers from
the projected authoring definition. Complete caller coverage is checked through
the public document decoder. Deleted named targets remain explicit reference
errors across later insertions.

Chart source retirement and presentation are shared with whole-axis edits through
a common chart-field projection. Fixed-lane references preserve area unions and
endpoint direction, detach deleted linked text and retire series whose values
disappear. Object movement preserves pixel offsets and payloads. Deleted slicer
anchors remain at the boundary; other deleted objects retire. Insertion cannot
silently discard an object at the grid edge.

Repeated-name reload tests found and fixed a structural-history serialization
bug: target metadata now contains only worksheet identity, never worksheet data.
Composed tests include named formulas, charts, Pivot sources/reports and scoped
formats, public reload and subsequent recalculation. All 2,338 runtime tests,
runtime/app builds and repository checks pass. Atomic cell-shift command
preparation, semantic preflight, validation receipts and session/UI integration
remain incomplete.

### Atomic cell-shift command

`range.shiftCells` now accepts a local rectangle, row/column axis and
insert/delete operation. It prepares all authored owners, checks original
protection and occupied overflow, reserves identities, preflights ordinary rule
and name histories, recalculates, settles Pivot/filter participants and validates
final Pivot placement before publication. Scoped programs with cell-shift history
also preflight on later refreshes as generated membership changes.

Validation receipts carry the fixed lane and move or retire only prior explicit
writes in that lane. Commit structure comes from prepared receipts, including
mixed whole-axis/cell-shift batches. Session selection rebasing keeps fixed-grid
dimensions, preserves adjacent selections and bounds partially shifted ranges.
Undo/redo restores exact workbook and session history.

Public-command tests cover both axes, full-lane deletion, one publication,
overflow rejection, batch validation, reload and exact restoration. The composed
Pivot/name/chart/format fixture also passes through the public command. The full
runtime suite passed 2,347 tests before the final additional integration test;
the five-test integration file then passed. All 1,425 session tests, runtime and
session builds, app TypeScript build and repository checks pass. Selection-based
command descriptors and UI controls remain to be integrated and visually tested.

### Remove Duplicates command and replacement dialog

The replacement now exposes `range.removeDuplicates` and
`table.removeDuplicates`. Comparison columns are relative to the source width;
invalid offsets are discarded and at least one valid column is required. The
operation reads settled values, keeps the first occurrence, compares text using
the workbook locale, merges empty text with blank values, and distinguishes
numbers, booleans, text and spreadsheet errors. Hidden and filtered rows still
participate. Ordinary ranges retain the legacy 100,000-cell limit. Owner guards
reject table overlap for ordinary ranges, merges, spills and generated PivotTable
output; protected worksheets reject compaction.

Sparse authored-cell compaction retains cell formatting and annotations,
translates moved formulas and clears the tail inside the selected columns only.
Coordinate-owned borders and validation/conditional-format rules stay anchored,
matching the legacy operation. Table compaction shrinks the body, projects
calculated-column overrides onto retained rows, rematerializes calculated cells
and totals, and settles filtered totals before publication. Explicit writes
within a batch follow surviving rows to their final validation coordinates;
removed-row writes retire. A rejected final validation discards all compaction
writes and success receipts. Comparison and cell relocation yield preparation
checkpoints and charge the command budget.

Transient command feedback carries removed/unique counts and the resulting
range, including unchanged operations and ordered batch results. The same
receipts accompany command commits, alongside structural effects, but are never
replayed by history restoration. Session uses them to publish compacted selection
and cells together, keeps newer navigation/clipboard captures, and restores
selection exactly with undo/redo. Unchanged cleanup selects its captured source
without adding history. The dialog owns only drafts, pending state, localized
messages and browser focus; its captured revision is checked at queue execution.
The replacement toolbar opens it without importing the legacy store.

Validation: 2,680 runtime tests pass across 463 files; runtime and app builds,
repository checks, focused session/dialog/workspace DOM tests, and the new
Bun.WebView smoke pass. The smoke exercises comparison-column choice, counts,
focus return, undo/redo and persisted reload; its screenshot was inspected.
Two complete legacy table/range fixtures were reviewed and mapped, bringing the
manual evidence ledger to 61/871 cases, with 810 still open. These results close
this authoring path, not production cutover or the broader completion gates.

### Bounded cleanup source discovery and spill eligibility

`WorkbookSnapshot.currentRegionWithinCellLimit` now stops region expansion as
soon as its enclosing rectangle exceeds the caller's limit. It reports an
exceeded limit without exposing a partial rectangle as a complete source. The
existing unlimited-region API retains its behavior, and both paths keep the
shared calculation-read budget. Exact-limit, blank-region, immutable-result and
invalid-limit tests exercise the public API; an injected 100-read budget proves
that a five-cell limit stops after five reads on a 999-row connected source.

The replacement Remove Duplicates read model uses the bounded API, rejects
spilled cells before enabling Apply (including blank-valued follower-only
selections), and caches source eligibility per captured immutable session
snapshot. Header and comparison-column drafts reuse those checks. A new snapshot
recomputes eligibility after a spill is removed. A sparse connected L-shaped
fixture also proves that the 100,000-cell authoring cap applies to the enclosing
rectangle rather than the number of stored values.

The remaining legacy merged-body rejection and typed boolean/text comparison
fixtures are now ported with their assertions reviewed. Manual parity evidence
is 63/871 cases; 808 remain open. Production cutover and legacy retirement remain
unproven.

The area cap also suppresses column-draft allocation when an earlier eligibility
error takes precedence (for example, editing over a billion-column selection).
This has a dedicated session regression. Final checks pass: 2,684 runtime tests,
1,486 session tests, runtime/app builds and repository checks. The initial
concurrent suite run timed out one legacy 5,000-row fill test; a separate full
session run passed without changing that test or its timeout.

### Targeted table-column edits and multi-key sorting parity

`table.spliceColumns` now captures a table identity, relative insertion/deletion
index and count. It composes the existing whole-worksheet structural pipeline,
matching the legacy table-column operation. Targeted insertion includes the first
or immediately-after-last column in the table footprint; ordinary worksheet
insertion retains its existing boundary-movement semantics. Deletion clamps to
the remaining table width and rejects removal of every column. Definition
protection rejects the command even when worksheet structural permissions are
otherwise enabled. All provisional ownership, references, calculated templates,
filters, totals and structural selection effects settle before publication.

Inserted default column names now use physical table positions (`Column2` for
an insertion at relative index 1), while reserving surviving names and identities.
The reviewed legacy fixture exposed the old replacement behavior, which used the
new table width (`Column5`). Existing structural and contained-cell-shift tests
were updated to assert the corrected positional name.

Session exposes revision-checked before/after/delete descriptors for the active
table column. The existing table controls render these commands mechanically and
disable deletion of the last column. Tests cover stale queued commands, editing
rejection, exact selection/document history, first/last boundary insertion,
outside worksheet cells and their formulas, filtered totals, and permanent
`#REF!` references after deleting a table column. A Bun.WebView smoke exercises
both insertion boundaries, deletion, undo and saved reload; its table-menu
screenshot was inspected.

Four full legacy fixtures now have reviewed mappings: stable multi-key table
sorting with filtered total 40 and an unchanged repeat; interior column
insertion/deletion with calculated Amount and total 31; first-column deletion
with filter relocation; and deleted-column reference invalidation that survives
header reuse. The ledger is 67/871 reviewed, with 804 still open. The table
runtime and replacement controls are connected, but this does not establish
production cutover or the remaining table/consumer parity obligations.

Final validation for this path: 2,692 runtime tests, 1,488 session tests, nine
focused table-control/boundary checks, runtime type builds, the replacement
production build and repository checks pass. The generated replacement assets
contain the new table-column command. These builds do not switch the default
production entry point.

### Conditional-format formula text after structural edits

Ordinary conditional-format rules now project their editable formula text at the
current anchor after row or column splices. The condition and formula-slot labels
change together; each surviving cell retains its historical basis and transform
program. Style edits therefore preserve split reference behavior, while newly
covered cells use the currently displayed formula. When distinct programs resolve
to the same expression at the anchor (for example, two deleted references),
equivalent parentheses keep their slot identities distinct without merging the
programs. Repeated structural projection reads the programs, so it does not add
an extra level of parentheses on every edit.

The original leading-row fixture now asserts the same A3:A4 range and
`=$B3="Done"` formula as the legacy test, plus actual cell colors. Session
regressions cover split bindings, exact undo/redo, style-only edits, expansion,
formula changes, colliding deleted-reference operands, JSON reload, and another
structural edit after reload. Two existing bound-rule tests now use the projected
CF template for unchanged operands and newly covered cells; retained programs
continue to resolve exactly as before. Validation-rule templates are unchanged.
The reviewed ledger is 78/871, leaving 793 cases open. This change does not close
Pivot formula-editor projection, the remaining parity gates, or production
cutover.

Validation: all 2,724 runtime tests and 1,494 session tests pass, as do runtime
and parity type builds, repository checks, and the replacement app production
build. Running the two full suites concurrently caused two unrelated scale-test
timeouts; both complete suites passed separately with their original timeouts.

### Pivot and cell-shift conditional-format template projection

Pivot conditional-format rules now update their editable template after whole
row/column splices and selected-cell shifts. Projection uses the rule's authored
anchor, independently of whether its measure currently has results. Conditions
and slot labels update together while all generated-caller programs remain
intact. Equivalent parenthesized labels keep distinct operands separate when
they coincide at the template anchor. Ordinary conditional formats now apply the
same label projection after selected-cell shifts.

Structural and cell-shift preparation carry the captured formula registry into
projection. This is required when a retained program contains an earlier name
rename or range-move scope transform. The ordinary-rule rename/insert regression
also closes a dependency missed in the preceding structural-label change.
Tests cover actual session formula text, style edits preserving complete Pivot
programs, exact undo/redo, ordinary renamed references with JSON reload, empty
Pivot rules before and after first population, both visual-threshold operands,
and colliding template expressions whose generated callers remain different.
An existing threshold test now asserts A7 after its deleted B2 anchor falls back
to A2, matching the preserved program at that surviving anchor.

This resolves the preceding section's Pivot template gap for splices and cell
shifts. Formula display after other operations such as range moves and sorting
still needs review. The parity ledger remains 78/871: these regressions strengthen
the implementation without claiming additional legacy fixture equivalence. The
remaining migration and production-cutover gates stay open.

Validation: all 2,727 runtime tests and 1,496 session tests pass. Runtime/parity
type builds, repository checks, the replacement production app build, and
`git diff --check` also pass.

### Conditional-format anchors after range moves and sorting

Range moves now keep conditional-format formula anchors inside the resulting
coverage. When the original anchor cell moves with its rule, the anchor follows
that cell, including moves that leave earlier disjoint ranges behind. Split-off
rules and overwritten anchors use surviving coverage. The current expression
and slot labels are projected at that anchor while all cell-specific programs
remain intact. This also makes moved data-bar threshold formulas evaluable;
previously the retained old anchor could lie outside every binding.

Sorting projects bound rules' displayed formulas from the program now at the
anchor, using the captured formula registry. Unbound rules keep their existing
coordinate-basis semantics. Session tests cover same-sheet and cross-sheet move
editing, sorting a nonuniform bound rule, exact reference-program preservation,
effective styles, and undo/redo. Runtime tests verify moved data-bar ratios of
one-third and two-thirds after reload, and a partially moved rule whose threshold
anchor follows its cell across disjoint coverage while retained ratios stay
one-quarter and one-half.

The parity ledger remains 78/871. These corrections close the reviewed move and
sort display/anchor paths; other formula-reference lifecycle operations and the
remaining rewrite gates are still under review.

Pivot rules that depend on moved worksheet cells also project their editable
templates without relocating the report. Existing tests now assert current
Target!C6 and Source!E10 labels through two reference moves, while retaining both
program transforms and supporting initially empty measure coverage.

Validation: all 2,730 runtime tests and 1,499 session tests pass after the complete
change. Runtime/parity type builds, repository checks, the replacement production
app build, and `git diff --check` pass.

### Conditional-format lifecycle labels and clearing

Name, sheet, table, and workbook reference rewrites now update bound
conditional-format expressions and their slot labels together with the retained
program transform. This applies to ordinary rules and Pivot rules, including
empty Pivot coverage. The existing owner-aware rewrite callback handles the
current template; program history remains intact. Structural projection and
lifecycle rewriting share one condition/slot relabeler, which preserves distinct
slots when their displayed expressions coincide.

Clearing a bound rule's anchor now projects the template at the surviving anchor.
The captured formula registry is passed through dedicated conditional-format
clearing, clear-formatting, and clear-all commands so earlier name/move transforms
can replay correctly. Unbound rules retain their historical coordinate-basis
semantics, and clearing any part of a scoped Pivot rule still removes that whole
semantic rule.

Five new session cases cover ordinary and Pivot name/sheet renames, reference
sheet deletion, style edits preserving exact programs, and all three clearing
commands after a name rename. Existing bound-document cases now assert current
sheet, table, and workbook formula labels in addition to calculation, reload,
and history checks. The shared relabeler retains the existing ordinary/Pivot
collision regressions. The parity ledger stays at 78/871; no additional legacy
fixtures have been credited for this follow-up.

Validation: the full 2,730-test runtime suite and 1,504-test session suite pass;
the 14 bound-document tests also pass with the additional label assertions.
Runtime/parity type builds, repository checks, the replacement production app
build, and `git diff --check` pass.

### Conditional-format copy labels and populations

Range copy now projects bound conditional-format templates at the copied anchor.
Retained rules whose anchor was overwritten select a surviving covered anchor.
Both paths preserve the reference programs, including their transformation history.
Whole-sheet copy rewrites ordinary and Pivot formula-slot labels into the copied
namespace alongside their programs.

Tiled format paste and disjoint-region paste defer projection until all pieces
of each rule are assembled. This keeps shared slot identities and one statistical
population across the pieces; projecting each piece early would split them or
make their definitions incompatible. Disjoint-region assembly also defers anchor
translation until the final population is available.

Four new session cases cover same-sheet and cross-sheet copy, style edits that
preserve exact programs, tiled format paste, and independent copied-sheet values.
Two new runtime cases cover copied data-bar thresholds, partial coverage, reload,
and history. Existing region-paste and table-header tests verify composition.
The parity ledger remains 78/871; the remaining rewrite gates are still open.

Validation: all 2,732 runtime tests and 1,508 session tests pass. Runtime/parity
type builds, repository checks, the replacement production app build, and
`git diff --check` pass.

### Validation formula labels and reviewed anchor parity

Four original numeric-validation declarations now have manually reviewed
replacement assertion mappings. Their fixtures cover partial clearing, leading
row insertion plus name/sheet renames, formula-defined bounds, and deletion of
an anchor row. The rewrite fixture reproduced stale editable operands and anchor.
Structural preparation now projects numeric/custom templates at the surviving
mapped anchor; reference lifecycle changes relabel their condition operands and
program slots together. Retained per-cell program histories remain intact.

Partial clear keeps the original validation coordinate basis, as required by its
legacy fixture. List validation keeps its separate source-reference behavior.
The formula registry reaches structural projection so retained name/move history
can be resolved. Two existing bound-document assertions now use the current
editable template for unchanged operands and newly authored coverage.

Three session cases cover numeric/custom message edits over nonuniform programs
and two operands that both display deleted-reference errors while remaining
distinct at other cells. They verify retained bindings, accepted/rejected values,
exact history, reload, and another structural edit. The parity ledger is now
82/871 reviewed, with 789 declarations open.

Validation: all 2,736 runtime tests and 1,511 session tests pass. Runtime/parity
type builds, repository checks, the replacement production app build, and
`git diff --check` pass. This closes the reviewed validation-anchor gap, not the
remaining feature, consumer, release or retirement gates.

### Validation copy templates and assembled pastes

Copied numeric and custom validation rules now expose their destination formulas
and anchors while preserving each cell's reference program. Range copy projects
only newly copied rules. Retained destination fragments keep their original
coordinate basis, consistent with partial-clear semantics. Whole-sheet copy
rewrites bound operand/slot labels into the copied namespace alongside the
existing program-owner rewrite.

Tiled and transposed validation paste project after all pieces of a copied rule
are assembled. Disjoint-region paste defers both anchor translation and label
projection until shared definitions and slot identities have been combined.
Validation Paste Special now supplies the captured formula registry so earlier
name transformations can replay when deriving the displayed formula.

Eight session cases cover numeric/custom copies on the same or another sheet,
prior structural and name changes, independent copied-sheet references, tiled
and transposed validation paste, and disjoint clipboard regions. They check
current templates, exact binding preservation on message edits, accepted and
rejected values, and undo/redo. The four range-copy cases also check exact public
JSON reload and validation afterward. Existing low-level copy assertions now
expect the destination anchor and copied sheet namespace. No additional legacy
case mappings are credited; parity stays at 82/871 with 789 declarations open.

Validation: all 2,736 runtime tests and 1,519 session tests pass; the eight copy
session cases also pass with the final reload assertions. Runtime/parity type
builds, repository checks, the replacement production app build, and
`git diff --check` pass. Move/sort validation templates and the broader rewrite
gates remain under review.

### Validation move, shift and sort templates

Range moves now assemble each validation owner before choosing its current
anchor and projecting its operand/slot labels. An anchor that moves with the
owner follows its destination; split owners and overwritten anchors use surviving
coverage. Retained dependent rules also project moved references. Reference
programs remain unchanged by this display projection.

Cell shifts map the rule anchor through the affected lane before projection.
Sorting projects bound rules from the program at their current covered anchor;
unbound rules retain the original coordinate-basis semantics. The captured
formula registry now reaches sorting and cell-shift projection, including rules
with earlier name transformations. List validation retains its separate source
and tombstone behavior.

Eight new session regressions reproduced stale templates before the fix. They
cover numeric/custom moves within and between sheets, moving only a referenced
cell, shifting the owner or reference lane, and sorting nonuniform programs.
Message edits preserve exact bindings, accepted/rejected values, and history;
move cases also check exact JSON reload and subsequent validation. Two public
runtime cases cover partial moves with disjoint coverage or split sheet owners,
current source/destination anchors, exact undo/redo and validation after reload.
The existing overlapping-move helper test now asserts current operands and
anchor while retaining its independent per-cell program checks.

The parity ledger remains 82/871 reviewed. These follow-ups establish the tested
validation transfer paths; they do not close the remaining parity, consumer,
release or retirement gates.

Validation: all 2,738 runtime tests and 1,527 session tests pass. Runtime/parity
type builds, repository checks, the replacement production app build, and
`git diff --check` pass.

### Reviewed list-validation parity

Ten original declarations in `data-validation.test.ts` now have complete
replacement assertion mappings. Their original 20x8 fixtures cover literal-list
write enforcement and batch rejection, whitespace versus blank across list,
checkbox and four numeric modes, replacement coverage, partial clearing, inserted
coverage and JSON persistence, formatted live range-source values, empty and
missing-name sources, local name resize/rename, other-sheet source insertion,
and permanent deleted-source tombstones.

The mappings explicitly record the runtime rule-ID namespace, literal-source
schema, committed/unchanged outcomes, and string source-error codes. Source
errors are checked both through immutable source reads and rejected commands;
rejections retain snapshot identity. Shared temporal serial constructors and the
legacy JSON round-trip helper were reviewed and fingerprinted. Each mutating
fixture command additionally checks exact undo/redo; reload cases verify the
public loader and exact exported documents.

No production changes were needed for these cases. The reviewed ledger is now
92/871, leaving 779 declarations open. All 2,748 runtime tests pass, and the ten
new cases also pass with the final rejected-snapshot assertions. Runtime/parity
type builds, repository checks and `git diff --check` pass. Consumer, release,
and retirement gates remain open.

### Validation formula syntax and batch parity

Eleven further original validation declarations now have reviewed replacement
mappings. They cover relative/absolute operands, both bounds against a complete
batch, erroneous or nonscalar bounds, allow/warn/reject atomicity, calculated
proposed values, shared NOW evaluation time, table expansion and calculated
followers, custom-formula truth/error/blank behavior, and custom batch validation.
The original malformed `=1+` assertions reproduced accepted invalid definitions.

Validation create/apply/update now parse authored numeric/custom expressions
using the captured function registry and canonical decimal separator before any
publication. Parsing does not evaluate the expression or resolve its references;
valid expressions such as `=1/0` keep their existing validation semantics.
Syntax work is charged to the command budget. Parser failures become ordinary
invalid-validation rejections, leaving identity allocation and earlier batch
writes untouched. Document decoding remains separate from authoring validation.

Four additional runtime cases check invalid custom, first and second operands
through create/apply/update/batch, no publication or identity consumption, and
budget exhaustion before parsing. Three DOM cases verify whole-number warnings,
custom-formula warnings and custom-formula errors from semantic issue fields,
preserving the original UI messages without moving presentation keys into the
runtime. Their reviewed source and test fingerprints accompany the mappings.

Validation: all 2,763 runtime tests, 1,527 session tests and five validation-feedback
DOM tests pass. Runtime/parity type builds, repository checks, the replacement
production app build, and `git diff --check` pass. Parity is 103/871 reviewed,
with 768 declarations and the remaining rewrite gates open.

Localized validation authoring now has three session integration cases using the
original German numeric, British date, and time-bound input strings. They exercise
the dialog command path, normalized editor read models, literal/formula bounds,
rejected cell inputs, warning precision, and invalid-draft preservation of rules
and undo/redo history. This supplements canonical runtime tests; it does not yet
close additional legacy parity declarations. All 1,530 session tests, the session
type build, repository checks, and `git diff --check` pass.

Text-length dialog coverage additionally rejects invalid first and second bounds
without altering authored rules or undo/redo history. Formula-bound integration
checks calculated text acceptance, dependency edits, and restoration of the prior
constraint after undo. Both new cases and all 1,532 session tests pass, as do the
session type build and repository checks. These consumer cases supplement the
runtime comparison and persistence suites; the reviewed parity count is unchanged.

The existing numeric-comparison mapping now also cites an exact port of its eight
original fixtures: thresholds, values, row positions, alternating numeric modes,
20x8 dimensions and default blank handling. Public writes preserve the original
validation decisions and additionally check semantic rejection details, rejected
snapshot identity and exact undo/redo. All 2,764 runtime tests pass. A strict-null
test-access issue found by the build was corrected; the focused case, runtime and
parity type builds, repository checks and diff checks pass afterward. This
strengthens an existing mapping, so the count remains 103/871.

Three additional blank-validation declarations now have reviewed mappings:
case-insensitive list acceptance with custom warnings (including an unchanged
blank write), checkbox clearing with its custom warning, and duplicate batch
writes whose final value is an allowed blank. A fourth runtime case covers
rejection through content writes and range clearing. The legacy deletion
declaration remains open: `cells.clearAll` removes validation coverage, whereas
the old low-level cell deletion preserves it. Those operations must not be
equated in the remaining consumer migration. All 2,768 runtime tests, runtime and
parity type builds, repository checks and diff checks pass. Reviewed parity is
106/871; 765 declarations remain open.

The original checkbox lifecycle declaration is now mapped end to end: existing
invalid content, allowed blanks, boolean edits, clearing, atomic batch rejection,
row insertion, and persistence of identity, condition, presentation and coverage.
The replacement also verifies enforcement after public reload and exact insertion
undo/redo. All 2,769 runtime tests, runtime/parity type builds, repository checks
and diff checks pass. Reviewed parity is 107/871, with 764 declarations open.

Bulk validation replacement now has both runtime and real persistence-host
evidence. A single batch replaces A2:A3 with a new list and checkbox while
retaining the old A1 rule, publishes once, and assigns three unique identities.
The app host saves exactly once through its native serializer, reloads the exact
document, and persists undo correctly. Captured legacy IDs migrate to allocated
runtime identities. All 2,770 runtime tests and 22 persistence tests pass, along
with runtime/parity type builds, the replacement production app build, repository
checks and diff checks. Reviewed parity is 108/871, with 763 declarations open.

Three pure-helper declarations are now verified in their owning packages:
data-validation rule cloning/formula rewriting, legacy numeric-operand
normalization, and all original conditional-format formula variants in core.
The auditor now inventories these domain packages alongside runtime tests; its
regression test excludes legacy workbook tests from replacement evidence and
checks that paths are unique. Manual mappings and fingerprint requirements are
unchanged. All 95 core tests, six data-validation tests, both package builds,
four evidence-checker tests, repository checks and diff checks pass. Reviewed
parity is 111/871, with 760 declarations open.

Three structural-validation declarations now reproduce the original fixtures:
table and column renames followed by column deletion, rejected header edits
validated against rewritten rules, and custom-formula anchors through row
insertion, name/sheet renames, anchor deletion and JSON reload. Every accepted
operation also verifies exact undo/redo; rejected operations retain snapshot
identity. All 2,773 runtime tests, runtime/parity type builds, repository checks
and diff checks pass. Reviewed parity is 114/871, with 757 declarations open.

Calculated-scalar validation now reproduces the original numeric, text, error,
empty-formula and overlapping blank-rule cases through JSON reload, with extra
public reload enforcement and exact override undo/redo. Two parsing cases also
verify the actual shared parser boundary: the unvalidated three-cell batch parses
three times, and the mixed ten-cell batch parses ten times. The latter improves
the legacy eleven-call path by reusing prepared values for validation; an invalid
follow-up write proves enforcement remains active. All 2,776 runtime tests,
runtime/parity type builds, repository checks and diff checks pass. Reviewed
parity is 117/871, with 754 declarations open.

German numeric, British date, and time validation declarations now combine
runtime evidence with reviewed session authoring fixtures. The session tests use
the original bound strings, coordinates, identities and invalid-bound inputs;
runtime checks cover canonical numeric enforcement and temporal reload. Reviewed
UI mapping preserves legacy message keys from semantic constraints. The German
case additionally preserves normalized cell input and its whole-number rule.
All 2,777 runtime tests, 1,532 session tests, runtime/parity and session type
builds, repository checks and diff checks pass. Reviewed parity is 120/871,
with 751 declarations open.

The final main-suite validation-clear declaration now maps its unformatted
cell-data deletion to an atomic content/format clear that retains validation;
the other two content-clear paths preserve exact rejection coordinates and
unchanged snapshots. This does not equate cell-only deletion with Clear All,
which intentionally removes range rules, or claim unrelated metadata parity.

The adjacent prospective range-list suite exposed missing allowed-choice text.
Runtime validation issues now capture owned, budgeted `allowedValues` from the
proposed transaction for warnings and rejections. The app localizes those choices
while preserving custom-message and source-error precedence. A rejected paste
can therefore explain its proposed choices without installing its source cells.
Two original 6x6 fixtures verify exact warnings/rejections and four-versus-zero
changed cells; DOM checks preserve the original English messages and French
localization. A compiled Bun.WebView test exercises both pastes and verifies the
rejected workbook's saved bytes remain unchanged; both screenshots were reviewed.

All 2,781 runtime tests, 1,532 session tests, seven feedback DOM tests, the compiled
browser case, runtime/parity/session builds, replacement production app build,
repository checks and diff checks pass. The main data-validation suite has no
unmapped declarations. Overall reviewed parity is 123/871, with 748 declarations
and the remaining consumer, I/O, performance and retirement gates still open.

All three minimal-workbook declarations and the public-facade declaration now
have reviewed replacement mappings. Core arithmetic works without optional
packs; SUM produces a NAME error until the aggregate pack is explicitly supplied;
the original conditional-format rule persists and reloads without standard
evaluator packs. Public callable availability, parser privacy and detached reads
are checked alongside existing detached command/history tests. Serializable
errors, allocated rule identities and explicit anchors are documented API
migrations. All 2,785 runtime tests, runtime/parity type builds, repository checks
and diff checks pass. Reviewed parity is 127/871, with 744 declarations open.

Seven construction-validation declarations now have public-loader mappings for
canonical named-range keys, raw scopes, exact REF tombstones and missing Pivot
owners. The regression exposed rejection and subsequent calculation removal of
saved broken names retaining former Pivot ownership. Loading and recalculation
now preserve those tombstones; sheet deletion explicitly removes live names
owned by the deleted Pivot while retaining the established deletion behavior.
Exact metadata, caller-input detachment and JSON reload are verified. All 2,790
runtime tests, runtime/parity builds, repository checks and diff checks pass.
Reviewed parity is 134/871; 737 declarations and the remaining migration gates
remain open.

Table construction now has public loading/import regressions for the original
five malformed identities/geometries and five malformed typed payloads. All nine
legal total functions retain their exact metadata and six style flags through
authored import and JSON reload. Explicit total overrides represent retained
Coffee/20 cells from the original raw fixture; the mapping does not claim legacy
file migration or total calculation equivalence. Partial legacy table styles
remain open for the native migration path. All 2,793 runtime tests, runtime/parity
builds, repository checks and diff checks pass; reviewed parity is 137/871 with
734 declarations open.

The original single-cell/overlapping merge cases and 30,000 disjoint-merge
construction case now have public-loader mappings. Transposing the large fixture
exposed a quadratic active-set scan that exhausted the default dependency budget.
Large catalogs now use a coordinate-compressed segment-tree row sweep, with
inclusive boundary ordering, budgeted sorting/storage/index traversal and no
covered-cell enumeration. Tiny catalogs retain the bounded direct scan. Both
30,000-merge orientations load under default limits and the original five-second
test timeout. An independent occupied-cell oracle covers adjacent, crossing and
nested layouts; exhaustion leaves caller geometry unchanged. All 2,797 runtime
tests, runtime/parity builds, repository checks and diff checks pass. Reviewed
parity is 139/871; 732 declarations and the remaining migration gates stay open.

Five additional construction declarations now map original border ownership,
rule bounds, blank/missing conditional-format and data-validation IDs, and
within-collection duplicate IDs to public-loader rejections. The unmodified
four-rule fixture reloads exactly; adding another rule receives rule-5 without
colliding with either restored collection. No production fix was needed for
these cases. All 2,803 runtime tests, runtime/parity builds, repository checks
and diff checks pass. Reviewed parity is 144/871; 727 declarations remain open.

Eight additional construction declarations now cover blank catalog identities,
malformed Pivot source/report metadata, object geometry, required slicer and
PivotChart owners, eight malformed raw slicer fields, and typed list/timeline
payload retention. The original three-column sales records and report placements
are retained; generated identities and the result-revision storage location use
the replacement schema. Positive selection metadata is authored through the
slicer command so connected report filters agree; an unsynchronized raw selection
is explicitly rejected. This does not close legacy native-file migration.
The shared-source fixture reloads exactly. All 2,813 runtime tests, runtime/parity
builds, repository checks and diff checks pass. Reviewed parity is 152/871;
719 declarations and the remaining migration gates are open.

Seven chart construction declarations now have public-loader mappings for invalid
types and PivotChart claims, false enum options, missing/out-of-grid range
sources, missing tables/columns/names, five nested reference defects, valid table
and local-name sources, and local-name rejection from another worksheet. Valid
source and nested-reference metadata reload exactly. No production fix was
needed. All 2,820 runtime tests, runtime/parity builds, repository checks and diff
checks pass. Reviewed parity is 159/871; 712 declarations remain open.

Four allocation declarations now cover generated-ID continuation, final-ID
preservation after rejected conditional-format/validation creation, and rollback
of an exhausted atomic range-fill reservation batch. The validation case exposed
empty literal lists being accepted and consuming the final identity. Rule
creation/update/apply now reject empty literal lists before mutation; existing
imported empty definitions remain loadable. Exact document retention, absence of
failed-batch publication, and subsequent final-ID availability are asserted.
Caller-supplied identities enter through loading in the new API; low-level fill
metadata is replaced by semantic fill commands in an atomic batch. All 2,825
runtime and 1,532 session tests, runtime/parity builds, repository checks and diff
checks pass. Reviewed parity is 163/871; 708 declarations remain open.

Three mutation-preflight declarations now cover out-of-grid merge/rule rejection,
per-worksheet table bounds, and named targets/chart anchors. The name case exposed
range and formula-base authoring that could commit outside the target grid even
though native loading rejected that document. Name preparation now receives
worksheet dimensions and checks both endpoints/base cells against the owning
sheet. Valid boundary targets on a larger sheet still reload, and rejected edits
preserve existing definitions and publish nothing. The chart-reference session
fixture now uses a valid formula name referring outside the grid to preserve its
invalid-reference assertion. All 2,829 runtime and 1,532 session tests,
runtime/parity/session builds, repository checks and diff checks pass. Reviewed
parity is 166/871; 705 declarations remain open.

Three raw-data construction declarations now cover malformed rule payloads,
NaN border order and invalid perimeter styles through public loading. The new
format intentionally retains explicit priority 42 instead of the old constructor's
renumbering/rejection behavior; the mapped test requires exact document retention
and records this format migration. Both raw legacy and explicit-owner invalid
border styles reject, with a valid explicit-owner reload control. Legacy flat
border canonicalization remains open. No production changes were needed. All
2,833 runtime tests, runtime/parity builds, repository checks and diff checks
pass. Reviewed parity is 169/871; 702 declarations remain open, including 17 in
the construction-validation family.

Two owner-preflight construction declarations now cover missing validation range
sources with exact broken-reference metadata and slicer anchors at the worksheet
boundary. Missing unmarked sources and malformed/deleted markers reject loading
and updates; the exact deletedRange marker persists and reloads. Rejected slicer
creation publishes nothing and leaves object-1 available for the valid anchor.
No production changes were needed. All 2,835 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 171/871; 700
declarations remain open.

Three construction declarations now verify Pivot allocation after sheet
duplication, atomic rollback when the copy reservation is exhausted, and every
original generated-owner counter after exact document reload. Duplication retains
exact undo/redo; the copied source uses the shared Pivot/source cursor, so the
next report is pivot-6 after reports 1–4 and source 5. Near exhaustion, failed
copying leaves the final safe report ID and sheet-2 available. The combined
fixture reloads again after creating the next sheet/table/CF/DV/chart/Pivot. No
production changes were needed. All 2,838 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 174/871; 697
declarations remain open.

Two construction declarations now verify atomic range-copy growth with both rule
stores and invalid border-owner mutation rejection. The original target at row
6/column 1 receives yes while the sheet grows from four to seven rows; a single
publication exposes the new revision, cell and copied CF/DV ranges together.
Exact undo/redo and reload pass. Semantic copy/write commands replace preassembled
fill metadata; semantic cell-side borders replace direct edge-owner patches.
No production changes were needed. All 2,840 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 176/871; 695
declarations remain open.

Automatic chart, PivotChart and slicer insertion read models now disable insertion
when the next stacking index exceeds the safe-integer limit. Previously these
models advertised commands that the runtime would reject. A session regression
loads an object at the limit, checks all three unavailable models, verifies that
unsafe create/update commands leave the document unchanged, then deletes the
object and checks recovery without consuming an ID. The next chart uses object-2
at stacking index 1 and survives exact document reload. All 1,533 session tests,
the session build, repository checks and diff checks pass. Runtime code is
unchanged; its last full result remains 2,840 passing tests. Reviewed parity remains
176/871 because the corresponding legacy construction declaration also covers
object duplication, which this regression does not establish.

Construction coverage now checks reserved generated IDs for all six original
owner families: sheets, tables, conditional formats, validation rules, Pivots and
sheet objects. The public loader previously accepted oversized suffixes and
saturated the allocator. Identity restoration now rejects suffixes at the reserved
exhausted cursor or above it. Ordinary imported IDs and the final allocatable ID
still load exactly; noncanonical external IDs retain their existing handling.
The regression relabels keys and references together, with valid controls for
each family, so dangling references cannot explain rejection. The existing object
exhaustion test now uses the final allocatable ID and still verifies editing,
deletion and prevention of ID reuse. All 2,841 runtime and 1,533 session tests,
runtime/parity builds, repository checks and diff checks pass. Reviewed parity is
177/871; 694 declarations remain open.

Native v0/v1 migration now accepts historical partial table styles. The adapter
validates supplied flags before filling missing values from the established table
defaults; explicit false values survive. The format-neutral runtime retains its
complete-style contract. Both native versions previously failed the new regression
with an invalid-style error. They now migrate the original partial-style fixture,
reexport and reload the exact v2 document, and reject nonboolean flags, unknown
keys and invalid containers. All 71 native-format tests, the native-format build,
repository checks and diff checks pass. The parity inventory now includes tests
owned by the native adapter so this historical compatibility guarantee can be
mapped at its proper layer. Reviewed parity is 178/871; 693 declarations remain
open. Runtime and session code are unchanged in this step.

Native v0/v1 migration now converts legacy flat border styles into explicit cell
contributions. It uses worksheet dimension overrides when present and workbook
defaults otherwise: perimeter edges get their sole in-grid owner, internal edges
get both owners, and legacy precedence remains zero. Raw styles pass through to
strict runtime validation, so invalid widths, line styles and unknown fields are
not normalized away. Both versions previously failed the new regression; all
three original perimeter/internal/default-grid scenarios now preserve exact
owners and styles, leave inputs unchanged, and survive complete v2 document
round trips. All 73 native-format tests, its build, repository checks and diff
checks pass. Three reviewed construction declarations bring parity to 181/871;
690 remain open. Runtime and session code are unchanged in this step.

Native v0/v1 validation migration now wraps historical numeric operands as typed
literals and supplies omitted allowBlank/invalidBehavior defaults. Explicit
false/warn settings and second operands survive; null, string and unknown behavior
flags remain invalid. The original reversed CF/DV ranges and internal flat border
retain their exact meaning through migration and a full v2 round trip. Both
versions failed the regression before the adapter change. All 75 native-format
tests, its build, repository checks and diff checks pass. Reviewed parity is
182/871; 689 declarations remain open. Runtime and session code are unchanged.

Native v0/v1 PivotChart migration now discards the historical ordinary-chart
category and series range overrides, retaining the Pivot-result source and series
presentation. Both versions previously rejected the original missing-sheet
override fixture. Invalid presentation and unknown fields still reject, as do
missing-sheet overrides on ordinary charts. Separate regressions confirm the
existing manual refresh default and sparse ordinary bubble-chart source behavior.
Both cases reexport and reload exact v2 documents. All 79 native-format tests,
its build, repository checks and diff checks pass. The two reviewed declarations
bring parity to 184/871; 687 remain open. Runtime and session code are unchanged.

Custom conditional-format identity coverage now verifies the replacement API
boundary explicitly: custom IDs arrive through document loading, while create
commands allocate IDs and reject caller-injected identity fields. The custom-rule
fixture loads exactly; duplicate imported IDs, unsafe reserved IDs and injected
create identities reject without changing the document. The next create still
receives rule-1 and both rules survive exact reload. No production change was
needed. All 2,842 runtime tests passed; after replacing the test's clone helper
with JSON cloning for the headless TypeScript configuration, its focused test,
both runtime builds, repository checks and diff checks pass. Reviewed parity is
185/871; 686 declarations remain open.

The runtime now exposes object.duplicate for charts, images and slicers. It copies
the source with a 24-pixel anchor offset, a Copy name suffix and the next stacking
index through the existing creation validators and shared identity allocator.
Slicer connections/presentation survive; selection ownership stays with the
original object. Regressions cover exact chart/image history and reload, selected
slicer duplication without report/filter changes, missing/protected objects,
identity exhaustion and stacking exhaustion with recovery. The session's stacking
limit regression now dispatches duplication as well. All 2,846 runtime and 1,533
session tests, runtime/parity/session/app builds, repository checks and diff checks
pass. The command is available through session dispatch; dedicated app duplication
controls still need wiring. Reviewed parity is 186/871, with all 59 construction
declarations mapped and 685 declarations elsewhere remaining open.

The replacement workspace now offers a localized Duplicate object control for a
selected chart, image or slicer. Session derives its descriptor and availability
from selection, editing, visibility, protection and stacking state; React only
dispatches the descriptor. A session regression checks availability and recovery,
and a French DOM test duplicates an image and undoes it exactly. A compiled
Bun.WebView test selects and duplicates a chart, with the resulting copy and
control visually inspected. All 1,534 session tests, the focused DOM test, session
and compiled app builds, repository checks and diff checks pass. Runtime remains
at its last full result of 2,846 passing tests; reviewed parity remains 186/871.

Object duplication now dispatches a revision-bound session command that selects
the new copy only while its captured navigation epoch still owns selection.
Later navigation survives pending duplication; stale descriptors and attempts
during cell editing reject without changing the workbook. The image DOM test and
compiled chart browser test now require selection of the copy, and the updated
screenshot confirms that the inspector follows it. All 1,535 session tests, the
focused DOM and browser tests, session/compiled app builds, repository checks and
diff checks pass. Runtime code and parity counts are unchanged.

Mutation/construction parity now covers ordinary and multi-sheet write growth.
The original 4x4 fixture grows to 5x4 and then 6x5; a two-sheet write batch grows
the sheets to 7x4 and 4x8 together. Unsafe coordinates and missing sheets reject
without changing any cell, dimensions or revision. Exact reload and multi-sheet
undo/redo pass. No production changes were needed. All 2,848 runtime tests,
runtime/parity builds, repository checks and diff checks pass. Reviewed parity is
188/871; 683 declarations remain open.

Object duplication availability now also checks both proposed anchor offsets.
The session previously offered duplication for valid imported offsets that would
overflow after the copy offset was added. Independent-axis regressions verify
disabling at MAX_SAFE_INTEGER-12 and recovery at the safe boundary. The original
runtime fixture additionally proves rejection without ID consumption, correction
of the source anchor, object-2 allocation at offsets 24/24 and exact reload. All
2,849 runtime and 1,536 session tests, runtime/parity/session builds, repository
checks and diff checks pass. Reviewed parity is 189/871; 682 declarations remain
open.

Chart mutation/construction parity now covers all eleven original invalid creation
references and eleven source/nested update variants. Each rejects without changing
the document or revision, including missing/out-of-grid references in categories,
series values/names, chart titles and axis titles. Invalid creation leaves object-1
available. Ordinary unresolved Pivot sources remain valid in the original columns
and rows orientations and reload exactly. No production changes were needed. All
2,851 runtime tests, runtime/parity builds, repository checks and diff checks pass.
Reviewed parity is 191/871; 680 declarations remain open.

Validation mutation parity now checks direct custom/numeric formula anchors and
replacement anchors against the effective 4x4 grid. Invalid row/column anchors
reject without document or revision changes and leave rule-1 available for the
valid 3,3 anchor. A subsequent invalid apply also preserves existing rule coverage;
exact replacement undo/redo and reload pass. No production changes were needed.
All 2,853 runtime tests, runtime/parity builds, repository checks and diff checks
pass. Reviewed parity is 193/871; 678 declarations remain open.

Deleted-range validation compatibility now has a combined mutation/transfer
regression. All original malformed markers reject on create/apply and loading;
fabricated copy capabilities cannot introduce their metadata. Valid markers use
the first two rule IDs as before, survive captured paste and semantic fill, and
reload exactly. Transfer commands use validated captured owners instead of the
legacy caller-assembled bundle/fill metadata. No production changes were needed.
All 2,854 runtime tests, runtime/parity builds, repository checks and diff checks
pass. Reviewed parity is 194/871; 677 declarations remain open.

Copy/fill formula-anchor parity now verifies the migration from caller-assembled
metadata to validated source ownership. An invalid stored anchor cannot load and
a fabricated copy capability cannot change the destination. Genuine paste reserves
the captured identity, assigns rule-2 and projects its anchor to the copied range.
Invalid apply leaves rule-1 available; subsequent semantic fill copies the valid
rule while retaining its original formula program and anchor. Exact history and
reload pass. No production changes were needed. All 2,856 runtime tests,
runtime/parity builds, repository checks and diff checks pass. Reviewed parity is
196/871; all ten mutation/construction declarations are mapped and 675 declarations
elsewhere remain open.

Cell-arithmetic compatibility now exercises all seven legacy operand/operation
scenarios through public captured-range paste. Addition, subtraction,
multiplication and division retain the expected numeric results; absent operands
coerce to zero, and division by zero and text arithmetic retain spreadsheet errors.
Each case verifies a single publication, exact undo/redo and JSON reload including
the resulting value. The legacy null source is represented by an absent captured
cell under the new command API. No production changes were needed. All 2,858
runtime tests and runtime/parity builds pass. Reviewed parity is 198/871;
673 declarations remain open.

Scalar input compatibility now maps eight original integration declarations:
numbers/text/booleans, French booleans, scientific notation versus JavaScript-only
literals, date/time serials, ambiguous slash text, locale date ordering, explicit
date ordering and configured numeric separators. Three additional declarations
cover percent values and inferred formats, removal of inferred formats on later
edits, and preservation of explicit formats. Public commands retain every original
fixture and expected value, with exact undo/redo and JSON reload checks. No
production changes were needed. The full runtime suite passed 2,866 tests before
the three additional percent tests, which also pass in their focused run.
Reviewed parity is 209/871; 662 declarations remain open.

Mixed bulk-input compatibility now verifies localized parsing, dependent formulas,
bold/italic format ownership, content clearing and owner deletion through atomic
semantic batches. Each batch publishes once and restores/reloads exactly. Four
settings integration mappings verify committed text and date preservation,
automatic versus explicit function language, and space grouping separators.
Localized editor input is checked separately from canonical formula storage.
No production changes were needed. All 2,874 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 214/871;
657 declarations remain open.

Formula-pack instance isolation and explicit preset composition retain the
original DOUBLEUP and SUM fixtures through public commands, exact history and
JSON reload. Standard packs remain an explicit host choice. All 2,876 runtime
tests, runtime/parity builds and repository checks pass. Reviewed parity is
216/871; 655 declarations remain open. The two legacy in-place hydration cases
remain unmapped: the replacement mount preloads packs and its runtime registry is
fixed. The cutover audit now records the required lifecycle verification explicitly.

The runtime hydration gap is now implemented through queued trusted host
installation. Formula environments follow immutable state identity in private
weak storage; preparation never changes an existing state's environment. Formula
reconstruction and candidate settling run before publication and can suspend
through the existing scheduler/worker protocol. Stale authored work cannot restart
under an older environment after installation. Exact history restores registry
semantics as well as data, with no function reevaluation during restoration.
Eleven lifecycle tests cover original hydration fixtures, canonical French saves,
limits, cancellation, stale installation/copy, volatile replay, spill removal,
empty-workbook installation, observer commands and caller mutation of pack metadata.
Native loading continues to validate results against its supplied host functions.
All 2,887 runtime, 1,536 session, 79 native-format and 117 workbook-XLSX tests pass;
repository-wide builds and checks also pass. Reviewed parity is 218/871;
653 declarations remain open. The app still preloads functions before creating
its session; dynamic session-level host configuration remains a consumer concern.

Session-level host installation is now connected. An opaque capture owns function
definitions before submission without containing workbook state or publication
authority. It passes through the session's existing data-only command owner;
the runtime resolves it only at queued installation. Fabricated/serialized copies
are rejected. Tests verify interleaved edits/install/undo, coherent history,
caller mutation after submission, rejection, cancellation that releases queued
edits, and formula-assistance updates preserving active drafts and old snapshots.
All 2,888 runtime tests and the 1,540-test session suite pass; the subsequently
added formula-assistance case also passes in the focused five-test suite.
Runtime, session and app builds, repository checks and diff checks pass.
Reviewed legacy parity remains 218/871; 653 declarations remain open.

Six durable-settings integration declarations now have explicit public-runtime
evidence: configured/automatic currency, persisted locale and function language,
custom colors and committed scalar semantics across a locale override. Host
subscriptions serialize published documents, and reload/history checks retain
the original expectations. Reusing a custom color moves it to the front without
duplicates. Locale overrides after loading are explicit settings commands; dates
and percentages retain their authored values while editor text follows the new
locale. No production changes were needed. All 2,894 runtime tests, runtime/parity
builds, repository checks and diff checks pass. Reviewed parity is 224/871;
647 declarations remain open.

Six persisted-filter integration declarations now have public runtime mappings.
They cover manual versus filtered row visibility, text and value-list criteria,
normalized color criteria, durable color-sort metadata when rows already have
the requested order, and canonical translation of French formulas during sorting.
Direct writes to derived filtered-row flags migrate to a durable filter criterion;
the same manual row 2 and filtered rows 4/6 are verified independently. Every
command checks exact history, and host-serialized documents reload with the same
metadata, visibility and formula results. No production changes were needed.
All 2,900 runtime tests, runtime/parity builds, repository checks and diff checks
pass. Reviewed parity is 230/871; 641 declarations remain open.

Twelve formula-entry integration declarations now retain their original fixtures
through public commands: empty-input clearing, dependency recalculation, literal
and postfix percentages, exponentiation, leading-plus shorthand, English/French
aliases, decimal commas, localized nested array functions and locale-aware value,
date and time conversion. Expected canonical text and values are checked, with
exact undo/redo and JSON reload for every write. No production changes were needed.
All 2,912 runtime tests, runtime/parity builds, repository checks and diff checks
pass. Reviewed parity is 242/871; 629 declarations remain open.

Eight criteria/statistics declarations now retain their original public-runtime
fixtures: French criteria aggregates, formula-based database criteria, omitted
regression arguments, sparse PROB pairing, AGGREGATE error options and all nineteen
codes, both SUBTOTAL code families, and intermediate hidden/filtered-row aggregate
results. Derived row-flag injection again migrates to a stored filter criterion.
All exact/approximate expectations, histories and JSON reloads pass. No production
changes were needed. All 2,920 runtime tests, runtime/parity builds, repository
checks and diff checks pass. Reviewed parity is 250/871; 621 declarations remain open.

Four more integration mappings cover SUBTOTAL transitions through text/color
filters and formatting, French TODAY/NOW aliases, clock-driven volatile updates,
and random reruns. Clock results survive exact history and reload under a later
host clock. The random mapping explicitly documents the architectural change:
the original global-cursor samples are replaced by per-command captured seeds
and per-formula streams, with bounded results, changed reruns, exact retained
seeds and no entropy consumption during history/reload. No production changes
were needed. All 2,924 runtime tests, runtime/parity builds, repository checks
and diff checks pass. Reviewed parity is 254/871; 617 declarations remain open.

Five localized formula declarations now retain exact original settings, input text,
canonical storage and scalar results: explicit decimal-comma override, default
comma argument separation, French IF/TRUE, IFERROR/FIND and DATE. Each write also
checks exact undo/redo and JSON reload including canonical text and result. No
production changes were needed. All 2,929 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 259/871; 612 declarations
remain open.

Five more original integration declarations now cover Unicode scalar text
semantics, leap-day/ISO-week date calculations, business dates with holiday
ranges, and exact canonical storage of French date and business-date formulas.
All original positions, inputs, expected results and YEARFRAC precision are
retained; every write checks accumulated formulas plus exact history and JSON
reload. No production changes were needed. All 2,934 runtime tests, runtime/parity
builds, repository checks and diff checks pass. Reviewed parity is 264/871;
607 declarations and the remaining cutover gates are still open.

Five further integration declarations now retain custom-weekend date formulas,
French international-date canonicalization, scalar logical/text calculations,
and English/French scalar math. Original weekend codes/masks, holidays, epoch
conversion, booleans, positions and numeric tolerances are preserved. Accumulated
results and canonical inputs also survive every exact history and JSON reload.
No production changes were needed. All 2,939 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 269/871; 602 remain open.

Three original integration declarations now verify scalar range concatenation
through dependency edits, twelve trigonometric/hyperbolic functions, and six
French trig inputs with exact canonical text. CONCAT retains both original
row-major results and absent spill metadata; empty neighboring cells and the
registered CONCATENATE canonical name are additionally checked. Original trig
positions and numeric tolerances are preserved. Each write verifies exact history
and JSON reload. No production changes were needed. All 2,942 runtime tests,
runtime/parity builds, repository checks and diff checks pass. Reviewed parity
is 272/871; 599 declarations remain open.

Four original reciprocal-trig and rounding/parity declarations now retain every
input, position, canonical French formula, numeric tolerance and boolean result.
The three large-input NUM cases retain their error category through the public
immutable error representation instead of legacy class identity. Every write
checks accumulated results plus exact undo/redo and JSON reload. No production
changes were needed. All 2,946 runtime tests, runtime/parity builds, repository
checks and diff checks pass. Reviewed parity is 276/871; 595 remain open.

Two original significance/combinatorics declarations now retain all 23 formula
inputs, negative modes/significance, factorial/combination results and original
French canonical text assertions. MROUND preserves its approximate tolerance;
other results remain exact. Every write verifies accumulated formulas plus exact
history and JSON reload. No production changes were needed. All 2,948 runtime
tests, runtime/parity builds, repository checks and diff checks pass. Reviewed
parity is 278/871; 593 declarations remain open.

Two original integer/series declarations now retain all coefficient and mixed
range inputs, GCD/LCM/MULTINOMIAL results, range/array SERIESSUM calculations,
SUMSQ behavior and French canonical formulas. Exact results and original series
tolerances are preserved. Every write also checks fixture values/errors,
accumulated formulas, exact history and JSON reload. No production changes were
needed. All 2,950 runtime tests, runtime/parity builds, repository checks and diff
checks pass. Reviewed parity is 280/871; 591 declarations remain open.

Four original lookup/error declarations now retain exact reference geometry,
vertical/horizontal lookups, reverse duplicate matching, approximate/missing
branches, French wildcard formulas and NA-aware logic. Original canonical text,
scalar results and error categories are preserved; legacy error class identity
maps explicitly to immutable public error records. Every write checks accumulated
values plus exact history and JSON reload. No production changes were needed.
All 2,954 runtime tests, runtime/parity builds, repository checks and diff checks
pass. Reviewed parity is 284/871; 587 declarations remain open.

Three original date/count and statistical declarations now retain mixed COUNT
arguments, CONFIDENCE.T truncation and localized canonical text, and the full
57-value FORECAST.ETS sample in both original 100-by-12 workbooks. Every original
result and precision is retained; DIV0 class identity maps to public error data.
Every fixture and formula write checks accumulated values, exact history and
JSON reload. No production changes were needed. All 2,957 runtime tests,
runtime/parity builds, repository checks and diff checks pass. Reviewed parity
is 287/871; 584 declarations remain open.

Three original conformity/reference declarations now retain R1C1 INDIRECT,
blank IFERROR, numeric/value errors, case-insensitive TEXTSPLIT, reference-return
CHOOSE/INDEX aggregation, nested subtotal handling and whole-column INDEX spills.
Every original scalar result and spill anchor/child assertion is preserved;
error class identity explicitly maps to immutable error records. Every write
verifies accumulated results, exact history and JSON reload including spills.
No production changes were needed. All 2,960 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 290/871; 581 remain open.

Three original projection declarations now retain computed-array INDEX and both
XLOOKUP spill orientations, with exact values, source positions and anchor/child
metadata. The original computed-array source edit changes the child from 5 to
50 while retaining its owner. Each write checks exact history and JSON reload;
projection values and metadata are rechecked at both boundaries. No production
changes were needed. All 2,963 runtime tests, runtime/parity builds, repository
checks and diff checks pass. Reviewed parity is 293/871; 578 remain open.

Three more spill declarations now retain blocker recovery via clearContent,
anchor replacement cleanup and lifted comparison error cells, including original
values and spill metadata through exact history and JSON reload. A fourth case
reveals a real contract mismatch: direct child writes now reject instead of
blocking the existing spill. That legacy declaration remains unmapped and is
tracked explicitly in `workbook-runtime-requirements.md`; the new atomic-rejection
test does not count as parity. The full sample/reload ETS test exceeded the default
five-second test timeout under suite contention; its scoped timeout is now fifteen
seconds with all assertions retained. No production behavior was changed.
All 2,967 runtime tests, runtime/parity builds, repository checks and diff checks
pass. Reviewed parity is 296/871; 575 declarations remain open.

The direct spill-child write mismatch is now fixed. The cells.write guard had
prevented the original supported behavior; removing that guard lets existing
recalculation author the blocker, replace the anchor result with SPILL and retire
the generated footprint. Separate clear/copy/fill/range protections remain intact.
The original child-edit declaration now retains every assertion through exact
history and JSON reload. Ordered batch tests cover an array followed by a child
write; calculation tests cover downstream dependents and restoration. A session
editor regression verifies the selected child commit and undo/redo of the spill.
All 2,967 runtime tests and 1,542 session tests pass, as do runtime/parity/session
builds, repository checks and diff checks. Reviewed parity is 297/871; 574 remain
open. The previously recorded direct-write mismatch is resolved.

Three original lifted-array declarations now retain arithmetic division with its
per-cell DIV0 result, ROUND with changing digit counts, and YEAR with source date
edits. Every original numeric result, anchor and mutation is preserved; child
ownership is additionally checked at commit, redo and JSON reload. Error class
identity maps explicitly to immutable error data. No production changes were
needed. All 2,970 runtime tests, runtime/parity builds, repository checks and diff
checks pass. Reviewed parity is 300/871; 571 declarations remain open.

The original lifted-unary-math declaration now retains its complete assertion
sequence: eight array formulas, per-cell NUM errors, angle conversions, exact
and approximate values, a spill anchor and all three source edits. Every write
also verifies exact history and JSON reload of the source/output rectangle within
the current grid, retaining the original automatic column expansion. Immutable
error data replaces class identity; numeric tolerances are unchanged. No
production changes were needed. All 2,971 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 301/871; 570 remain open.

The original lifted-binary-math declaration now retains all 36 fixture values,
five LOG/MOD/POWER/QUOTIENT array formulas, six later edits and every original
value/error/anchor assertion. Exact results and numeric tolerances are unchanged;
error class identity maps to immutable records. Every write additionally checks
exact history and JSON reload across the source/output rectangle through column
O. No production changes were needed. All 2,972 runtime tests, runtime/parity
builds, repository checks and diff checks pass. Reviewed parity is 302/871;
569 declarations remain open.

The original lifted-ATAN2/significance declaration now retains all 44 source
values, nine array formulas, five edits and its complete value/error/anchor
assertion sequence. Exact and approximate values remain unchanged; immutable
errors replace class identity. Every write also verifies exact history and JSON
reload of the source/output rectangle through column U. No production changes
were needed. All 2,973 runtime tests, runtime/parity builds, repository checks
and diff checks pass. Reviewed parity is 303/871; 568 remain open.

Three original trig/text-array declarations now retain seven unary trig arrays,
all error/value expectations and source edits, LEFT error recovery after a length
edit, and RIGHT omitted defaults after a text edit. Exact anchors, scalar results
and original numeric tolerances are preserved; immutable errors replace class
identity. Each write verifies exact history and JSON reload across its source
and output rectangle. No production changes were needed. All 2,976 runtime tests,
runtime/parity builds, repository checks and diff checks pass. Reviewed parity
is 306/871; 565 declarations remain open.

Two original character/Roman-array declarations now retain CHAR/CODE/T blank
and error handling, ROMAN forms and ARABIC parsing, all initial outputs and later
corrections. Original anchors and error categories are preserved through immutable
error records. Every write checks exact history or unchanged snapshot identity,
then JSON reload of all source/output cells. No production changes were needed.
All 2,978 runtime tests, runtime/parity builds, repository checks and diff checks
pass. Reviewed parity is 308/871; 563 declarations remain open.

Three original formatted-text/IF declarations now retain exact TEXT, DOLLAR and
FIXED strings, omitted defaults, invalid-input errors, source edits and IF branch
selection with unselected errors. All original anchors and values remain;
immutable errors replace class identity. Every write verifies exact history or
unchanged identity and JSON reload across all source/output cells. No production
changes were needed. All 2,981 runtime tests, runtime/parity builds, repository
checks and diff checks pass. Reviewed parity is 311/871; 560 remain open.

Three original conditional-array declarations now retain IFERROR, IFS and SWITCH
branch selection, ignored unselected errors, selected DIV0 results, exact anchors
and source-edit transitions. The original assertion order and scalar results
remain; immutable error records replace class identity. Every write also checks
exact history or unchanged identity and JSON reload of the source/output region.
No production changes were needed. All 2,984 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 314/871; 557 remain open.

Two original financial-array declarations now retain PV, SYD, DOLLARDE,
FVSCHEDULE and omitted-default PV inputs, all original exact/approximate values,
error categories, anchors and edits. Immutable errors replace class identity.
Each write additionally verifies exact history or unchanged identity and JSON
reload across the three-row source/output rectangle. No production changes were
needed. All 2,986 runtime tests, runtime/parity builds, repository checks and diff
checks pass. Reviewed parity is 316/871; 555 declarations remain open.

Two original depreciation/TVM array declarations now retain DB/DDB/VDB and
PPMT/IPMT/ISPMT/EFFECT/NOMINAL/PDURATION fixtures, exact/twelve-decimal results,
error categories, anchors and all corrective edits. Immutable errors replace
class identity. Every write verifies exact history or unchanged identity and
JSON reload across the complete source/output rectangle. No production changes
were needed. All 2,988 runtime tests, runtime/parity builds, repository checks
and diff checks pass. Reviewed parity is 318/871; 553 remain open.

Three original information/conversion-array declarations now retain ISEVEN,
ERF.PRECISE, BASE, DEC2BIN, CONVERT, ISLOGICAL, ISNONTEXT and ERROR.TYPE behavior.
All original exact/twelve-decimal results, error categories, anchors and edits
remain; immutable records replace error class identity. Each write verifies exact
history or unchanged identity and JSON reload across the source/output rectangle.
No production changes were needed. All 2,991 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 321/871; 550 remain open.

Two original discrete-math/date-array declarations now retain EVEN, FACT,
COMBIN, BITAND, DELTA, DATE, HOUR, WEEKDAY, WORKDAY.INTL, YEARFRAC and EPOCHTODATE
fixtures, exact/ten-decimal results, error categories, anchors and corrective
source edits. Immutable errors replace class identity. Every write additionally
verifies exact history or unchanged identity and JSON reload across the complete
source/output rectangle. No production changes were needed. All 2,993 runtime
tests, runtime/parity builds, repository checks and diff checks pass. Reviewed
parity is 323/871; 548 declarations remain open.

Four original statistical/number-array declarations now retain PERCENTILE.INC/EXC,
LARGE, STANDARDIZE, TRIMMEAN, RANK.AVG/EQ, VALUE, NUMBERVALUE and SERIESSUM behavior.
All fixtures, assertions, error categories, anchors, tolerances and source edits
remain; a reverse-substitution check confirms the complete original test bodies.
Immutable errors replace class identity. Every write additionally verifies exact
history or unchanged identity and JSON reload across the source/output rectangle.
No production changes were needed. All 2,997 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 327/871; 544 remain open.

Five original lookup/shape-array declarations now retain MATCH, XMATCH,
VLOOKUP, HLOOKUP, ADDRESS, TAKE, SEQUENCE and TRANSPOSE fixtures and assertions.
Default/explicit lookup settings, reverse matches, address strings, spill child
ownership and stale-child removal after omitted-row SEQUENCE resizing remain.
Reverse-substitution checks confirm all original fixture/assertion bodies. Each
write also verifies exact history or unchanged identity and JSON reload across
the complete source/output rectangle. No production changes were needed. All
3,002 runtime tests, runtime/parity builds, repository checks and diff checks pass.
Reviewed parity is 332/871; 539 declarations remain open.

Six original stacking/reshaping declarations now retain HSTACK, VSTACK, TOCOL,
TOROW, WRAPROWS and WRAPCOLS behavior. All numeric/string outputs, NA padding
positions, scan/ignore options, anchors and child ownership remain. Immutable
error records replace class identity; reverse-substitution checks confirm every
original fixture/assertion body. Each write also verifies history or unchanged
identity and JSON reload across the complete source/output rectangle. No
production changes were needed. All 3,008 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 338/871; 533 remain open.

Seven original lambda-array declarations now retain MAKEARRAY, BYROW, BYCOL,
MAP, REDUCE and SCAN fixtures, exact values, anchors, children, omitted/explicit
initial values and combined source-edit recalculation. Reverse API substitution
confirms every original fixture/assertion body. Each write additionally verifies
exact history or unchanged identity and JSON reload across the full source/output
rectangle. No production changes were needed. All 3,015 runtime tests,
runtime/parity builds, repository checks and diff checks pass. Reviewed parity
is 345/871; 526 declarations remain open.

Eight original nested-lambda/selection/sort declarations now retain shadowed MAP
bindings, omitted TAKE/DROP arguments, CHOOSECOLS/CHOOSEROWS ordering, stable SORT
ties and multikey SORTBY behavior. All original fixtures/assertions remain under
reverse API substitution. Each write additionally verifies history or unchanged
identity and JSON reload. The full suite exposed five-second timeouts in two
existing seeded sequence tests; both passed separately, and their scoped limits
are now fifteen seconds without changing seeds or assertions. The repeated full
run passes all 3,023 runtime tests; runtime/parity builds, repository checks and
diff checks pass. Reviewed parity is 353/871; 518 declarations remain open.

Six original mixed-sort/unique/filter declarations now retain SORTBY cross-type
ordering and errors, UNIQUE duplicate rows and case-insensitive exactly-once
selection, equality/arithmetic FILTER masks and lifted SEARCH fallback states.
All fixtures, assertions, shapes and removed spill cells remain under reviewed
API substitutions. Every write additionally verifies history or unchanged
identity and JSON reload. No production changes were needed. All 3,029 runtime
tests, runtime/parity builds, repository checks and diff checks pass. Reviewed
parity is 359/871; 512 declarations remain open.

Four original projection/recovery declarations now retain column-axis FILTER,
SORT, SORTBY and UNIQUE edits; blocked LINEST recovery and coefficient changes;
circular-reference errors; and parse-error correction. The last case exposed a
runtime mismatch: invalid formula programs returned VALUE rather than the legacy
NAME error. Calculation now emits NAME for parse failures, and the existing
immutable-error test follows that contract. Original parity assertions remain.
Every write/clear verifies history or unchanged identity and JSON reload. All
3,033 runtime tests, runtime/parity builds, repository checks and diff checks pass.
Reviewed parity is 363/871; 508 declarations remain open.

Three original cross-sheet reference declarations now retain direct reference
values, unresolved REF recovery after sheet creation and quoted formula rewriting
on rename. Original default Sheet2 naming becomes explicit in sheet.create;
new identity is discovered from the committed document. All original assertions
remain, with exact history and JSON reload checks after every command across
both sheets. No production changes were needed. All 3,036 runtime tests,
runtime/parity builds, repository checks and diff checks pass. Reviewed parity
is 366/871; 505 declarations remain open.

Two original sheet visibility/color declarations now retain hidden-sheet formula
semantics, last-visible-sheet protection, normalized/invalid/copied/cleared tab
colors and detached persistence assertions. Boolean mutation outcomes map to
explicit command statuses; absent-sheet color reads use direct sheet absence.
All successful commands verify exact history and JSON reload; rejected/no-op
commands retain snapshot identity. No production changes were needed. All 3,038
runtime tests, runtime/parity builds, repository checks and diff checks pass.
Reviewed parity is 368/871; 503 declarations remain open. Numeric-index sheet
movement remains explicitly unreviewed pending its identity-based API mapping.

The original sheet-order declaration is now mapped after reviewing replacement
runtime and session movement APIs. IDs, formula text/value, repeated-move no-op,
missing source and detached persisted order remain. Numeric target indices have
been removed; the original invalid numbers are tested as malformed destination
identities, with separate missing-destination rejection. The evidence records
this API migration explicitly. Every command additionally verifies history and
reload or rejected/no-op identity. All 3,039 runtime tests, runtime/parity builds,
repository checks and diff checks pass. Reviewed parity is 369/871; 502 remain open.

Two original sheet-copy declarations now retain the complete table/local-name/
validation/conditional-format/print/chart fixture, copied ID freshness, formulas,
styles, rule and chart reference remapping, second-copy naming, invalid-copy
snapshot and persistence assertions. The separate external-target local name
keeps its original target while its scope follows the copy. Print/chart defaults
are explicitly completed as in the original kernel; movement destinations use
sheet identities. Every committed command also verifies history and JSON reload
across all sheets; rejection/no-op retains snapshot identity. All 3,041 runtime
tests, runtime/parity builds, repository checks and diff checks pass. Reviewed
parity is 371/871; 500 declarations remain open.

Two original copied-Pivot-name/duplicate-sheet-name declarations now retain the
complete Pivot source/report fixture and name remapping, plus both local Rate
names and case-insensitive rename rejection with unchanged references. Separate
legacy source/report creation maps to atomic pivot.create with allocated source
identity; original field IDs, bounds, measure and refresh policy remain. Every
committed command verifies history and JSON reload; rejection/no-op preserves
snapshot identity. All 3,043 runtime tests, runtime/parity builds, repository
checks and diff checks pass. Reviewed parity is 373/871; 498 remain open. Default
sheet naming after deletion still needs its session-owned behavior review.

The original default-sheet-name-after-deletion declaration now runs through the
actual replacement session naming read model. It exposed first-free-name reuse
and failure to reserve the workbook qualifier. The read model now follows the
original count-plus-one starting point and skips conflicting names, including
hidden sheets and workbook names. Original Sheet4, reference and reorder
assertions remain; a second test verifies reserved qualifier avoidance. Every
operation verifies session history, JSON reload and next-name suggestions. The
parity inventory includes a dedicated migrated-session directory, excluding old
session suites. All 1,544 session tests, session build, repository checks and diff
checks pass. Reviewed parity is 374/871; 497 declarations remain open.

Three original deleted-sheet/named-range declarations now retain REF after
source deletion, Sales range dependency recalculation and qualified workbook/
worksheet Rate resolution despite local shadowing. Both unknown qualifiers keep
NAME errors. All source edits, formulas and assertions remain; every command also
verifies history and JSON reload across all remaining sheets. No production
changes were needed. All 3,046 runtime tests, runtime/parity builds, repository
checks and diff checks pass. Reviewed parity is 377/871; 494 remain open.

Two original workbook-rename declarations now retain the complete named-formula,
validation, conditional-format, calculated-column and imported-total fixture,
plus qualifier-collision rejection. They exposed an over-rewrite of unresolved
Book1!Missing. Runtime renames now capture existing workbook-scope name keys and
rewrite only that membership. Bound formula programs persist the captured keys
for replay; older programs without keys retain their previous semantics. Tests
cover ownership, sequential rename/reload and malformed key decoding. All 3,054
runtime tests, runtime/parity builds, repository checks and diff checks pass.
Reviewed parity is 379/871; 492 declarations remain open.

The original initial-sheet/workbook-qualifier declaration exposed a constructor
regression: reserving Sheet1 as the workbook qualifier threw instead of naming
the initial worksheet Sheet2. Creation now selects Sheet2 while retaining the
initial sheet ID. The original name, value, named range and qualified formula
assertions are retained, with history and JSON reload checks after mutations.
All 3,055 runtime tests, runtime/parity builds, repository checks and diff checks
pass. Reviewed parity is 380/871; 491 declarations remain open.

Three original qualifier-reservation declarations now retain the full 5/7
workbook/worksheet Rate fixtures, case-insensitive sheet-rename rejection,
Data (2) copy reservation with Data (3) allocation, and Sheet2 default-name
reservation with Sheet3 allocation. The latter uses the actual session read
model suggestion. Every original formula/value assertion remains, with history
and JSON reload checks. No production change was needed. All 3,057 runtime
and 1,545 session tests, both package builds, repository checks and diff checks
pass. The first concurrent session run timed out in the existing 5,000-row
validated-fill case; the complete session rerun passed after other jobs finished,
without changing its timeout or assertions. Reviewed parity is 383/871; 488 remain
open. The persisted-workbook constructor override case remains unreviewed:
WorkbookLoadOptions intentionally contains host policies and no durable settings
override, so it needs an explicit migration assessment rather than a silent skip.

The persisted-qualifier case is now explicitly reviewed as an API migration:
load the saved document, then submit the former constructor override through a
settings command. Its collision rejection retains Sheet1 and the absent workbook
qualifier (canonical null), with exact snapshot/document identity. A collision
inside saved data is also rejected. This does not reintroduce constructor settings
overrides into loading. The original named-formula constants, relative/mixed
references, disjoint ranges and reusable LAMBDA fixture also passes with every
original value and source edit, plus history and JSON reload. Its explicit full
preset matches the legacy workspace setup. No production changes were needed.
All 3,059 runtime tests, runtime/parity builds, repository checks and diff checks
pass. Reviewed parity is 385/871; 486 declarations remain open.

Five original named-range lifecycle declarations now retain late Revenue
resolution, retarget/removal recalculation, Budget stability across sheet rename,
retained REF metadata after target deletion, and permanent REF in a formula name
after Inputs is deleted and recreated with value99. Every original input/value,
error type and name-metadata assertion remains. Immutable errors replace class
identity, and each command additionally checks history and JSON reload across all
surviving sheets. No production changes were needed. Reviewed parity is 390/871;
481 declarations remain open.
All 3,064 runtime tests, runtime/parity builds, repository checks and diff checks
pass for these additions.

Four original named-range persistence/deletion declarations now retain the exact
Budget target-row deletion and REF metadata, saved Revenue definition fields and
value30, TaxRate formula/comment/value20 with a retained deleted target, and A1/
TRUE name rejection. The two persistence cases now use host subscriptions to
JSON-save committed documents and explicitly load those saved values; this
preserves persistence behavior while removing browser/storage ownership from the
engine. All original assertions remain, with additional history/reload checks.
No production changes were needed. Reviewed parity is 394/871; 477 remain open.
All 3,068 runtime tests, runtime/parity builds, repository checks and diff checks
pass for these additions.

Four original name-scope declarations now retain worksheet precedence and local
rename isolation, definition-aware rewriting of qualified uses, unchanged LAMBDA
parameters/bindings after a colliding range-name rename, and restored worksheet
scope with value24. Every original fixture/assertion remains, plus history and
JSON reload checks. Persistence uses host subscription capture. No production
changes were needed. All declarations in the original integration named-ranges
suite now have reviewed mappings. Overall reviewed parity is 398/871; 473 remain
open, so this does not complete the broader baseline or consumer migration.
All 3,072 runtime tests, runtime/parity builds, repository checks and diff checks
pass for these additions.

Four original document-format declarations now retain A1/B1 clearing, all eight
explicit text format fields, font-family trim/clear with bold preservation, and
font-size normalization from 5.2 to6 and 99 to72 followed by clearing. Explicit
undefined format removals remain exercised. Every original assertion is retained,
with exact history and JSON reload after each command. No production changes were
needed. Reviewed parity is 402/871; 469 declarations remain open.
All 3,076 runtime tests, runtime/parity builds, repository checks and diff checks
pass for these additions.

Four original border/dimension declarations now retain all edge styles and side
assertions, independent start/end seam contributors, column reset/clamping and
row minimum clamping. Legacy unspecified border owners were reviewed against the
original implementation: each in-grid owner is written in start/end order. The
replacement expresses those same contributions as explicit cell-side writes in
one command. Each command adds exact history and JSON reload checks. No production
changes were needed. Reviewed parity is 406/871; 465 declarations remain open.
All 3,080 runtime tests, runtime/parity builds, repository checks and diff checks
pass for these additions.

The original last-effectively-visible-row case exposed a missing manual-visibility
guard. Both axis visibility commands now reject a proposed hide that leaves no
visible entry on that axis, including filtered rows and collapsed outlines, while
allowing atomic unhide/hide swaps. The legacy raw filtered-row setter maps to an
actual no-header filter whose exact twenty-row mask is asserted before testing
the original row3 rejection. Reload retains this behavior. Additional row/column,
range/explicit, outline and history cases exercise the guard. Reviewed parity is
407/871; 464 declarations remain open.
All 3,085 runtime tests and 1,545 session tests, runtime/parity builds, repository
checks and diff checks pass with the guard in place.

Two original range-filter declarations now retain the complete text/blank/numeric,
column-clear, compound and color-filter sequence, plus range-target routing and
removal. Every original fixture, mask and criteria assertion remains. Column
patch/clear convenience methods map to filter.set with the retained criteria
for other columns; filter.remove preserves absence of the authored filter map.
History and JSON reload additionally compare calculated filtered-row masks after
each command. No production changes were needed. Reviewed parity is 409/871;
462 declarations remain open.
All 3,087 runtime tests pass. After fixing the test helper's readonly-compound
criteria typing with a detached JSON copy, both focused cases, runtime/parity
builds, repository checks and diff checks pass as well.

Two original table-filter declarations now retain table-owned criteria and row
masks, no-op removal of a nonexistent range filter, column clearing and table
filter removal, value sorting and color sorting with original table metadata.
Every original fixture and assertion remains except the explicitly documented
color representation migration: uppercase authored hex is compared through the
canonical lowercase document-color normalizer, preserving RGB identity. Commands
add exact history and JSON reload, including calculated masks. No production
changes were needed. Reviewed parity is 411/871; 460 declarations remain open.
All 3,089 runtime tests, runtime/parity builds, repository checks and diff checks
pass for these additions.

Three original date-filter/sheet declarations now retain Jan1/Jan2/Jan3 serials,
the afternoon timestamp, all four calendar-day criteria and exact masks, plus
sheet creation/Planning rename/deletion and sole-sheet deletion rejection. All
original assertions remain, with exact history and JSON reload across every
sheet and retained filter-mask checks. No production changes were needed.
Reviewed parity is 414/871; 457 declarations remain open.
All 3,092 runtime tests, runtime/parity builds, repository checks and diff checks
pass for these additions.

Eight original merge declarations now retain ordinary, horizontal and vertical
anchor/discard behavior, overlap rejection, exact-row reuse, incompatible-axis
rejection, single-column horizontal rejection and unmerge through a covered cell.
Authored cell absence is checked directly in the detached document; calculated
cell absence remains a separate assertion. The command explicitly requests the
legacy discard behavior, and rejection diagnostics preserve the original reason
distinctions. All original assertions remain, with history and JSON reload.
No production changes were needed. Reviewed parity is 422/871; 449 remain open.
All 3,100 runtime tests pass. After making authored literal-content assertions
explicit for TypeScript's content union, the eight focused cases, runtime/parity
builds, repository checks and diff checks pass as well.

The four original merged-cell formula cases, two subscription cases and budget
workflow now retain every original input/value/count assertion, with history and
JSON reload on formula/workflow mutations. Subscription cases preserve their
original publication sequence without extra history events. The final inventory
pass found one skipped late-spill-child declaration; its exact INDEX fixture and
E1 recalculation from1 to31 now pass with history/reload. Every declaration in
SpreadsheetEngine.integration.test.ts has a reviewed replacement mapping.
This completes that suite's review, not the full baseline or migration gates.
No production changes were needed. Overall parity is 430/871; 441 remain open.
All 3,108 runtime tests, runtime/parity builds, repository checks and diff checks
pass after adding the final late-spill case and rerunning validation.

Four original workbook-package declarations now retain dependent recalculation,
unrelated-cell structural sharing, the exact inline DOUBLEUP pack and unregistered
function isolation. The identity case records an explicit representation change:
public cell reads are detached projections, so strict identity is checked on both
canonical authored and calculated records while public values remain unchanged.
The original unchanged-record invariant is preserved without requiring shared
projection objects. Other cases add history/reload checks. No production changes
were needed. Reviewed parity is 434/871; 437 declarations remain open.
All 3,112 runtime tests, runtime/parity builds, repository checks and diff checks
pass for these additions.

Two original Go To declarations now run through the replacement session command,
retaining every reference input, sheet/range, canonical label and invalid-input
code. Worksheet-scoped names still shadow workbook names. The API migration is
explicit: result wrappers/discriminator fields were removed; canonical labels
and names are read from session recent targets instead. Tests additionally check
actual selection, invalid-input snapshot identity and all cases after JSON reload.
No production changes were needed. Reviewed parity is 436/871; 435 remain open.
All 1,547 session tests, session build, repository checks and diff checks pass
for these additions. Runtime implementation is unchanged.

The original chart lifecycle declaration now runs through replacement commands,
covering creation, anchor resize, duplication, detached snapshots, deletion and
restoration of both ordered objects. Each command also checks undo/redo and JSON
reload. The ledger records the sequential object-ID namespace migration and
checkpoint-to-command-history API change explicitly. No production changes were
needed. Reviewed parity is 437/871; 434 declarations remain open. All 3,113 runtime
tests, runtime/parity builds, repository checks and diff checks pass.

The original chart persistence declaration now exercises host-side serialization
of committed documents and runtime loading. The complete bubble-chart fixture
retains axis, legend, blank/hidden-row settings, normalized colors and the updated
series styles including an interior empty entry. The ledger explicitly records
normalization before strict commands and replacement of engine-owned persistence
with a host subscription. Undo/redo also verifies the persisted document. No
production changes were needed. Reviewed parity is 438/871; 433 remain open.
All 3,114 runtime tests, runtime/parity builds, repository checks and diff checks
pass for this addition.

The original range-backed chart declaration now checks all source values, category
and series labels with cell origins, live source editing, and switching from
column to row orientation through the replacement APIs. The ledger records the
read-model migration from aggregate label/mapping wrappers to chart samples and
source vectors; the original header and value-region semantics are asserted on
those returned vectors. Each command adds history and JSON reload verification.
No production changes were needed. Reviewed parity is 439/871; 432 remain open.
All 3,115 runtime tests, runtime/parity builds, repository checks and diff checks
pass for this addition.

The original table-backed chart declaration now checks stable selected column
IDs, exact value-cell origins, inserted rows, table renaming and the complete
headerless-table fixture. Headerless data retains the Series B label and both
Apr/May values. The ledger records how sample origins and absent header-cell
references replace the old mapping fields. Every command also verifies history
and reload for both charts. No production changes were needed. Reviewed parity
is 440/871; 431 declarations remain open. All 3,116 runtime tests, runtime/parity
builds, repository checks and diff checks pass for this addition.

Two original named-range chart declarations now run through replacement commands.
Explicit workbook scope survives document reload and separate local/global name
renames. Case-insensitive name resolution, row insertion and source redefinition
retain the original category/value results and shifted range coordinates. Each
command also checks history and JSON reload. The ledger records the chart-sample
and static-name read-model API migrations. No production changes were needed.
Reviewed parity is 442/871; 429 declarations remain open. All 3,118 runtime tests,
runtime/parity builds, repository checks and diff checks pass for these additions.

The original independent X/Y/bubble-size chart declaration now runs against
replacement commands. It retains all source values, exact source-cell origins,
header-derived series name, Scatter type and secondary-axis setting. The ledger
records how point samples replace the original value and mapping arrays. History
and JSON reload checks supplement the original assertions. No production changes
were needed. Reviewed parity is 443/871; 428 declarations remain open. All 3,119
runtime tests, runtime/parity builds, repository checks and diff checks pass.

Two original hidden-series chart declarations exposed and now cover a categorical
visibility mismatch. A hidden fixed-axis explicit Line/Area series previously
contributed an empty mask to shared alignment, erasing the visible series too.
Categorical roles now reject fixed-axis exclusions before merging category masks,
retaining the visible series and its original presentation index. Scatter and
Bubble retain their independent point projection. The first broader fix changed
Bubble empty-point behavior; that regression was corrected before completion.
The final full runtime suite passes all 3,121 tests with four workers, including
three unrelated cases that timed out in the earlier high-concurrency run.
Runtime/parity builds, repository checks and diff checks pass. Reviewed parity
is 445/871; 426 declarations remain open. Both original fixtures also check exact
history and JSON reload through the replacement chart APIs.

The original cross-sheet Scatter visibility declaration now verifies that hiding
a placeholder-source row leaves both explicit role pairs intact, while hiding a
real source row affects only its own series. Original categories, point indexes
and X/Y values are retained, with history and JSON reload checks after every
command. No production changes were needed. Reviewed parity is 446/871; 425
remain open. All 3,122 runtime tests pass with four workers; runtime/parity builds,
repository checks and diff checks also pass.

The original unequal-length Scatter declaration now checks both vertical and
horizontal X/Y ranges on separate sheets. Hiding the first X position leaves
only the original logical index 1 paired as Y20/X200. The original placeholder
source and all fixture values are retained, with history and JSON reload checks.
No production changes were needed. Reviewed parity is 447/871; 424 declarations
remain open. All 3,123 runtime tests pass with four workers; runtime/parity builds,
repository checks and diff checks also pass.

The original offset Bubble declaration now checks hidden and filtered rows across
category, X, Y and size ranges with different starting rows. Both two-point and
single-point outcomes retain exact values and cell origins; the original filter
and chart-option update sequence is preserved. Each command supplements those
assertions with history and JSON reload checks. No production changes were needed.
Reviewed parity is 448/871; 423 declarations remain open. All 3,124 runtime tests
pass with four workers; runtime/parity builds, repository checks and diff checks
also pass.

Two original inferred Bubble declarations now verify ordinary and transposed
label/X/Y/size layouts, exact source-cell origins, hidden-column projection and
switching back to a column chart without authoring inferred series. Both retain
the original values and source identity, adding history and JSON reload checks.
No production changes were needed. Reviewed parity is 450/871; 421 declarations
remain open. All 3,126 runtime tests pass with four workers; runtime/parity builds,
repository checks and diff checks also pass.

The original inferred Bubble row-gap declaration now verifies both hidden-row
and range-filter exclusion. Inferred X/Y/size values and all source-cell origins
remain aligned across the omitted middle row. The full original fixture and
option-replacement sequence are retained, with history and JSON reload checks.
No production changes were needed. Reviewed parity is 451/871; 420 declarations
remain open. All 3,127 runtime tests pass with four workers; runtime/parity builds,
repository checks and diff checks also pass.

The original implicit Bubble durability declaration now covers all three
independent fixtures: hidden header row, hidden label column, and offset category
labels with an omitted middle data row. It preserves the inferred role identity,
labels and numeric values, adding exact history and JSON reload checks. No
production changes were needed. Reviewed parity is 452/871; 419 declarations
remain open. All 3,128 runtime tests pass with four workers; runtime/parity builds,
repository checks and diff checks also pass.

Two original chart-category declarations now check hidden rows before chart
creation and stable category indexes across hidden/filtered middle rows. The Pie
case retains A/C at indexes 0/2 and values 10/30. The ledger explicitly records
that filter criteria now produce the exact row-2 exclusion instead of directly
mutating derived filter results. Both cases add history and JSON reload checks.
No production changes were needed. Reviewed parity is 454/871; 417 declarations
remain open. All 3,130 runtime tests pass with four workers; runtime/parity builds,
repository checks and diff checks also pass.

The original duplicate/blank/single-axis chart mapping declaration now checks
all three fixtures through the replacement read models. Duplicate Sales labels,
blank-category fallback, nonnumeric values and single-row/column boundaries are
retained. The ledger explicitly accounts for removed label wrappers and mapping
fields through actual sample origins, source vectors and raw cell assertions.
Every command adds history and JSON reload checks for all three charts. No
production changes were needed. Reviewed parity is 455/871; 416 declarations
remain open. All 3,131 runtime tests pass with four workers; runtime/parity builds,
repository checks and diff checks also pass.

The original ordered-series declaration now checks Expenses/Sales/Forecast order,
source indexes, normalized colors, explicit category labels and live edits to
category, series-name and value cells. It preserves the full original fixture,
adding history and JSON reload checks. The ledger records authoring normalization
before strict chart commands. No production changes were needed. Reviewed parity
is 456/871; 415 declarations remain open. All 3,132 runtime tests pass with four
workers; runtime/parity builds, repository checks and diff checks also pass.

The original offset-series alignment declaration now verifies Actual and Forecast
against shared categories when the middle Forecast row is hidden or filtered.
Original values, names, source-cell origins and the exact filter sequence are
retained; each command also checks history and JSON reload. No production changes
were needed. Reviewed parity is 457/871; 414 declarations remain open. All 3,133
runtime tests pass with four workers; runtime/parity builds, repository checks
and diff checks also pass.

The original parameterized source-less Pie declaration now checks horizontal
and vertical full-axis ranges on a 3×3 workbook with separate category/value
sheets. It retains every value and index, plus the named empty series after all
category rows are filtered. The ledger accounts for the removed synthetic source
wrapper through actual series references and point origins, and for derived
filter masks through exact asserted exclusions. History/reload checks supplement
both variants. No production changes were needed. Reviewed parity is 458/871;
413 declarations remain open. All 3,135 runtime tests pass with four workers;
runtime/parity builds, repository checks and diff checks also pass.

The original source-less cross-sheet Bubble declaration exposed another visibility
mismatch: fully hidden series remained as empty entries. The original Bubble
resolver removes empty visible projections for both explicit and inferred roles.
The replacement now follows that rule, while preserving durable inferred role
identity in chartSeriesDefinitions and an empty result for resolved all-hidden
charts. The earlier inferred-role test expectation of an empty-point visible
series was corrected to assert empty visible series and retained role identity.
The full original two-sheet fixture now passes with exact X/Y/size outcomes,
history and JSON reload checks. Reviewed parity is 459/871; 412 remain open.
All 3,136 runtime tests pass with four workers; runtime/parity builds, repository
checks and diff checks also pass.

The original unequal-length Bubble declaration now checks offset X/Y/size ranges
and exclusion of the first point in the shorter X range. Only logical position 1
survives, retaining Y20/X2/size200 and their exact source cells. The original
fixture is supplemented with history and JSON reload checks. No production
changes were needed. Reviewed parity is 460/871; 411 declarations remain open.
All 3,137 runtime tests pass with four workers; runtime/parity builds, repository
checks and diff checks also pass.

The original omitted-series declaration now verifies that hiding S1's Y column
and an offset X row cannot filter the remaining S2 Bubble series. The full
32-write fixture preserves all categories and S2 X/Y/size values, with history
and JSON reload checks. No production changes were needed. Reviewed parity is
461/871; 410 declarations remain open. All 3,138 runtime tests pass with four
workers; runtime/parity builds, repository checks and diff checks also pass.

The original unresolved-source-index declaration now verifies that narrowing the
source leaves the invalid series unable to affect valid Bubble points, even when
its offset source row is hidden. All 28 original writes, ranges, categories and
X/Y/size outcomes are retained, with history and JSON reload checks. No production
changes were needed. Reviewed parity is 462/871; 409 declarations remain open.
All 3,139 runtime tests pass with four workers; runtime/parity builds, repository
checks and diff checks also pass.

The original override-length declaration exposed category-count expansion from
an independent series longer than the chart source. Categorical projections now
cap category positions at the resolved source count, preserving full independent
series values. The original short-override fallback labels and long-override
truncation both pass, with exact history and JSON reload checks. Reviewed parity
is 463/871; 408 declarations remain open. All 3,140 runtime tests pass with four
workers; runtime/parity builds, repository checks and diff checks also pass.

The original chart-anchor and range-source structural declarations now retain
all original insert/delete sequences and assertions. Anchors move with row and
column edits and disappear when their anchor row is deleted; source ranges move,
shrink and are cleared when their last column is removed. Every command also
checks exact document/chart undo and redo plus JSON reload projections. No
production changes were needed. Reviewed parity is 465/871; 406 declarations
remain open. All 3,142 runtime tests pass with four workers; runtime/parity builds,
repository checks and diff checks also pass.

Three original cross-sheet chart declarations now verify category/name/value
range movement, extended Bubble series and chart/axis title reference movement,
and range-source detachment when the source sheet is deleted. All original
fixtures and assertions are retained, with exact command history and JSON reload
checks. No production changes were needed. Reviewed parity is 468/871; 403
declarations remain open. All 3,145 runtime tests pass with four workers;
runtime/parity builds, repository checks and diff checks also pass.

The original table/named-range chart source-sheet removal case now preserves both
chart detachments and the retained repairable #REF! name, with both-chart history
and reload checks. Two original Find declarations retain formula/display search,
case matching, whole-cell/range options and wildcard/escape outcomes on live and
JSON-reloaded snapshots. No production changes were needed. Reviewed parity is
471/871; 400 declarations remain open. All 3,148 runtime tests pass with four
workers; runtime/parity builds, repository checks and diff checks also pass.

The original Find ordering/wrapping declaration now runs through the session
navigation API, using selection for the legacy start-after position. It retains
both axis orders, same-sheet wrapping and the Archive!B1 workbook result, checks
live and reloaded sessions, and verifies navigation leaves workbook/history
unchanged. The original French formula-search case retains canonical stored input
and localized search text with history and reload checks. No production changes
were needed. Reviewed parity is 473/871; 398 declarations remain open. All 3,149
runtime and 1,548 session tests pass with four workers; runtime/parity and session
builds, repository checks and diff checks also pass.

The original populated and empty region/used-range declarations now run through
replacement session snapshots and navigation. The populated fixture retains the
format-only cell and horizontal border ownership, exact current/used extents and
last-cell coordinates. The empty fixture retains single-cell region selection and
no last used cell; the session owns that blank-cell selection fallback. Both run
live and after JSON reload and verify unchanged workbook/history during navigation.
No production changes were needed. Reviewed parity is 475/871; 396 declarations
remain open. All 1,550 session tests, the session build, repository checks and diff
checks pass. Runtime code is unchanged from its passing 3,149-test run.

The bounded current-region audit found that the replacement discarded the
legacy partial-bounds result. Limit-exceeded responses now preserve immutable
`partialRange` diagnostics while keeping `range: null`, so no incomplete rectangle
is exposed as a complete operation source. The original 15-by-15 cross fixture
retains all 30 writes, its full region, early-exit flag and partial-area assertions,
plus exact partial bounds, history, JSON reload and deep immutability checks.
The existing traversal-budget and remove-duplicates consumer tests pass. Reviewed
parity is 476/871; 395 declarations remain open. All 3,150 runtime tests,
runtime/parity and session builds, repository checks and diff checks pass.

The original Go To Special predicate declaration now retains all seven input
cells and all nine exact range arrays for blanks, constants, formulas, errors and
value-type combinations. The adjacent validation-coverage declaration retains
both list ranges, the separate boolean range, bounded intersections and used
extent. Every outcome runs live and after JSON reload, with exact document
history for every command. No production changes were needed. Reviewed parity
is 478/871; 393 declarations remain open. All 3,152 runtime tests, runtime/parity
builds, repository checks and diff checks pass.

The original bounded visible-cell declaration now retains its exact masks and
four output rectangles at the visibility reader boundary. Public runtime coverage
produces the same result using persisted filters, with supporting values outside
the queried A:D columns, and checks exact document/visibility history and JSON
reload after every command. This explicitly replaces imperative filtered-row
mutation with authored filters. No production changes were needed. Reviewed parity
is 479/871; 392 declarations remain open. All 3,153 runtime tests, runtime/parity
builds, repository checks and diff checks pass.

The original deferred-persistence declaration exposed eager snapshot export in
the replacement host. An optional host `scheduleSave` hook now defers snapshot
materialization, coalesces pending versions and supports cancellation. Flush and
disposal drain captured saves, late callbacks are ignored, and scheduler failures
fall back to saving. Existing default scheduling remains immediate. Typed initial
host dimensions preserve the original 20-by-10 fixture. The original latest-cell,
no-immediate-save, deferred-callback and saved-payload assertions now run through
the production native adapter and backend, with an actual reopen check. App-owned
persistence parity tests are included in the evidence inventory. Reviewed parity
is 480/871; 391 declarations remain open. All 26 browser-persistence tests, app
TypeScript and production builds, repository checks and diff checks pass.

The grid-growth audit exposed missing explicit runtime commands. `workbook.ensureGrid`
and `sheet.ensureGrid` now grow dimensions without inserting cells, retain the
legacy workbook default high-water mark, and compose named-formula caller binding
coverage. Sheet-only growth leaves siblings intact. Invalid dimensions reject and
failed batches publish no growth; imported prototype-key identities remain safe.
The two original growth declarations retain their no-shrink, snapshot, history and
reload assertions. The original persistence round trip now also runs through the
app/native adapter with the exact grid expansion, values, formula, bold format and
conditional rule. Reviewed parity is 483/871; 388 declarations remain open. All
3,159 runtime tests and 27 browser-persistence tests pass, along with runtime/parity
and app builds, repository checks and diff checks.

Three original snapshot/metadata declarations now retain freeze-pane persistence
and undo through the app/native adapter, gridline visibility through copies and
full checkpoint restoration, and isolated authored/calculated snapshots while a
live dependent formula changes. All original assertions are preserved through
explicit public-API migrations, with exact document restoration and reload checks.
No production changes were needed. Reviewed parity is 486/871; 385 declarations
remain open. All 3,161 runtime tests and 28 browser-persistence tests pass, along
with runtime/parity builds, the app TypeScript build, repository and diff checks.

Four original table declarations now retain generated metadata and column IDs,
missing/duplicate header naming, all named-range/name/overlap/negative-range
rejections, and rename/removal behavior with formula rewriting and filter cleanup.
Every successful command checks exact document history and native document reload;
failed commands retain the exact snapshot. The table identity spelling change is
recorded explicitly. No production changes were needed. Reviewed parity is 490/871;
381 declarations remain open. All 3,165 runtime tests, runtime/parity builds,
repository checks and diff checks pass.

Two original table-style declarations now retain all six style flags, hidden-header
normalization, filter cleanup, unchanged header data and no-op behavior, plus every
hidden-header filter and sort rejection. They exposed a missing sort guard: table
sorting now rejects hidden headers before either value or color sorting can change
the workbook. Successful commands retain exact history and document reload checks;
rejected commands preserve snapshot identity. Reviewed parity is 492/871; 379
declarations remain open. All 3,167 runtime tests, runtime/parity builds, repository
checks and diff checks pass.

The original table-resize declaration now retains the complete four-header fixture,
sequential criteria and sort, exact shrunk metadata and retained filter/sort, removal
of the dropped column criterion, and restored names on expansion. Public column
resize commands replace the original anchored width changes; all original outcomes
also carry document history and reload checks. No production changes were needed.
Reviewed parity is 493/871; 378 declarations remain open. All 3,168 runtime tests,
runtime/parity builds, repository checks and diff checks pass.

The original total-row declaration now checks sum/variance/sum definitions and
values, filtered recalculation, totals exclusion from descending sorting, and exact
removal of generated cells. Generated SUBTOTAL formulas explicitly name their table;
this syntax migration is recorded alongside all original outcomes. Every command
also checks document history and reload. No production changes were needed.
Reviewed parity is 494/871; 377 declarations remain open. All 3,169 runtime tests,
runtime/parity builds, repository checks and diff checks pass.

The original structured-reference lifecycle declaration now retains explicit and
implicit references, recalculation after edits, automatic row expansion, totals
references, header renaming and duplicate-header normalization. All original formula
rewrites and values are checked, with explicit qualification of generated totals
recorded as an API migration. Every semantic edit also checks document history and
reload. No production changes were needed. Reviewed parity is 495/871; 376
declarations remain open. All 3,170 runtime tests, runtime/parity builds, repository
checks and diff checks pass.

Two original structured-reference declarations now preserve spaced/special column
names, spans and table areas, calculated-column propagation, invalid current-row
errors, totals lookup and header rewrites, plus row/formula/value alignment after
sorting. All original fixtures and assertions are retained through semantic edits
and public snapshots, with document history and reload checks for every command.
No production changes were needed. Reviewed parity is 497/871; 374 declarations
remain open. All 3,172 runtime tests, runtime/parity builds, repository checks and
diff checks pass.

The main SpreadsheetEngine suite now has no unmapped declarations. The first
remaining batch-write performance case exposed repeated parsing of identical input.
Cell preparation now caches unformatted parses by input and interpretation within
one preparation, while formatted destinations parse independently and each cell
retains independently owned data. The exact 128-row percent fixture parses once;
additional tests cover text/auto separation, retained formatting and cache reset.
The literal-text evidence helper was re-reviewed against this change. Reviewed
parity is 498/871; 373 declarations remain open. All 3,174 runtime tests,
runtime/parity builds, repository checks and diff checks pass.

Batch input writes now expose an explicit user/canonical formula mode, matching the
original mixed-mode batch contract. Preparation validates the mode, passes it to
formula-language normalization and separates its cache entries. The original 64
alternating writes parse exactly twice and calculate correctly; additional tests
cover localized user decimals versus canonical decimals and atomic rejection of an
invalid mode. Literal-text helper evidence was re-reviewed. Reviewed parity is
499/871; 372 declarations remain open. All 3,176 runtime tests, runtime/parity
builds, repository checks and diff checks pass.

Two original batch-clear declarations now retain the 128-cell removal and single
publication guarantee, and exact empty-cell formatting preservation. A single
replacement calculation plan with zero formula parses supplies direct evidence for
the original bulk calculation invariant. Both clears add exact document undo/redo;
the large clear also checks JSON reload. No production changes were needed.
Reviewed parity is 501/871; 370 declarations remain open. All 3,178 runtime tests,
runtime/parity builds, repository checks and diff checks pass.

Staged-write review exposed an uninterrupted cell-input preparation loop. Input
preparation now yields every 128 writes and uses the cell store's incremental
finish, preserving the synchronous helper through the same generator. Scheduled
hosts can cancel before parsing later chunks; suspended candidates remain private.
Tests prove exactly 128 parses before cancellation with no later work/publication,
and retained input ownership, complete calculation, single publication, history and
reload after resuming. All 3,180 runtime tests, runtime/parity builds, repository and
diff checks pass. Typed prepared-batch parity remains open; this change does not
claim that separate contract. Reviewed parity remains 501/871 with 370 open.

Typed-range import/paste now has focused evidence for the original four-cell
text/number/boolean/formula fixture and the retained percent/time metadata fixture.
Decoded sources leave the workbook unchanged and retain independently owned inputs;
paste publishes complete values, preserves metadata and expands the exact grid. The
four-cell paste also retains exact history and reload. No production changes were
needed. All 3,182 runtime tests, runtime/parity builds, repository and diff checks
pass. Incremental typed-range decoding remains unverified, so these supplementary
tests do not yet close the staged prepared-batch declarations; parity stays 501/871.

Typed range import now exposes a detached incremental task. Shared document-record
and authored-cell generators perform real decoding during prepareNext; synchronous
imports drain the same validation. Input ownership is captured before suspension,
record-array limits are checked before capture, and failed tasks cannot expose a
partial source. The original two-chunk four-cell fixture and mutation/metadata
fixture now pass through preparation followed by atomic paste. Decoder-spy tests
prove per-chunk work, while malformed data, invalid work sizes, accessors and failed
finish behavior have focused coverage. The new public factory is explicitly
enumerated and facade evidence re-reviewed. Reviewed parity is 503/871; 368 remain
open. All 3,185 runtime tests, runtime/parity builds, repository and diff checks pass.

The remaining five batch-write declarations now cover early malformed-record and
range rejection through both import entry points, unchanged revision/publication,
formula-free paste without full calculation or parsing, stale hyperlink removal
with unrelated validation preserved, and staged input recalculating an outside
dependent. Typed range records replace the original compact encoding explicitly;
semantic paste retains the original outcomes. Both mutating metadata/dependency
cases add exact document history. The batch-write suite is fully mapped. No
production changes were needed. Reviewed parity is 508/871; 363 remain open. All
3,190 runtime tests, runtime/parity builds, repository and diff checks pass.

Two original Bubble definition declarations now retain unfiltered inferred role
ranges despite hidden data, plus headerless ordinal categories, fallback naming,
exact X/Y/size vectors and missing label. Hiding every point exposed a regression:
a valid inferred Bubble returned null. It now returns an empty visible dataset while
its durable source definition remains available. Every command checks exact document
history and reload of chart definitions/data. Reviewed parity is 510/871; 361 remain
open. All 3,192 runtime tests pass; after a test-only public-type assertion correction,
the focused cases, runtime/parity builds, repository and diff checks also pass.

The remaining three durable Bubble declarations now preserve both headerless
labelled orientations and null positions, incomplete explicit roles with literal
name precedence, and indexed source labels alongside cross-sheet explicit Y values.
The last case exposed explicit Y losing to indexed data; Bubble now honors its
explicit Y role while retaining indexed labels, following the Bubble-specific schema
rule. Existing categorical precedence remains covered. Every command adds exact
history and chart/document reload. Reviewed parity is 513/871; 358 remain open.
All 3,196 runtime tests, runtime/parity builds, repository and diff checks pass.

Two Bubble resolver invariants now retain all role values/cells through presentation
changes and exact cross-sheet series isolation through hiding/filtering. The original
out-of-range transparency input is supplied as its legacy-normalized value to the
strict replacement API. Both original fixtures and comparisons carry exact command
history and document/chart reload checks. No production changes were needed.
Reviewed parity is 515/871; 356 remain open. All 3,198 runtime tests, runtime/parity
builds, repository and diff checks pass.

Two more Bubble invariants now retain complete cross-sheet explicit roles when the
global source is fully hidden, and numeric category labels without inventing a
missing X role. Original source fixtures, vectors, labels and missing authored role
are preserved through public reads, with exact command history and chart/document
reload checks. No production changes were needed. Reviewed parity is 517/871; 354
remain open. All 3,200 runtime tests, runtime/parity builds, repository and diff
checks pass.

Two more Bubble resolver declarations now verify that resolution preserves authored
role references: source-less series missing X, Y or size retain their exact roles,
and mixed complete/incomplete series remain unchanged under visibility options.
The public API migration authors visibility options through chart updates; reads
leave snapshots and documents unchanged. Every command checks exact history and
JSON document/chart reloads. No production changes were needed. Reviewed parity
is 519/871; 352 remain open. All 3,204 runtime tests, runtime/parity builds,
repository and diff checks pass.

The five remaining Bubble alignment declarations now preserve transposed row/column
results, mismatched role lengths, later visible series, explicit presentation
identity and varying/fixed-axis visibility. Original fixtures and assertions are
retained through point read models, with exact command history and JSON reloads.
The identity fixture exposed explicit Y points being truncated to the shorter
indexed label source: Bubble explicit Y roles now bypass that label-source length
filter. The focused 13-test regression set and all 3,209 runtime tests pass, as do
runtime/parity builds, repository and diff checks. Reviewed parity is 524/871;
347 remain open. All bubble-chart-resolver.invariants declarations are mapped.

Cell insertion now has reviewed parity for all four paths preserving unrelated
conditional-format storage order, plus downward/rightward durable-edge overflow
and blank-edge success. The original out-of-priority storage fixture is loaded
from a detached document and checked exactly before insertion. The removed
canInsertCells query is represented in tests by executing the same command in a
detached reconstructed runtime, checking that the source stays untouched; direct
execution proves rejection/publication behavior. Every committed command checks
exact history and JSON reloads. No production changes were needed. All 3,215 runtime
tests, runtime/parity builds, repository and diff checks pass. Reviewed parity is
526/871; 345 remain open.

Metadata-only edge owners now retain reviewed insertion-overflow parity: border,
conditional formatting, literal-list validation, named range, and both editable
range directions. The conditional-format fixture exposed silent rule loss at the
fixed-grid edge. Command preparation now rejects insertion that would discard
conditional-format or validation coverage, while low-level range projection keeps
its clipping contract and exhaustive ownership oracle. Exact setup history, JSON
reloads, detached dry-run outcomes and direct rejection stability are checked.
All 3,221 runtime tests, runtime/parity builds, repository and diff checks pass.
Reviewed parity is 528/871; 343 remain open.

All 22 external-chart insertion-overflow variants now have reviewed parity across
11 original range/cell reference slots in both directions. The fixtures exposed
chart references being discarded at insertion overflow. Chart-reference preparation
now rejects loss of a range member or referenced cell, including area references;
deletion projection remains intact. Exact history, JSON reloads, detached dry-run
outcomes and direct rejection stability are checked. All 3,243 runtime tests,
runtime/parity builds, repository and diff checks pass. Reviewed parity is 529/871;
342 remain open.

The preceding worksheet-metadata insertion declaration remains open: its legacy
fixture permits insertion with only formatCells protection permission, whereas
the replacement structural policy requires insertRows. That behavior difference
must be resolved explicitly before claiming that declaration's parity.

External formula overflow now has reviewed parity for all 14 owner/direction
variants, and both unrelated pre-existing #REF! cases. Command preflight validates
actual rule instances and authored named-formula bases before insertion, fixing
lost relative references without changing low-level projection or hypothetical
caller semantics. Constant formula text avoids redundant instance scans. Table
calculated formulas use canonical command materialization before reconstruction;
the original mixed sum/custom total metadata survives exact loading. All setup
history, reload and atomic rejection assertions are retained. All 3,259 runtime
tests pass; the final focused 31-test set, runtime/parity builds, repository and
diff checks pass. Reviewed parity is 531/871; 340 remain open.

Four ordinary cell-shift declarations now retain exact legacy fixtures for downward
insertion/reference rewriting, left deletion/reference invalidation, right/up lane
isolation, and a contained table's right/left round trip. Original numeric values,
formula strings, untouched cells and table bounds are checked, with exact command
history and JSON reloads. No production changes were needed. All 3,263 runtime
tests, runtime/parity builds, repository and diff checks pass. Reviewed parity is
535/871; 336 remain open.

The legacy per-sheet grid-boundary declaration also remains open: it expects
whole-axis insertion to discard edge cells within a fixed grid. The replacement's
AxisSplice grows the axis and preserves those cells. This differs from local cell
shifts, which retain fixed-grid overflow rejection, and needs explicit resolution
before claiming that declaration's parity.

Combined cell-shift metadata parity now covers the original formatting, border,
validation, conditional-format, merge, table and named-range fixture through
host-saved JSON reload, plus chart/filter/formula-bearing rule reference updates.
Every original post-shift assertion is retained, with exact command history and
reload checks; the persisted document repeats all metadata assertions. No
production changes were needed. All 3,265 runtime tests, runtime/parity builds,
repository and diff checks pass. Reviewed parity is 537/871; 334 remain open.

The original partial-table lane rejection now has reviewed parity, including its
unchanged header value, exact snapshots, no publication, history and reloads. A
separate integration test confirms complete Pivot report contents and geometry
survive all four whole-axis edits, partial source shifts reject, and complete
source/report shifts move their ranges/anchors correctly. No production changes
remain. All 3,267 runtime tests, runtime/parity builds, repository and diff checks
pass. Reviewed parity is 538/871; 333 remain open.

The legacy Pivot structural declaration remains open because it rejects whole-axis
edits through the report, whereas existing replacement contracts preserve the
complete generated report and references through those edits. The new preservation
test is evidence for that replacement behavior, not a claim of legacy equivalence.

Cell-transfer ownership parity now covers the original rich-cell capture/deep
clone fixtures and exhaustive CellFormat comparison. Prepared formula content
replaces flat input in transfer records; cached values, source tags and spill
ownership stay excluded. Nested source mutations leave captured metadata unchanged,
and every original format-field deletion is detected. A separate compile-time
check covers every authored transfer field and the four transfer operations; it
does not claim the legacy unified all-operation policy declaration. No production
changes were needed. All 3,271 runtime tests, runtime/parity builds, repository and
diff checks pass. Reviewed parity is 541/871; 330 remain open.

Three more cell-transfer declarations now retain parsed-formula/materialized-value
writes, clearing all absent destination metadata, and atomic validation rejection.
The formula and numeric99/generated fixtures share prepared transfer records and
imported-range paste. The validation fixture uses an annotation/input batch so
cell-only transfer preserves destination rules; full range paste has broader rule
replacement semantics. Exact original values, notes, threads and rejection outcomes
are preserved, with command history and JSON reloads. No production changes were
needed. All 3,274 runtime tests, runtime/parity builds, repository and diff checks
pass. Reviewed parity is 544/871; 327 remain open.

Cell-transfer parity now covers combining copied metadata with recalculated values
without carrying source spill ownership, plus all original fill/sort/structural/
clear field projections. The tests compose the actual transfer, row permutation,
position, clear and candidate-read participants using the original rich fixture.
Calculated state is supplied separately, matching the legacy projection tests;
these tests do not bypass command-level spill ownership validation. No production
changes were needed. All 3,276 runtime tests, runtime/parity builds, repository and
diff checks pass. Reviewed parity is 546/871; 325 remain open. Only the unified
compile-time policy declaration remains open in cell-transfer.test.ts.


### Fill direction and merged destination parity

Added the original 30x12 fill fixtures for all four source edges and mixed formula
references. The down fill checks exactly two changed cells and both original
translated formulas. The merged A2:A3 destination refuses the A1:A3 fill without
changing the snapshot or publishing a notification; unmerging confirms that no
hidden cell was written. The structured rejection replaces the legacy unchanged
success result. Every successful operation verifies exact undo/redo and JSON
reload through the public runtime. No production change was needed.

All 3,278 runtime tests pass across 656 files; the final focused two tests, runtime
and parity TypeScript builds, repository checks, and diff checks pass. Reviewed
parity is 548/871; 323 remain open. Fill series and the remaining fill metadata
cases are still pending, as are the previously recorded policy differences and
all unfinished cutover/retirement gates.


### Fill series, metadata copying, and formula binding parity

Added the original numeric stop/validation, weekday, month-end, text-number, and
large-weekday-step fixtures. Successful fills preserve exact values and copied
validation coverage; unsafe steps leave the snapshot unchanged and publish
nothing. Border-only fills copy the source top edge, remove the stale destination
right edge, leave cell storage empty, and publish once. Formatting/validation
copies survive reload. Rejected fills retain conditional formats, destination
content, and the complete snapshot without notification.

Copied conditional-format formulas retain their authored basis and resolve the
original translated formula through structural bindings; this was verified from
the exported document before and after reload. One original declaration remains
open: the legacy boundary case expects three rule owners (source plus two copied
segments), whereas the replacement deliberately keeps source plus one copied
owner with per-cell bindings. The new unmapped regression verifies both boundary
#REF! instances and every reversible destination formula after reload. It does
not establish parity for the original owner-count/range-splitting assertions.
This joins the previously recorded policy questions and needs explicit resolution
before retirement can be declared complete.

No production change was needed. All 3,285 runtime tests pass across 658 files;
final focused tests, runtime/parity TypeScript builds, repository checks, and diff
checks pass. Reviewed parity is 554/871; 317 declarations remain open. The remaining
fill declaration is the boundary owner-policy case; insert-cells cut/move cases
are next. Cutover and retirement remain unfinished.


### Atomic cut-and-insert runtime command

The original insert-cut fixtures exposed a missing runtime command option:
`range.move` previously overwrote its destination even when an insertion placement
was supplied. It now accepts `targetPlacement` for explicit overwrite or
insert-cells down/right. A focused geometry feature rejects invalid placement,
out-of-grid insertion, and source overlap with the entire insertion lane. The
runtime dispatcher composes the existing private insertion and move plans,
retaining ordered validation transforms, structural effects, and one outer
publication/history boundary. Destination region conflicts use the existing
insertion guards. No intermediate insertion is published.

The original same/cross-sheet down/right fixtures now preserve exact moved and
surviving formulas and shifted lane content. Repeated-qualified partial-lane
ranges expand correctly. Moved hyperlinks and both formula-rule families apply
insertion before relocation. The original range-list fixture resolves its warning
against all populated final target cells, with semantic allowed values and the
actual moved rule identity replacing legacy presentation text and allocated id.
Invalid placement, source-lane overlap, and a target table split retain the
original document without notification.

Additional tests verify one complete publication, ordered structural effects,
exact history, and rollback after final validation rejects moved input, an earlier
write shifted by the insertion, or a later batch member. All 3,297 runtime tests
pass across 660 files; runtime/parity and session builds, repository checks, and
diff checks pass. Reviewed parity is 559/871; 312 declarations remain open. The two
remaining legacy insert-cut persistence-failure declarations still need review;
this runtime change does not establish equivalence for those host persistence
semantics or complete the session/app insert-cut integration and cutover gates.


### Cut insertion through session and browser context menus

The replacement session now exposes `session.insertCutCells` and a semantic read
model for down/right insertion. The cut capture includes its revision; stale cuts,
copy captures, invalid directions, and editing are refused. Context-menu options
are disabled for stale sources, out-of-grid target footprints, protected insertion
axes, and source overlap with the insertion lane. Runtime guards remain authoritative
for metadata and region conflicts. The queued submission captures the cut source
and destination, completes selection/history through the existing paste pipeline,
and only consumes the same clipboard capture after success.

English and French context-menu entries dispatch these commands mechanically.
Session tests cover both directions, cross-sheet references and selection restoration,
one undo entry, clipboard cleanup, overlap rejection, stale/malformed/editing
requests, and newer navigation/clipboard state surviving queued completion. The
full session suite passed 1,555 tests before the final cross-sheet regression;
all six final insert-cut tests pass. The app grid's 32 DOM tests pass, as do the
session build, replacement production app build, repository checks, and diff checks.

The Bun.WebView check passes down/right menu insertion, disabled overlap,
reference rewriting, focus, undo/redo, autosave and reload. The menu and result
screenshots were inspected (`apps/msheet/.tmp/workbook-insert-cut-menu.png` and
`apps/msheet/.tmp/workbook-insert-cut-result.png`). The first sandboxed browser run
could not bind localhost; the authorized local browser run passed. This completes
the newly added cut-insertion session/app path. Copied-cell insertion, outstanding
legacy persistence-policy cases, broad parity, and final cutover gates remain open.
The workbook assertion ledger remains 559/871 reviewed, with 312 open.


### Cut-insert persistence migration and recovery evidence

The two legacy synchronous save-failure declarations are now explicitly mapped as
architectural migrations, resolving the questions recorded above. The Decisions
section requires persistence to consume immutable committed versions and prohibits
save errors from retroactively rejecting workbook commands. Accordingly, the
replacement tests preserve the original cut/insert fixtures while checking the
new required save-error contract; they do not claim automatic rollback still occurs.

For the original 8x8 source/lane and second right-insertion sequence, the first
command publishes and saves exactly once. Injected storage and serialization
failures retain the second complete commit and its history, leave the last saved
record untouched, and report an error. Retry saves the same snapshot without
changing workbook, selection, or history. Explicit undo restores the original
before-command document, which also survives save/reload.

The original 20x12 Pivot source fixture now verifies the shifted E6:F8 source,
unchanged generated East/West and 10/20 report cells, and retained committed moved
values after save failure. Undo while saving remains broken restores the exact
original document and report; retry saves that current undone version rather than
the failed candidate. Native reload and later redo/save/reload verify both versions.

All 31 browser-persistence tests passed before the final extra Pivot value checks;
the final three migration tests pass. The replacement production app build, final
app TypeScript check, repository checks, and diff checks pass. The Bun.WebView
insert-cut test now injects one storage failure, confirms the moved formulas and
lane remain visible, uses Retry save, and checks undo/redo and reload. The save-error
screenshot (`apps/msheet/.tmp/workbook-insert-cut-save-error.png`) was inspected.
No production change was needed. Reviewed parity is 561/871; 310 declarations
remain open, with outline grouping next. Other recorded policy differences and
cutover/retirement gates remain unfinished.


### Outline grouping parity and text-paste annotation replacement

All five original outline fixtures now run through the replacement session/runtime:
strict nesting and overlap rejection, collapsed visibility, an unchanged hide of
an already collapsed row, retained independent manual hiding, structural range
transforms, copied metadata, outline depth levels, detached reload, and SUBTOTAL
recalculation. Session owns semantic hide and level commands. Copied groups retain
all metadata with new globally unique identities, an explicit identity migration.
Each successful command verifies exact undo/redo and JSON/session loading.

The next prepared-paste fixture exposed a real replacement-path mismatch: plain
text/formula paste retained old hyperlinks, notes, and comments. Session text-paste
preparation now reads existing sparse destination annotations and appends their
removal to the same transaction as table-aware input edits. Only fields present
in the TSV are cleared; unwritten trailing cells remain unchanged. Plain cells
produce no annotation command, preserving editable-cell protection permissions.
The original literal/formula fixtures with and without unrelated H8 validation
now match, and each path clears all three original annotation types. Additional
tests cover ragged TSV, undo, whole-paste validation rejection and protected plain
editable cells.

All 1,565 session tests pass across 202 files, including 17 focused cases. The 37
focused app grid/text-paste DOM tests, session build, app TypeScript check,
repository checks and diff checks pass. Reviewed parity is 567/871; 304 remain
open. Outline grouping and the prepared-paste consistency declaration are reviewed;
print settings are next. Previously recorded policy questions and the broader
cutover/retirement gates remain unfinished.


Print-settings baseline review now covers all seven legacy declarations. Five
normalization fixtures run unchanged in core, which already owns the legacy
normalizer. Session tests preserve exact per-sheet settings, default fallback,
structural area/title/page-break changes, undo/redo, and detached document reload.
The runtime retains an empty area array after deleting all its columns; a populated
print read model verifies that it has the same used-region fallback and cells as
an omitted area. Fixed native v0/v1 fixtures also preserve the original settings
and missing defaults, then round-trip through v2 without invoking the old engine.
Reviewed parity is 574/871; 297 remain open.


Protection baseline review covers all three legacy declarations. Exact shared-core
normalization, cell flags, worksheet permissions, editable ranges, JSON reload and
history are exercised. Structural protection records an explicit policy migration:
the legacy engine bypassed disabled axis permissions, while replacement commands
reject without publication. With explicitly granted axis permissions and editable
deletion bands, the original insertion/deletion range transformations pass. Removing
the last editable range retains an empty collection without unprotecting the sheet;
loaded policy still denies locked-cell writes. Reviewed parity is 577/871; 294
remain open.


The first four delete-cell planning baseline cases now have reviewed replacement
evidence. Original table/reference/rule fixtures exercise retained public data,
foreign/forged/stale preparations, exact candidate ownership across publication,
and history/reload. Tests prepare actual workbook commands and use the same sole
VersionStore publication authority as the coordinator. Opaque frozen handles
replace externally paired structural descriptors and plans; every original
structural-field forgery is rejected, while a fresh deletion preserves intervening
H1 content. Public rule mutation fails and subsequent rule commands leave retained
prepared state unchanged. Reviewed parity is 581/871; 290 remain open.


Delete-cell persistence coverage retains the original single-column table and
external structured-reference fixture. Storage and serialization outages preserve
the committed deletion, exact retained snapshots, and one history entry. Retry
saves without replaying the command. Undo during another outage supersedes the
saved deletion, and reopen/redo reproduce the exact documents. This explicitly
migrates the old automatic rollback to the required host-consumer save contract.
A separate runtime test verifies that detached preflight has no publication
authority and submission prepares, seals, and publishes one fresh exact candidate.
Reviewed parity is 583/871; 288 remain open.


Two table-identity deletion fixtures now distinguish rejected malformed state from
valid deletion semantics. Divergent table/catalog IDs and duplicate column IDs
fail loading and authored import, and frozen public reads cannot introduce them.
The original valid table fixtures retain their formulas: a surviving table's
partial rectangular reference rejects deletion atomically, while a formula owned
by the removed column does not block removal and the survivor keeps its identity.
Exact history and JSON reload are checked. These mappings explicitly migrate old
unsafe-kernel corruption to validated-state boundaries. Reviewed parity is 585/871;
286 remain open.


Structured table-reference invalidation now indexes formula cells by immutable
cell-store root. Cold construction is budgeted and incomplete indexes are never
cached. Warm invalidation visits only indexed cells without enumerating their
stores; changing a sheet root builds its new index while retained versions keep
their own entries. Original 200-unrelated-formula coverage verifies one then two
rewritten owners, exact public deletion results, history and reload. Quoted bracket
text is excluded, and implicit references remain indexed. This optimization is
limited to structured-reference invalidation; coordinate rewriting still has its
own traversal. Reviewed parity is 586/871; 285 remain open.

The next availability cases exposed a separate remaining consumer gap:
getWorkbookCellShiftReadModel currently checks only editing and axis permissions.
It does not expose semantic preflight results or cache them per published version.
The legacy repeated-availability and fail-closed cases remain unmapped until that
behavior is implemented and verified without introducing unbounded UI work.


The runtime now exposes checkCellShift as a read-only semantic availability query.
It owns query inputs, defers preparation until after the call, and follows the
existing host scheduler/Pivot executor when present. Repeated queries share one
promise per current version. Publications invalidate cached answers and cancel
suspended work; disposal and bounded-cache eviction also cancel pending checks.
Only availability/revision/diagnostics escape, never a candidate or publication
handle. Transient exceptions return unavailable and are not cached. Tests cover
the original 500-row/400-formula repeated-check fixture and allocation failure,
plus input ownership, protection, stale cancellation, bounded pending work and
reentrant disposal.

Session/UI integration now requests availability explicitly when the Cells menu
opens. Read-model construction does no preparation. Commands remain disabled
while checking; semantic rejection reasons and a retry for planning failure are
shown in the menu. Repeated session requests share their promise, and workbook
publication, navigation, editing and disposal invalidate pending answers. Checks
do not change workbook history. The availability read model is a public session
API, with English and French presentation owned by the app.

Validation includes all 1,572 session tests, 19 structural-control DOM tests,
the Bun.WebView cell-shift flow (all four directions, history, focus and native
save/reopen), session and runtime-app builds, app type checking and repository
boundary/evidence checks. The open menu was visually inspected. The two original
availability cases are now reviewed: the 500-row repeated-check fixture and the
8x8 B2 allocation-failure fixture preserve their inputs and observable guarantees.
Private cache inspection migrates to shared promises and preparation call counts;
failure is followed by a successful retry to prove it was not cached. Reviewed
parity is 588/871; 283 cases remain open. Deferring
a call to a microtask does not make synchronous structural preparation
interruptible; the separate preparation responsiveness gate remains open.

The original exact structured-reference patch application fixture now verifies
the immutable installation boundary. Its T[Removed] owner becomes #REF! in the
prepared candidate; sealing and publication enumerate neither the original nor
prepared sheet/table/name collections. The installed state is the exact candidate,
and retained originals plus undo/redo preserve exact roots. This explicitly
migrates mutable patch application to version installation; preparation still
discovers and rewrites owners. Reviewed parity is 589/871; 282 cases remain open.

The former rollback/index case now covers the same table-removal fixture across
host save failure and explicit undo. Save failure retains the committed deletion;
undo restores the exact original state, whose immutable cell-root index remains
valid and produces the same reference patches without scanning cells again.
A subsequent added reference creates a new two-owner index while retained roots
keep their original one/zero entries. Host retry, native reopen and redo are
verified separately on the identical fixture. This migrates mutable cache rebuild
to immutable-root reuse. Reviewed parity is 590/871; 281 cases remain open.

Custom and numeric validation-anchor deletion parity now uses the original two
stacked tables. Deleting C2:C3 left reduces C3:D3 coverage to C3 and translates
the invalidated formulas to #REF!+B1 and, for the second numeric operand, #REF!+C1.
Exact conditions, anchors, rule identity, one publication and one host save are
verified, together with native reopen, undo/redo and retained snapshots.
Reviewed parity is 591/871; 280 cases remain open.

The original single-cell upward/leftward deletion fixtures now explicitly verify
one session notification, revision increment, history entry and host save. Both
move the survivor into B2, clear its old cell, reopen natively and retain exact
undo/redo documents. Reviewed parity is 592/871; 279 cases remain open.

Complete table removal now has the original all-formula-owner regression for
both shift directions: ordinary and #All cell references, a defined formula name,
conditional formatting, custom and numeric validation, a calculated column and
its custom total all invalidate exactly. Validated detached loading preserves the
original sum/customFormula total metadata instead of changing the fixture.
Publication count, undo/redo, reload and retained documents also pass.
Reviewed parity is 593/871; 278 cases remain open.

The next shared-rule fixture exposes a behavior difference, so it remains
unmapped. Legacy code rejects deletion when one shared implicit formula would
resolve differently in two surviving tables. The replacement currently accepts
the edit with per-range historical bindings: the first table resolves #REF!>0,
while the second retains [@Removed]>0. A new CF/custom-validation regression
checks every covered cell's resolved formula, ranges and table columns, exact
history/reload, and subsequent consumer behavior. The second table still toggles
bold formatting and rejects false validation results. The broken context follows
the established custom-formula-error policy, which disables that validation rule.
These checks establish correct distinct contexts, but do not establish parity
with the old rejection outcome. The acceptance/rejection obligation remains open.

The all-invalid shared-rule case uncovered a separate binding bug: after the
rule displayed #REF!>0, renaming U's Other column to Removed could revive its
hidden program. Table-removal preparation now records already-missing columns
in other table contexts only for affected shared implicit slots. Valid contexts
and unrelated slots stay dynamic; wholly deleted owner contexts do not trigger
this invalidation. Existing historical table transforms retain the result through
reload and later edits, without a new persistence representation.

CF and custom-validation regressions cover the original fixture, exact history
and reload, and non-revival after a later header rename. Additional tests cover
unrelated/deleted contexts, prior defined-name rename replay and bounded resource
failures. Formula registries now flow through both local and whole-axis table
preparation for that replay. Reviewed parity is 594/871; 277 cases remain open.

Rule identity deletion parity now covers the original delimiter-colliding pairs
(sheet a:b/rule c and sheet a/rule b:c) through native loading, deletion and
history. The constant formula remains unchanged and only the affected owner
becomes #REF!>0. Duplicate rule IDs and divergent sheet IDs reject loading/import
separately and together; valid CF/custom-validation fixtures retain both original
formula orderings. All six cases verify one publication and save, native reopen,
exact undo/redo and retained snapshots. This explicitly migrates malformed live
kernel state to validated-state rejection. Reviewed parity is 596/871; 275 remain open.

Three conditional-format ordinal cases now verify priority ordering through the
session read model, including stable ties and a reordered non-target sheet.
Original cell coordinates, formulas and styles are retained; only the affected
formula becomes #REF!>0. Actual formatting, history and reload verify owner
identity. Stored priorities and array order remain authored data rather than
being renumbered; the semantic read model supplies the original display order.
Duplicate/blank IDs and negative priorities reject loading/import individually
and together instead of being silently normalized. These are explicit API/data
migrations. Reviewed parity is 599/871; 272 cases remain open.

Sheet-owner identity deletion cases now reject the original duplicate/divergent
IDs at load/import boundaries and preserve valid owner semantics. An unrelated
=1 cell remains intact while its counterpart referencing the removed column
becomes #REF!. Both original doomed SUM formulas at B2 permit deletion because
their owners disappear; preflight does not reject their partial references.
One publication, exact history/reload and retained documents are verified.
Reviewed parity is 601/871; 270 cases remain open.

Table/column formula-owner identity cases now cover the original delimiter pairs
a:b/c and a/b:c, duplicate table IDs, and duplicate column IDs. Valid owners keep
their positions and identities; calculated formulas, sum/custom-formula totals
and follower cells update only for the affected owner. Malformed identities and
missing calculated followers reject import/loading as appropriate. Valid fixtures
initialize followers through commands before detached metadata import, preserving
the original formula/total definitions without accepting inconsistent cell state.
One publication/save, native reopen, exact history and retained documents pass.
Reviewed parity is 604/871; 267 cases remain open.

The six-slot CF/DV deletion fixture now matches the original spanning rule,
including outside-table cells. A regression exposed hidden implicit references
that could revive when a table was later created in the gap. Historical binding
transforms now retain those invalidations as bounded rectangles; decoding and
sheet copying preserve them. Tests cover malformed input, owned data, explicit
references, old bindings without the optional field, and a trillion-cell region
under a small calculation budget. Native save/reopen prevents revival while an
explicitly replaced rule evaluates normally. Exact history and snapshots pass.
The full runtime suite passed 3,330 tests; native format passed 81 tests, and the
runtime app build passed. Reviewed parity is 605/871; 266 cases remain open.

Two original doomed-table-context cases now verify shared CF and DV rules across
A3:D3 and F3:H3. Deleting T at B2:D3 leaves A3 and shifted U at C3:E3;
the implicit formula stays dynamic in U. Positive/negative consumer checks run
both before and after reload, with exact history, snapshots and one publication.
Reviewed parity is 607/871; 264 cases remain open.
A separate direct probe confirmed that valid partial CF/DV owners reject in the
legacy engine for both deletion axes but commit in the runtime. The divergent-ID
partial-owner case therefore remains open: rejecting malformed IDs alone would
not establish its original deletion-policy behavior.

Five more deletion declarations (eight executed cases) now cover fully deleted
CF/DV table contexts, single-table invalidation, repeated implicit/explicit
references invalidated across two tables, and doomed partial formula/hyperlink
and CF/list/custom-validation owners on both axes. Exact original formulas and
geometry are asserted, including resolved surviving bindings. Both validation
owners are present before removal. Publication, history, reload and retained
snapshots pass. Reviewed parity is 612/871; 259 cases remain open.

The original contained-deletion fixture now verifies cells, fixed formulas,
hyperlinks, names, CF/DV coverage, print areas and chart source shrinking together.
The surviving CF owner retains relative-reference semantics distinct from the
stationary formula cell. Three chart declarations cover doomed anchors on both
axes, cross-sheet chart detachment after whole-table deletion on both axes, and
explicit column selection reconciliation with actual A/Value/10 chart data.
The last case exposed retained empty table selections: shared column retirement
now removes the source when no selected column remains. Structural/cell deletion
and table resize tests agree; explicit empty authored selections remain supported.
Reload and later table regrowth do not revive a detached chart. Exact history,
retained snapshots and publication checks pass. Full runtime: 3,347 tests passed;
runtime and app builds and repository checks passed. Parity is 616/871; 255 open.

Calculated deletion cases now preserve original fixed cell/table versus dynamic
named/outside implicit references, including calculated followers and hidden
sum/custom totals. Doomed whole-table and single-column formula owners permit
deletion on the original axes. Valid command-authored followers precede detached
metadata loading; inconsistent authored cells are not admitted for parity.
Merge collapse matches both original axes. Protection regressions exposed two
errors: only the selected band was checked, and whole-axis delete permission was
required for local cell deletion. Local deletion now checks original editable
coverage from the deletion start to the sheet edge, including blank cells, without
an axis permission requirement. Structural whole-row/column operations preserve
their permission requirements. Shared bounded coverage checks combine open ranges
and unlocked cells; password ranges do not grant access. Both axes cover fully
locked, partially open, and completely open lanes. Existing billion-cell budget
and structural protection tests pass. Full runtime: 3,359 tests; session: 1,575;
builds and repository checks passed. Parity is 622/871; 249 cases remain open.

Hostile deletion coverage now runs all nine original malformed inputs and three
inherited worksheet identities through the persisted session. It exposed throws
before runtime validation and acceptance of unknown command fields. Session
execution now owns the data graph before reading its discriminator and returns a
structured invalidCommand rejection for malformed graphs without invoking getters.
The deletion planner rejects unknown command, range and coordinate fields with
invalidCellShift; missing inherited worksheet names remain missing. The public
host verifies identical snapshots/history/documents, no publication/save/error
callback, and unchanged native bytes. Additional layer tests cover immediate
session-command getters, cycles, post-rejection recovery, every nested field,
array-shaped ranges and rollback of a malformed batch. Runtime: 3,360 tests;
session: 1,576; focused native-host cases, builds and repository checks pass.
Parity is 624/871; 247 cases remain open.

The original deletion save-failure fixture now preserves full-preset RAND and the
cross-sheet Region/Sales Pivot while deleting Sheet2 A1:J1. Storage and
serialization failures leave the previous native bytes intact and report the
outage. The committed report at A2, its data and captured RAND result remain in
memory with one history entry/publication. Retry saves exactly that version with
no new entropy or replay. Undo during another outage restores the original report
at A3 and exact volatile result; retry/redo/native reopen all preserve their
respective versions. This is an explicit migration from synchronous kernel save
rollback to the existing host-owned persistence contract. Both strengthened cases
and app type checks pass. Parity is 625/871; 246 cases remain open.

The sixteen original partial-deletion owner fixtures now distinguish exact rule
coverage from rectangular references. Cell formulas and names already rejected;
validation list sources, hyperlinks, print rectangles and chart references were
silently retaining bounding rectangles and now also reject partial deletion.
The shared guard checks both axes, reversed endpoints, unaffected/contained/full
removal and insertion compatibility. Validation source checks run only after
confirming surviving owner coverage, preserving doomed-rule deletion behavior.
CF and validation coverage intentionally improve on legacy rejection: they retain
exact split membership. An independent five-cell projection oracle plus native
reopen and 3x3 formatting/validation consumer checks prove no unwanted bounding
coverage. Accepted cases preserve history, one publication/save and retained
snapshots; rejected cases preserve document, history and native bytes with no
publication or save. Parity is 626/871; 245 cases remain open.
The focused host/doomed-owner checks passed 25 cases, and the complete runtime
suite passed 3,362 tests. Runtime/app builds and repository checks passed.

The remaining Delete Cells cases are now reviewed. Surviving calculated owners
reject partial references on both axes, including literal overrides that isolate
the calculated metadata from follower cells, before and after loading. Divergent
sheet IDs reject load/import; valid constant CF/DV rules preserve exact five-cell
split coverage, checked over all 36 cells before/after native reopen.
Four mixed-table fixtures explicitly migrate legacy conflict rejection to exact
per-cell bindings. U stays live under positive/negative consumer checks, while
T's invalidated references cannot revive after header recreation; spanning rules
also retain invalidity when a new table fills the former gap. Single logical rule
identity, coverage, native persistence, publication and exact history are covered.
Twelve focused cases, runtime/app type checks and repository checks pass. No
production change was needed in this batch. All range-delete-cells declarations
have reviewed evidence; overall parity is 632/871, with 239 cases still open.

Three read-only boundary declarations now have reviewed runtime evidence. The
frozen public facade hides implementation authority and rejects shadow fields;
property descriptors expose immutable owned values, while document clones remain
detached. The original loaded-table/formula fixture proves that caller mutations
after deletion availability is cached cannot change the runtime: deletion still
invalidates the correct reference and undo restores the exact document.
The three focused tests, runtime build and repository checks pass. Reviewed
coverage is 635/871, with 236 declarations still open. Repeated sheet/cell view
identity and shared Pivot cache guarantees remain under review; these mappings
do not claim their equivalence.

Repeated snapshot reads exposed a remaining identity regression: sheet and cell
queries rebuilt owned views on every call. Sheet details are now cached within
their captured snapshot; cell views use weak references, preserving identity
while consumers retain them without permanently retaining a large scan. Collected
entries release their keys, and stale finalizers cannot remove replacement views.
Regressions cover 1,000 repeated/interleaved reads, nested formatting/source
identity, spill children, edits, undo, retained versions and rejected mutations.
Frozen plain records deliberately allow harmless idempotent prototype/freeze
operations that legacy proxy traps rejected. These two reviewed API migrations
bring coverage to 637/871, with 234 declarations still open.
The full runtime and session suites pass with two workers (3,371 and 1,576
tests). Initial concurrent default-worker runs timed out in structural preparation
and a large fill; both pass in the complete bounded reruns. Runtime type checks
and repository checks pass, and a forced-GC experiment confirms unretained cache
values are collected while retained and replacement views survive.

Extension ownership review reproduced two behavior gaps. Equivalent formula-pack
installations now compare captured metadata and implementation identities against
the queued base, preserving snapshot identity and avoiding recalculation or a
history entry. Changed reused inputs still publish atomically; duplicate function
IDs fail before publication. Capturing precedes registry construction, so caller
metadata changes cannot alter an existing environment.

Malformed scalar and array results now produce #VALUE! cells without partial spill
output. Invalid stored documents and calculation resource limits still reject.
Fault-injection tests use an actual host result-access exception to retain their
atomic cell/batch/settings/sheet-identity rollback coverage, separately from the
malformed-result behavior. New fixtures also retain caller-owned scalar/spill
values, locale aliases, exact environment history and queued no-op checks.
Three reviewed declarations bring coverage to 640/871, with 231 still open.
The complete runtime suite passes 3,379 tests and the complete session suite
passes 1,576 tests with two workers. Runtime type checks and repository checks
also pass.

Defined-name reads exposed the same malformed-result gap outside cell projection.
Unknown/nonfinite scalars and malformed scalar-array members threw; malformed
rows appeared blank and zero-width arrays appeared as collections. Undefined
results also incorrectly used the missing-name sentinel. Shared scalar result
conversion and explicit array-shape checks now return immutable #VALUE! results
for existing definitions, without publication or snapshot changes. Unknown names
still return null, and unexpected host failures and resource limits still surface.
The Name Manager regression checks error labels, repair, and undo. This fixes a
consumer-path defect without changing the parity tally of 640/871.
Known-name resolution also converts undefined host results before the evaluator
can mistake them for an unknown name, keeping cell and name-reader errors equal.
All 3,386 runtime tests and 1,577 session tests pass with two workers. Runtime
and session builds and repository checks pass.

Two more read-only ownership declarations now have reviewed evidence. The blank
8x8 inherited-phantom fixture loads only own cell entries, exposes no phantom A1,
and never invokes an inherited index getter. A hole inside the array length is
rejected rather than filled from the prototype. Export reconstructs a normal
array instead of retaining the caller's prototype.
The old arbitrary-object proxy helper is an explicit architectural migration:
symbolic fields, accessor-backed dimensions and function-valued dimensions reject
at both native loading and authored import without invoking caller code. Four
focused cases, runtime type checks and repository checks pass; no production
change was needed. Reviewed parity is 642/871, with 229 declarations still open.

Shared Pivot-source ownership now has public-runtime evidence using the original
Region/North fixture. Captures retain source/field/record identity across document
reads, reject host and caller mutation, stay unchanged through manual source edits,
and change only on refresh while old snapshots and exact history remain valid.
This verifies shared captures, not constant-time whole-document export.
The public factory/facade and snapshot inventories replace the old getter ownership
catalog; the original A3=42 named range and A1:B1 merge prove deep read-only values
and retained-version isolation. Fifteen focused checks, runtime type checks and
repository checks pass with no production change. Parity is 644/871, with 227
declarations open; numeric-adapter ownership remains the last unreviewed case in
the legacy read-only-view suite.

Numeric-adapter review confirmed a missing host capability: the legacy engine
captures a caller-supplied backend, while replacement paths currently use the
fixed number backend. The existing ownership implementation has been extracted
unchanged into core's numeric API; the legacy module now re-exports it. Dedicated
core tests cover distinct frozen adapters, method replacement, retained parse
results, detached arithmetic arguments/results and invalid backend output.

This is preparation for runtime integration, not closure of the numeric case.
Construction and loading must capture the host adapter outside document data;
formula-environment installation and history must preserve it. Parsing, formula
evaluation, filling, validation and Pivot consumers must consistently receive the
captured backend before the legacy ownership declaration can be reviewed.
All 112 core tests and 1,120 legacy workbook tests pass. Core, workbook and
replacement-runtime builds and repository checks pass. Parity remains 644/871.

The replacement now accepts a trusted `numericBackend` on construction, native
loading and authored import. Each runtime captures a distinct immutable adapter
using the shared core ownership wrapper. Numeric capabilities remain outside
`WorkbookDocument`; formula environments privately retain the adapter through
pack installation, reusable pack captures, no-op detection and exact history.
The scoped backend reaches formula evaluation, temporal input parsing, explicit
and automatic fills, validation and conditional-format formulas, Pivot
validation/execution/reconstruction, semantic queries, chart projection and
slicer member identities. Locale numeric-literal grammar remains the shared
parser's responsibility, matching the existing engine.

Nine focused runtime cases cover method replacement, frozen/default adapter
identity, detached parser results and nulls, shared pack tokens across runtimes,
exact restoration, custom formula load/import, numeric and temporal fills,
validation/conditional reads, inline and host Pivot arithmetic, and custom
slicer keys through selection/native load/import. The original numeric ownership
declaration is now mapped with the getter-to-formula-host API migration explicit.
The ledger covers 645/871 declarations, with 226 still open; this does not close
the broader schema, consumer cutover or legacy-retirement gates.

The full runtime run passes 3,400 tests (before the final additional slicer case),
and the session run passes all 1,577 tests. The final focused run passes all nine
numeric cases. Runtime and session builds pass. Changed chart-read and cell-input
helper fingerprints were re-reviewed: ordinary chart projection and explicit
literal-text semantics remain unchanged. Repository boundary and parity checks
pass after that review.

Two more legacy cell-shift declarations are now reviewed, raising the ledger to
647/871 with 224 open. They exposed command-policy mismatches rather than missing
reference transforms. Whole-axis insertion inside retained Pivot output, and
whole-axis deletion intersecting it, now reject before candidate calculation.
Complete reports still move, and a batch containing an earlier ordinary write
rolls back with the specific Pivot-output rejection. The original Region/Sales
fixture verifies every row/column denial, the complete source shift, the report
anchor shift, stable snapshots, exact history and native reload.

Local cell insertion again follows the legacy policy independently of whole-axis
protection permissions. The original hidden-sheet metadata fixture preserves its
5x5 grid, sheet order, gridlines, tab color, dimensions, print settings and
password verifier. Both axes also preserve populated locked cells during local
insertion while direct editing, local deletion without editable coverage and
unauthorized whole-axis insertion still reject. This exposed a formerly masked
editable-range overflow gap: insertion now rejects print/editable coverage that
would leave the fixed grid instead of dropping that durable metadata.

Earlier Pivot lifecycle fixtures had assumed that editing inside generated output
was allowed. Their reference assertions now use valid whole-report movement or
insertion between the report and ordinary cells. Exact split chart membership,
hyperlinks, union names, formula values, validation and table templates remain
covered. The adjacent authored-cell collision fixture now rejects at the earlier
Pivot-output guard. The protected availability fixture queries deletion; cache
identity and failure-isolation assertions are unchanged.

Validation: the final full runtime run passes all 3,404 tests in 694 files.
The session full run passes 1,577 tests. The focused shift set passes 58 tests;
subsequent batch assertions are included in the final full runtime run. Runtime
and session builds and repository checks pass. The remaining per-sheet grid
boundary declaration is explicitly unresolved: whole-axis edits currently resize
rather than retain the legacy fixed-grid extent and trim its edges. Consumer
cutover, performance and legacy retirement remain open.

The per-sheet visible-grid declaration is now reviewed. Whole-axis insertion
and deletion preserve the worksheet's extent; insertion discards overflowing
cells and references, deletion leaves blank slots, and both reject an index at
the axis end. Explicit grid growth remains separate. The original 2x2 sheets
remain bounded even after another sheet grows to 5x5, with availability checks,
publication isolation, exact undo/redo and detached reload verified. This raises
the assertion ledger to 648/871 declarations, with 223 still open.

Oversized edits exposed additional owner issues. Named formulas now fill vacant
boundaries from resolved caller history. When no caller survives, an explicit,
validated retained-donor transform rewrites the leading historical formula's
references before copying it into the blank axis. Earlier edits and renames
remain ordered; deleted references remain broken. The decoder rejects forged
retained-donor coverage and displacement. Public row and column replacement
preserve historical values through reload and subsequent rename; a new sheet's
caller still starts from the current name definition.

Ordinary formula-rule coverage follows surviving range members when an entire
suffix is discarded. Local cell shifts retain their distinct inserted-cell
inheritance. Table and Pivot source projections no longer reserve nonexistent
columns or fields beyond surviving coverage. Targeted table expansion rejects
when its requested bounds would exceed the sheet. Public tests verify removed
table-column references and unused Pivot field removal, while retained reports
and exact history survive. Retained Pivot threshold coordinates remain separate
from bounded cell references after a report moves to a smaller sheet.

Session selection commands now use fixed dimensions as well. Insertion after
the final row or column is unavailable, entire-axis deletion keeps blank slots,
and completion remains inside the sheet. Queued operations can still target
those slots; a genuinely removed sheet remains a stale target. Picker restoration
preserves saved coordinates after axis deletion.

The final runtime run passes 3,414 tests in 695 files. An additional named-reference
tombstone test was then included in the passing 15-case focused run. The final
session run passes all 1,577 tests in 207 files. Runtime and session builds and
repository checks pass. Earlier fixtures that assumed automatic axis resizing
were reviewed and corrected; they retain their formula, owner, history and
reload assertions. Consumer cutover, remaining baseline families, responsiveness
and legacy retirement are still open.

The authored cell-transfer type contract now checks every field's operation keys,
not only the content field. It proves that copy, move and fillCopy transfer the
same field set from the same sources, and that fillSeries intentionally retains
destination annotations. The returned record excludes cached CellData fields.
The legacy compile-time declaration is mapped as an explicit migration from its
twelve-operation CellData policy to the authored-transfer contract; whole-version
ownership, structural relocation, clear operations and calculation materialization
remain separate responsibilities. The ledger now covers 649/871 declarations,
with 222 open.

The remaining fill boundary declaration is still open. Its original fixture
creates three conditional-format owners, while the replacement retains the
source owner plus one copied owner with per-cell historical programs. The formula
instances match, but that alone does not establish rule-owner parity. Any fix
must preserve the single statistical population used by other fill/copy rules.

Validation for this type-only change: all seven focused cell-transfer cases pass;
the runtime build checks the new type assertions, and repository checks pass.
No runtime behavior changed in this batch.

The fill boundary gap is now fixed. Formula-only conditional formats split into
separate copied owners when their formulas cannot translate reversibly between
covered cells. The original upward-fill fixture now has three owners, including
the broken A1:A2 rule and the valid A3:A5 rule. Tests verify evaluated formatting,
independent rule editing, undo/redo, and JSON/runtime reload. Statistical rules
retain one copied population, including color scales whose formula thresholds
cross a broken-reference boundary.

Simple formula programs partition at reference validity boundaries without
enumerating cells; a billion-by-billion rectangle passes a small resource budget.
More complex retained histories currently use exact, budgeted cell replay. Large
fills with those histories can therefore reject on resource limits; making that
path compact remains part of the responsiveness work. Reference translation also
now invalidates coordinates beyond the safe integer domain instead of silently
rounding row or column numbers.

Validation: 3,420 runtime tests, 1,577 session tests, and 139 formula-language tests
pass. The subsequently added statistical-fill test also passes in its five-case
file. Runtime and formula-language builds and repository checks pass. The reviewed
parity ledger now covers 650/871 declarations, with 221 open. Consumer cutover,
remaining baseline families, responsiveness, and legacy retirement remain open.

Atomic range-move review found and fixed a Pivot result-revision mismatch. Moving
an unchanged range source now retains the report result revision while updating
its captured sheet, rows and columns. Source geometry, captured field metadata,
records and complete computed output are compared with resource accounting;
matching totals alone are insufficient. Explicit refresh still advances the
revision, as do changed records even when their aggregate totals are unchanged.
This preservation currently applies to range sources.

The new public move tests retain the original self-reference rewrite, all four
invalid-coordinate cases, subscriber failure isolation, and the unchanged Pivot
source move fixture. They add exact history and JSON/runtime reload. Rich authored
annotation transfer is also exercised, but its legacy declaration is not yet
mapped because the old setup includes derived data-bar presentation. Persistence
rollback and caller-supplied bundle validation declarations remain open: those
boundaries changed and need explicit migration evidence.

Validation: 3,429 runtime tests in 697 files and 1,577 session tests pass. The
subsequently expanded move file passes all 11 cases, including equal-total record
changes. Runtime builds and repository checks pass. The build also caught and
corrected a missing required empty format in the previous color-scale test.
Reviewed parity is now 654/871 declarations, with 217 open. The other completion
gates, including consumer cutover, responsiveness and legacy retirement, remain
open.

Range moves now reject unknown command fields before preparing cells or metadata.
Previously an obsolete caller-supplied destination-write array was silently
ignored and the source still moved. Both unsupported write kinds, the original
24 malformed-input cases, and partial/duplicate destination coverage are covered.
The semantic command derives destination writes internally. Copyable invalid
requests return a rejection; revoked proxies and accessors fail at asynchronous
command capture without invoking getters or publishing a version.

Host persistence coverage now includes the original simple-move and volatile
formula fixtures at both storage and serialization failure boundaries. The
replacement intentionally retains the atomic commit and reports a retryable save
error. Retries preserve the exact document and volatile results without command
replay or random draws. Undo during an outage supersedes the pending moved
version; retry, reopen and redo retain exact history, and a later source edit
still recalculates its dependent formula. This explicitly maps the architectural
change from synchronous engine rollback to host-owned saving and retry.

Validation: all 3,459 runtime tests, 1,577 session tests, and 89 host persistence
tests pass. Runtime builds, app TypeScript build, repository checks and whitespace
checks pass. Five additional atomic-move declarations are reviewed: 659/871 total,
with 212 remaining. Rich derived-format setup, foreign/stale move preconditions,
and the legacy transitive-Pivot rejection remain open in that family. The broader
consumer migration, responsiveness and retirement gates remain open.

The remaining atomic-move cases now have explicit migration evidence. External
identity/revision fields are rejected; actual stale cut captures are rejected
both after completed edits and behind queued edits. Portable cut exports transfer
copy content without authority to remove cells from the originating session.
Rich authored formatting and annotations move intact; the legacy derived data-bar
field is explicitly rejected as authored formatting. A transitive automatic Pivot
source change now waits for computation before one publication, and injected
computation failure leaves the original workbook untouched.

The contiguous move family exposed another guard gap. Partially overwritten
conditional-format and validation owners must be checked over their original
coverage, while wholly overwritten owners are exempt. The new preflight replays
complete retained formula programs before clipping, preserving earlier reference
deletions and separate reference hosts. It reports the failing original rule ID,
family and sheet through preparation, coordination and the public rejection.
This remains budgeted work; it does not infer safety from a rule's surviving
anchor alone.

All fourteen contiguous-move declarations are reviewed, including both sheet
scopes, case-insensitive qualifiers, local and shadowed workbook names, all six
partial-rule cases, overlapping source/reference ownership, hyperlink movement,
validation rollback, injected out-of-target payloads and table guards. Real host
persistence tests additionally verify one backend save for a complete successful
move and none for a rejected move. Successful cases verify exact history/reload.

Validation: 3,489 runtime tests in 702 files, 1,579 session tests in 208 files, and
all six focused move-persistence cases pass. Runtime/session builds, app TypeScript
build, repository checks and whitespace checks pass. The ledger now covers
676/871 declarations, with 195 open. Broader consumer migration, responsiveness,
format comparison and legacy retirement remain unfinished.

### Range-mutation annotation invariants (batch 295)

Four more original range-mutation declarations now have focused runtime evidence:
undefined preserves annotation fields, explicit null clears them, replacement
metadata is owned, copy-fill isolates source/destination metadata and clears stale
annotations, rejecting validation rolls back the entire fill, and number-series
fill retains destination annotations. The original 8x8 coordinates, inputs,
hyperlinks, notes, threaded-comment IDs and timestamp remain in the fixtures.
Public atomic write/annotation batches replace legacy mutable-cell setup; source
mutation isolation is exercised through the public annotation command. Successful
fill and write stages verify exact undo/redo and JSON document reload; rejected
fill preserves snapshot identity and the complete document with no publication.

The runtime suite passes 3,493 tests in 703 files. Runtime type checks pass;
the final focused four cases also pass after adding explicit preserved/replaced
input checks and history for the preserved-metadata stage. Repository evidence
now covers 680/871 declarations, with 191 open. These tests required no production
change. The remaining migration and release gates are still open.

### Structural range-mutation bundles (batch 296)

Six further original declarations are covered by twelve runtime cases: all four
cell-shift directions move complete rich bundles and rewrite the original formula
hosts, target-sheet row insertion rewrites both the host formula and hyperlink,
partial-merge and grid-edge guards reject without publication, all four copy-fill
directions copy owned border contributions and all other original metadata, and
clear-content history restores the full rich bundle after warning validation.
Successful operations also verify exact document undo/redo and JSON reload.

The original border helper emitted invalid five-digit hex colors. The replacement
explicitly tests rejection of those original payloads without publication, then
uses valid six-digit colors for movement while retaining all four distinct side
styles and widths. Atomic version-history tokens replace mutable range-snapshot
history and its separate eligibility query. These are documented API migrations.

All twelve focused runtime cases, runtime type checks, repository checks and
whitespace checks pass. No production change was needed. The evidence ledger is
686/871 reviewed, with 185 open; the two remaining declarations in the original
range-mutation suite concern conditional-format anchor rebasing and the retired
partial move-reference rewrite API. Broader migration/release gates remain open.

### Conditional-format range-mutation completion (batch 297)

The last two declarations in the original range-mutation suite are now reviewed.
All seven formula condition shapes retain the exact effective E5/F5 expressions
after A1 coverage is removed, and the eighth literal rule, all identities and all
priorities remain intact. Independent runtime formatting comparisons against
explicitly rebased original conditions exposed a defect in unbound color-scale,
data-bar and icon-set thresholds: they continued evaluating at the removed anchor.
The data-bar example produced 25% instead of 0%; changing the former anchor could
also remove the surviving icon entirely.

Clearing coverage now rebases those ordinary threshold formulas to a covered
anchor. Scalar formulas retain their independent authored basis and equivalent
per-cell meaning. Existing retained formula programs continue through their
projection path. Tests cover absolute/mixed/deleted references, a still-covered
explicit anchor, translation-budget rejection, actual formatting after changes
to removed cells, exact undo/redo and JSON reload.

The old reference-only move helper with caller-provided pasted-target skips is
an explicit API migration. Complete public moves own destination replacement and
reference rewriting together: skip fields reject atomically, overwritten target
rules are removed, and incoming formulas are rewritten exactly once. Tests retain
the original outside/pasted-rule fixture and add a real incoming formula/style
case, with one publication and exact history/reload.

Validation: 3,518 runtime tests in 706 files and 1,579 session tests in 208 files
pass, along with runtime type checks, repository checks and whitespace checks.
The parity ledger is 688/871 reviewed, with 183 open. The remaining consumer,
performance, format comparison and retirement gates are still unfinished.

### Detached placement origins (batch 298)

Two original detached-placement cases now have exact runtime evidence. An Origin
A1 `=B1` capture remains usable after deleting Origin and inserts into Target E5
as `=F5`. A foreign Copy Origin capture with `='Copy Origin'!E5` inserts into
Report E5 as `='Copy Origin'!I9`, even when both runtimes use the local ID
`sheet-1`; the foreign workbook remains unchanged. Each atomic insertion/paste
batch publishes once and supports exact history and JSON reload.

These two fixtures have no captured references affected by the destination
insertion. They do not close the first three detached-placement declarations.
The replacement currently exposes insertion placement for cuts/moves, while its
copy clipboard path rejects insertion and its captured-paste command has no
placement option. A general shift/paste batch is insufficient: captured cell,
conditional-format and validation references must be adjusted before relative
placement, including source-sheet renames and range-list targets. That semantic
operation remains required; foreign local IDs must not authorize a source rename.

Both focused cases, runtime type checks, repository checks and whitespace checks
pass. No production change was made in this batch. The evidence ledger is
690/871 reviewed, with 181 open; detached insertion and all remaining end-to-end
migration gates stay open.

### Captured-copy worksheet lineage (batch 299)

Captured copies now reconcile their source worksheet's current name using
process-local worksheet lineage. Local sheet renames update captured cell, CF and
DV formulas before ordinary, multi-region or special paste. The original capture
stays immutable, and retained rule programs receive an ordered rename rather than
being flattened. Session clipboard paste uses the same path.

Lineage belongs to immutable runtime versions, outside the persisted document and
public command data. History restores the original lineage; a new sheet created
after undo receives a different identity even if its durable string ID is reused.
Foreign-runtime and serialized captures do not acquire local lineage from matching
sheet IDs. Resolution uses the executing command's captured worksheet names,
including an earlier rename in the same batch and queued/background preparation.

Nine runtime cases and two session cases cover these paths, copied rule programs,
source-capture immutability, exact history and reload. The full runtime suite
passes 3,529 tests in 708 files; the session suite passes 1,581 tests in 209 files.
Runtime/session type checks, repository checks and whitespace checks pass. The
origin resolver takes scoped worksheet-name input, not the workbook aggregate.

This supplies the rename/identity prerequisite for detached insertion. It does
not implement the insertion/reference-adjustment operation yet, so the first
three detached-placement parity declarations remain open. The ledger remains
690/871 reviewed, with 181 open, and the broader completion gates remain open.

### Copied-cell insertion through runtime, session and app

`range.paste` now accepts an insert-cells destination placement. Preparation
resolves captured worksheet lineage, adjusts detached cell, hyperlink and rule
references, then expands insertion and paste into one private atomic batch.
Captured caller coordinates and rule coverage stay fixed during reference
adjustment, including when the source overlaps the destination insertion lane.
An explicit historical rule transform preserves this distinction across replay
and document reload. Per-instance reference validation runs before publication
and charges the calculation budget; it does not flatten historical programs.

The session exposes `session.insertCopiedCells` and semantic menu descriptors
for both directions. The app renders localized menu labels. Copied captures
remain reusable; cut-only commands keep their existing mode guard. Disjoint
copied selections are explicitly rejected for insertion.

Validation: 3,537 runtime tests in 710 files, 1,584 session tests in 210 files,
and 33 focused app DOM tests pass, including references, copied CF/validation
rules, overlapping source geometry, rejection atomicity, history, reload,
clipboard retention and focus restoration. Runtime/session builds, the runtime
app production build, and repository checks pass. The production build retains
its existing large-chunk warning. No additional legacy parity declaration is
credited by this implementation alone: the original detached-placement fixtures
still need explicit mapping and review. The ledger remains 690/871 reviewed,
with 181 open; the broader completion gates remain open.

### Original detached-reference placement fixtures reviewed

The first three original `range-placement-bundle` declarations now have explicit
replacement evidence: ten parameterized cases retain the original grid sizes,
sheet names, formula coordinates and expected results for same/cross-sheet
structural reference adjustment, quoted source renames, hyperlinks and DV list
sources. Each replacement also checks one publication, full-document undo/redo
and JSON reload. Source rules are authored before capture rather than supplied
as caller-prepared destination metadata; the evidence records this API migration.
The parity ledger advances to 693/871 reviewed, with 178 obligations still open.

### Copied comment identities

The original detached-comment fixtures exposed a missing copy participant:
range copy/paste retained comment and mention UUIDs and conflicting participant
metadata. Copy preparation now builds a private identity registry from resident
threads only when the captured range contains comments. It reserves incoming
identities before allocation, gives each copied comment and mention a fresh
canonical UUID, retains matching participant identities, and remaps conflicting
participants while preserving replies and mentions. The registry is budgeted,
local to preparation, and deterministic from the current workbook; rejected
commands cannot consume persistent allocation state.

Five original placement cases and four collision/budget tests pass. The explicit
cell-transfer fixture still requires exact supplied thread IDs: its adapter now
uses an annotation command in the same batch, preserving the original assertions
while distinguishing explicit authored writes from copied threads. All 3,556
runtime tests pass, along with runtime type checks. Four reviewed declarations
advance the ledger to 697/871, with 174 remaining. This fixes range copy/paste;
other transfer families and the broader completion gates still require their
own evidence.

### Insertion validation and persistence observables

Original same-sheet overlap, single publication/save, rejecting validation and
warning validation declarations now have reviewed evidence. Runtime tests retain
the original source values and coordinates, including a captured E7 source moved
to E8 while its copy lands at E5. Rejection preserves the exact snapshot and
revision. Warning feedback contains one target-cell issue with the copied rule
identity, list constraint, warning behavior and resolved Allowed choice.

The real persistence owner verifies one successful save and publication, native
reload and history, plus zero saves/publications and unchanged stored bytes on
validation rejection. Source-authored rules replace caller-prepared destination
metadata; semantic validation feedback replaces the legacy warning envelope.
These API migrations are explicit in the evidence. Four declarations advance
the ledger to 701/871 reviewed, with 170 still open. The separate save-failure
fixture with Pivot state and hostile-input fixtures remain open.

### Detached placement host guards and save recovery

All remaining detached-placement declarations now have reviewed evidence. The
original four malformed envelopes and twelve hostile proxy/accessor shapes
reject without getter invocation, session mutation, publication, save or stored
byte changes. Six additional cases cover the captured-source API and destination
placement fields. Retired caller-prepared reference/write/metadata envelopes are
explicitly rejected, with error categorization migrated to command capture.

The original 20x12 Pivot and rich-comment fixture is exercised under both storage
and serialization failure. The documented asynchronous host contract retains
one completed edit and its history, keeps previous saved bytes, reports the
failure, and retries without republishing. Source relocation, Pivot report cells,
original and copied comment identities, native reload and undo/redo remain exact.
This explicitly replaces the old synchronous save-error rollback contract.

All 117 browser-persistence tests in 25 files, the runtime app build and repository
checks pass. The parity ledger is 704/871 reviewed, with 167 open and none remaining
in `range-placement-bundle.test.ts`. Other parity and completion gates remain open.

### Rich row-sort invariants

Five original sort declarations now have reviewed replacement evidence. The
10x8 rich fixture retains every format, annotation, owner-specific border and
DV/CF semantic for ascending range, descending table and color sorts, while
formula inputs and references follow the destination row. The complete outside
cell bundle remains unchanged. The original imported snapshot helper and mutable
fixture helper were reviewed and fingerprinted; public commands replace the
fixture's direct state mutation. Successful sorts add one-publication checks,
exact document undo/redo and native-document reload.

Separate original fixtures verify that literal-only numeric validation gains no
formula anchor and that a two-cell SEQUENCE spill rejects sorting without any
anchor/child mutation. All 3,564 runtime tests in 715 files, runtime type checks
and repository checks pass. The ledger advances to 709/871 reviewed, with 162
open. Non-uniform rule permutations and the old split-rule allocation-limit
fixtures still require explicit review.

### Non-uniform rule sorting and identity limits

The remaining three original sort declarations now have explicit migration
reviews. Their exact moved and untouched effective DV/CF formulas, coverage,
payload values and owned borders are verified through sorting, undo/redo and
reload. The runtime retains one logical rule and its original identity, using
its formula basis or stored instance bindings; it does not create the three
independent rules expected by the former implementation.

Accordingly, a rule loaded near the generated-ID limit can be sorted without
consuming IDs. The next rule creation receives the exact expected next ordinal.
A provisional sort followed by a failing batch command preserves the original
snapshot/document and publishes nothing. These tests explicitly replace the
old split-allocation-induced failure requirement rather than claiming that
failure behavior remains. All 3,567 runtime tests in 716 files, runtime builds
and repository checks pass; the strengthened focused sort cases also pass.
The parity ledger is 712/871 reviewed, with 159 obligations still open.

### Trim selection guards at the command boundary

Reviewing the original trim fixtures exposed two runtime gaps: direct commands
could bypass the session read model's 100,000-cell limit and generated Pivot
footprint protection. Preparation now validates and coalesces selected coverage,
counts overlapping cells once, and rejects oversized selections or any generated
Pivot intersection before preparing text edits. The calculation budget also
bounds coverage and intersection work.

Regression tests verify atomic rejection, acceptance at exactly 100,000 unique
cells with duplicate ranges, undo/redo, and rejection when a selection combines
an editable source cell with a generated Pivot result. All 3,570 runtime tests
in 717 files, runtime builds and repository checks pass. All 1,584 session tests
in 210 files pass on a standalone rerun; a concurrent run had timed out in the
legacy 5,000-row autofill test. No timeout was changed. These regression tests
have not yet been credited as replacements for original trim declarations;
the parity ledger remains 712/871 reviewed, with 159 obligations open.

### Literal trim, table headers and validation parity

Three original trim declarations now have reviewed replacement evidence. The
exact literal fixture verifies four authored changes across nine selected cells,
including retained number/formula kinds, double NBSPs, tabs/newlines, formatting
on cleared text and the untouched outside cell. Numeric-looking text uses the
runtime's canonical apostrophe-prefixed input while retaining its text value.
Selection counts come from the session read model; authored-change counts are
independently observed instead of relying on the old synchronous scan receipt.

The original overlapping five-cell table fixture retains its exact final headers
and dependent value. Table creation already normalizes its two padded header
cells, so trim changes one input instead of the old three; the test explicitly
checks this migration. An additional internal-space header fixture verifies an
actual header rename and structured-reference rewrite in the same trim commit.
Successful cases verify document undo/redo and JSON reload. The original
text-length rejection preserves both padded inputs, workbook identity, selection
and history. All 1,588 session tests in 211 files, session type checks and
repository checks pass. The ledger is 715/871 reviewed, with 156 still open.

### Trim selection, Pivot refresh and host persistence parity

The remaining five original trim declarations now have reviewed evidence.
Session and direct runtime commands enforce the original invalid/oversized
selection rejection, exact 100,000-cell boundary and generated Pivot protection.
Duplicate selected ranges count once. Invalid selection construction itself is
rejected by session, while an explicit malformed trim command returns a structured
rejection. Sparse execution uses the semantic selection count rather than a
literal scan of empty cells; the boundary fixture changes exactly one stored cell.

The original padded North source fixture refreshes its on-source-change Pivot
in the same publication and history entry. Source revision advances from 1 to 2;
result revision advances from 2 to 3 because the preceding explicit policy edit
also refreshes consumers. This differs from the old result counter and is recorded
as an API migration. Undo/redo and document reload preserve both source and report.

The original persistence fixture saves normalized literal text exactly once via
the real host owner and native adapter. Reopening verifies its input, value and
text kind; persisted undo/redo reopen as exact documents. All 1,592 session tests
in 212 files and 118 browser-persistence tests in 26 files pass, along with session
type checks, the runtime app build and repository checks. All eight original trim
declarations are reviewed. The ledger is 720/871, with 151 obligations still open;
other completion gates remain open as well.

### Pivot source adapter parity

All eight original Pivot source adapter declarations now have reviewed runtime
evidence. The original range/table/headerless fixtures retain exact stable field
identities, data rows, source-column offsets and numeric records. Actual hidden
and filtered rows remain included, while table headers and totals stay excluded.
The captured range records feed the Pivot kernel and produce the original total
37. Header renames preserve field identity without changing retained captures.

Date and formatted-formula fields preserve their types, formats and exact serial
values. Typed headers remain accepted, duplicate and blank headers retain their
structured error codes and field positions, and missing/malformed sources fail
without changing workbook state. Explicit migrations cover frozen captures
instead of mutable detached records and structured source-definition rejection
instead of a throwing constructor. The tests use scoped candidate reads and
compare stored numeric objects directly. All 3,578 runtime tests in 718 files,
runtime type checks and repository checks pass; the final focused cases also
pass after correcting their immutable helper types. The ledger is 728/871
reviewed, with 143 obligations and other completion gates still open.

### GETPIVOTDATA formulas and grouped fields

Four original GETPIVOTDATA declarations now have reviewed replacement evidence.
Their exact two-measure sales fixture covers formula errors, compact/collapsed
sorting, filtering and manual refresh; the date fixture covers grouped labels,
measure/source aliases and formula evaluation. The review exposed two runtime
regressions: field-name failures were flattened to REF, and semantic lookups used
raw source fields without computed grouping fields. Field failures now map to
VALUE, while the lookup combines retained computed fields with captured source
metadata. Allocation accounting includes the computed field collection.

Generated formula references also use computed field names, so selecting a
January result produces a working Months/January query. Manual refresh publishes
the updated result and formula together, verified inside the subscriber as well
as after completion. Successful operations preserve exact undo/redo and JSON
reload. All 3,582 runtime tests in 719 files, runtime type checks and repository
checks pass; the final strengthened subscriber test passes separately. The
ledger is 732/871 reviewed, with 139 obligations remaining. The original semantic
index identity, no-rescan and direct-query declarations still require review;
other completion gates remain open.

### Indexed GETPIVOTDATA queries and allocation order

Two more original declarations now have reviewed evidence. The exact sales
fixture resolves through a semantic index even when both result arrays throw
on access. A warmed runtime resolver also returns the same detail with its
retained arrays guarded and no further materialization charge. Direct detail
coordinates, hidden subtotal 30, grand total 100, percent 0.1 and ambiguous Sales
measure diagnostics match the original. An older resolver stays at 10 after a
refreshed resolver observes 15, preserving retained-version isolation.

A new resource-limit regression exposed array concatenation before the allocation
budget check. The resolver now reserves capacity from array lengths first and
iterates the existing arrays without making that temporary combined copy. A
throwing iterator verifies rejection occurs before materialization. All 3,585
runtime tests in 720 files, runtime type checks and repository checks pass.
The ledger is 734/871 reviewed, with 137 obligations open. The separate original
published-index identity declaration remains unreviewed: the current cache is
private to each resolver, so no public identity guarantee is claimed here.

### Comment identities in fills and worksheet copies

Follow-up owner review found that copy-fill, repeated-text autofill and worksheet
duplication still reused source comment IDs. Fill preparation now supplies one
lazy, budgeted comment-copy allocator for all destinations. Worksheet copying
uses the existing detached comment preparation before copying authored owners.
Both reserve identities across resident sheets, preserve participant semantics,
and rebase each copied comment, reply relationship and mention. Numeric series
fills retain destination annotations and do not allocate copied thread identities.

Six regression cases verify multiple destinations, repeated sheet copies, rich
thread contents and relationships, other-sheet collisions, discarded provisional
copies in a rejected batch, and exact undo/redo/reload. Older four-direction and
deep-clone parity assertions now explicitly expect distinct copied IDs; their
migration reviews and fingerprints were updated while retaining every metadata
comparison. All 3,591 runtime tests in 721 files, runtime type checks and repository
checks pass. The parity count remains 734/871 with 137 open; these fixes advance
owner preservation without claiming additional original declarations or closing
the broader transfer and retirement gates.

### Pivot chart lifecycle and formatting parity

Four original Pivot chart declarations now have reviewed replacement evidence.
The exact two-sheet sales fixture verifies detail-only categories/series, refresh
from 10 to 15, and column-field removal producing 35/5 totals by region. Filtering
to Pears preserves its semantic key, secondary line styling and presentation
index even as its source index changes. Stale two-series presentation settings
remain editable after a reshape leaves one resolved series.

The independent formatted fixture verifies the exact combined date, currency,
percentage and boolean category label and the original French separator override.
Successful changes verify full document and chart-data undo/redo/reload. Strict
commands receive explicit normalized constructor fields and detached update
definitions; the review does not claim legacy convenience-constructor naming or
host persistence coverage. All 3,595 runtime tests in 722 files, runtime type
checks and repository checks pass. No production change was required. The ledger
is 738/871 reviewed, with 133 obligations and other completion gates still open.

### Pivot chart deletion and semantic edit guards

Three more original declarations now have reviewed evidence. Removing a report
sheet removes a PivotChart hosted on another sheet, with one publication and
exact undo/redo/reload. Authoring tests exposed missing category and series-order
guards: a PivotChart could accept overrides that conflict with its semantic
source. Command preparation now rejects category and series-source overrides,
and unkeyed positional reordering, until the chart is explicitly converted.
Existing semantic-key presentation and stale styling remain accepted.

Additional create/update cases cover values, x-values, bubble-size and name
sources. Saved-document decoding remains separate: the original invalid saved
category/series overrides still load, and resolution ignores them in favor of
Pivot categories and values. Strict command rejections preserve snapshot identity
and publish nothing. The native persistence/deletion declaration remains open.

All 3,602 runtime tests in 723 files, runtime type checks and repository checks
pass. The ledger is 741/871 reviewed, with 130 obligations and the broader
completion gates still open.

### PivotChart native persistence and ordinary-chart retention

The last original PivotChart declaration now runs through the real native host:
save/reopen preserves the PivotChart marker, deleting the Pivot removes that
semantic chart, and an ordinary chart retains its dangling Pivot source and
resolves to no data. The regression exposed source cleanup that incorrectly
cleared the ordinary chart reference; removal now preserves it and its identity.
Native reopening after deletion, undo and redo verifies exact documents, with
one deletion publication/save and no persistence errors.

All eight original PivotChart declarations have reviewed evidence. Validation
passes: 3,602 runtime tests, 119 browser-persistence tests, runtime and app builds,
and repository checks. Reviewed parity is 742/871; 129 declarations and the
broader completion gates remain open.

### GETPIVOTDATA index lifetime

The remaining original semantic-index identity declaration now has explicit API
migration evidence. The runtime keeps indexes private and lazy within a budgeted
calculation resolver. The regression observes the real index constructor: repeat
queries reuse one frozen index with exact axis IDs and semantic-cell counts;
unchanged-source refresh advances the result revision and a fresh resolver builds
a distinct index. Queries through retained old and fresh resolvers remain stable.
This does not claim index sharing across independent calculation resolvers.

The original 40x20 sales fixture, both measures and all three axes are retained.
No production behavior changed in this review. Runtime tests, type checks and
repository checks validate the addition; reviewed parity is 743/871, leaving 128
declarations and the broader completion gates open.

### Spill-clear diagnostics and history parity

Partial spill clears now reject with `spillChildDestination` and an owned,
frozen `spill` context identifying the sheet, child, anchor and complete range.
Previously the runtime returned a generic clear error. Preparation, coordinator
and public outcome wrappers now preserve the context. Content, Clear All and
formatting-only paths reject without publication, including rollback of an
earlier command in the same batch.

The original 20x10 SEQUENCE(2,1) fixture verifies both child rejection modes,
anchor-only content clearing and full-footprint Clear All. Valid clears remove
generated cells, publish one revision, and preserve exact undo/redo and reload.
All three original spill-clear declarations have reviewed evidence. Focused
clear tests, the full runtime suite, runtime and app builds, and repository checks
pass. Reviewed parity is 746/871; 125 declarations and the broader completion
gates remain open.

### Subscriber reporting isolation

The original subscriber-reporting declaration now runs through the public
runtime facade. A throwing subscriber cannot prevent a later subscriber from
receiving the exact commit, and a throwing host reporter cannot break the
command or its subsequent undo/redo. A throwing console-error spy confirms
neither path invokes fallback host logging. The replacement requires an explicit
reporter; a no-op callback preserves the legacy omitted reporter's silent case.

Both parameter cases, all 3,610 runtime tests, runtime type checks and repository
checks pass. No production change was needed. Reviewed parity is 747/871,
leaving 124 declarations and the broader completion gates open.

### Core Pivot report lifecycle and shared-source Refresh

Original report creation and destination-growth cases now retain the 30x10
North/South sales fixture, generated-only headers, exact report extents, manual
refresh values/revisions and independent sibling-sheet dimensions. The duplicate
case retains filters/styles and a stale source capture, assigns independent
report/filter identities, supports independent definition edits, and guards
source deletion until its last report is removed.

This review exposed a user-facing Refresh gap: the session refreshed only the
selected report. It now selects every report sharing that source and dispatches
one atomic runtime refresh. The read model disables Refresh when a linked owner
is protected; forged management commands reject, and reports with independent
source identities keep their retained values. The lower-level runtime command
continues to accept an explicit report list.

Live source revisions track input dirtiness immediately; retained source revisions
track the captures consumed by manual reports. This intentional metadata/API
migration is explicit in the parity evidence, as are generated-ID and required-name
changes. Creation, growth, duplication, edits and refresh have exact history/reload
checks. Reviewed parity is 750/871; 121 declarations and broader gates remain open.

Validation passes: 3,612 runtime tests, 1,594 session tests, runtime/session/app
builds and repository checks.

### Shared-source refresh collision diagnostics

The original two-report growth collision now verifies the complete session path:
Refresh of the second report rejects when the first would overlap A10. Both
reports retain total35 and captured source/result revisions1; the session,
document, history and live source revision remain unchanged with no publication.

The test exposed discarded placement diagnostics. Pivot placement now identifies
the failing report, and public rejections preserve its blocking kind and exact
bounds. A centralized owned rejection projection replaces independent wrapper
copies; its exhaustive diagnostic-key type requires future fields to be handled
explicitly. Rejection data is frozen, including nested bounds.

Validation passes: 3,612 runtime tests, 1,595 session tests, runtime/session/app
builds and repository checks. Reviewed parity is 751/871; 120 declarations and
the broader completion gates remain open.

### Pivot placement blockers, resize and move

All seven original placement scenarios now have reviewed evidence: source,
ordinary cell, merge, table, spill, another Pivot, and an out-of-grid anchor.
Failures preserve the document and snapshot without notification; a subsequent
valid creation proves that source/report IDs were not consumed. Collision
results identify the proposed report and exact blocker bounds/identity.

The existing-report case checks failed expansion at C6, successful two-measure
expansion, rejected movement onto its source, and successful movement to C11.
Failures retain the valid definition, result revision and extent; successful
resize/move preserve exact history and reload. Placement diagnostics now include
the worksheet ID as well as blocker coordinates.

All 3,620 runtime tests, focused session regressions, runtime/app builds and
repository checks pass. Reviewed parity is 753/871; 118 declarations and the
broader completion gates remain open.

### Pivot error recovery and shared-source edits

The original recovery case now verifies duplicate-header and unknown-field
rejections while preserving the complete valid report, result revision and
captured total. Fixing the header allows refresh to advance the result revision;
undo/redo and reload retain exact recovered state. Errors live in command outcomes
rather than mutating the retained report's transient `lastRefreshError` field.

The shared-source edit case verifies that removing a required field or expanding
into another report rejects atomically. Moving the Count report then allows one
source edit to update both report revisions and totals35/3. The simultaneous
planner reports the same overlap pair with reversed failing/blocking roles from
the old planner; that diagnostic migration is recorded explicitly. Successful
source edits preserve exact undo/redo and reload.

No production change was needed. Reviewed parity is 755/871; 116 declarations
and the broader completion gates remain open.

Validation passes: 3,622 runtime tests, runtime type checks and repository checks.

### Report-owned definitions and cycle recovery

The original definition-isolation case now uses the session Refresh command:
changing First Report to Count advances only its result revision, while Second
Report and the shared source remain unchanged. A subsequent source edit and
Refresh update both reports in one publication/history entry, with exact totals,
revisions, undo/redo and reload.

The formula-cycle case retains B2=B9+1 and verifies three rejected refreshes,
unchanged captured results and no publication. Moving the report to A11 breaks
the live cycle while preserving its old result; refreshing then computes21.
Creating the cyclic report in a fresh workbook also rejects atomically.
Native reload deliberately preserves the validated historical manual capture,
rather than the legacy loader's rederivation/quarantine behavior; refreshing it
still rejects the cycle. The native capture semantics, no-op placement and source
revision counting differences are explicit in the reviewed evidence.

No production change was needed. Reviewed parity is 757/871; 114 declarations
and the broader completion gates remain open.

Validation passes: 3,623 runtime tests, 1,596 session tests, both package type
checks and repository checks.

### Automatic Pivot refresh and formula-backed duplicate removal

The original policy lifecycle now verifies two shared reports through manual
refresh, enabling automatic refresh over already changed inputs, a later source
edit, an unrelated edit and switching back to manual. Exact totals and source/
result revisions are retained; automatic changes publish once and round-trip
history and reload. Awaited atomic commands replace the old deferred refresh
scheduling.

The formula-backed source case retains the original 10/10/20 duplicate fixture
and D:E source formulas. Removing one duplicate updates the formula inputs,
advances the source revision and recalculates the Pivot total from 30 to 20 in one
publication, with exact history/reload checks.

No production change was needed. Reviewed parity is 759/871; 112 declarations
and the broader completion gates remain open.

Validation passes: 3,625 runtime tests, runtime type checks and repository checks.

### Shared manual Pivot captures during report creation

The original shared-cache scenario exposed a behavior regression: creating a
second report after editing a manual source read the live total (35) instead of
the retained total (30). Creation now reuses the latest published capture among
reports sharing that manual source. Definition changes and native reload retain
that capture until explicit refresh; refreshing both reports produces the
expected sum/count values and result revisions.

Additional regressions cover siblings at different captured revisions and a new
report placement that introduces a live dependency cycle. Capture reuse selects
the newest retained revision and still checks the new owner's live dependencies;
cycle rejection leaves the snapshot and identity allocation unchanged. Creation
history restores exactly.

Source preparation is shared within each calculation phase. The current refresh
performs three phase-specific preparations, rather than the old kernel resolver's
single cached call; this internal API difference is recorded explicitly in the
evidence. Reviewed parity is 760/871; 111 declarations and the broader completion
gates remain open.

Validation passes: 3,628 runtime tests, 1,596 session tests, runtime type checks,
app build and repository checks. Initial concurrent full runs each timed out in
an unrelated expensive test; both complete suites passed when rerun sequentially
without changing test timeouts.

### Pivot definition ownership and result-window reads

Four original definition-copy cases now run in the standalone Pivot package.
They retain the exact style options, no-data field IDs, date levels and numeric
bounds, checking detached nested references and stability of the authored input
after mutation. The public normalizer replaces the retired workbook clone helper;
the parity inventory now includes tests at this owning domain layer.

The original single-cell result-window fixture also has a public runtime
regression. Snapshot editor/report metadata and range-limited cell/style reads
retain the original fields, A6:B9 extent, B7 value10, relative offset and value
role. Frozen snapshot values reject the original mutation attempts; repeated
reads and the workbook remain unchanged. This immutable API migration replaces
the old combined window API's writable detached clones.

No production behavior change was needed. Reviewed parity is 765/871;
106 declarations and the broader completion gates remain open.

Validation passes: 3,629 runtime tests, 145 Pivot domain tests, both package type
checks and repository checks, including the expanded inventory regression.

### Pivot persistence and overlapping saved reports

The original overlapping-report fixture now exercises public native loading in
both catalog orders. Native documents require coherent retained placements, so
the entire malformed document rejects before a runtime is returned. The caller's
input and existing runtime remain unchanged; repairing the second anchor allows
both reports to load with their original totals. This explicitly differs from
the retired loader's deterministic winner and quarantined second report.

Valid native round trips retain the original sorted currency report, normalized
definition, source revision, generated extent, South/North order and dependent
formula value35 without authoring generated cells. The policy-change command
recomputes the report and advances result revision to3 after manual refresh2;
that difference from the old policy-only setter is recorded explicitly.

A separate round trip preserves two independent measures over the same source
field: the sum and percent-of-parent-row-total captions, definitions, values10
and one-third, and percentage display format.

No production change was needed. Reviewed parity is 768/871;103 declarations and
the broader completion gates remain open.

Validation passes: 3,632 runtime tests, runtime type checks and repository checks.

### Calendar grouping, totals and compact-layout persistence

The original calendar grouping fixture now verifies derived year/quarter/month
metadata, refresh from years2024/2025 to2024/2025/2026, exact grouping definitions,
reload and history. Separate fixtures preserve hidden grand totals while keeping
the semantic total30, and automatic regional subtotals with North Total30.

The compact-layout fixture exposed a real runtime regression: the domain layout
retained indent3 for Boston, but generated-cell projection discarded it. Generated
cells now carry indentation into cell and format reads, and copied report values
retain it. The original labels, dimensions and value20 survive native reload.
Additional checks preserve preexisting bold formatting and copied indentation
through reload and exact undo/redo.

Reviewed parity is 772/871;99 declarations and the broader completion gates remain
open. The saved-result APIs and native persistence differences are recorded
explicitly in the evidence.

Validation passes: 3,636 runtime tests, 1,596 session tests, runtime type checks,
app build and repository checks. The changed candidate-cell helper was re-reviewed
against its existing dirty-recalculation evidence before updating that fingerprint.

### Pivot labels, no-data members, style and collapsed identities

The original repeated-label fixture now preserves the suppressed East label,
Cambridge value10 and exact tabular dimensions across native reload. Its blank
label cell remains owned by the report and rejects direct writes. The no-data
fixture keeps West visible with a blank value under the Online filter, while
the semantic total remains40. Saved mediumGreen style options also reappear in
generated cell presentation.

Separate row and column fixtures retain the original East and FY25 collapsed
member identities, blank child labels, layout dimensions and total30. Reloading
then editing the source and refreshing produces35 without changing the member
identity or collapse state. Collapse history and a second reload also preserve
the expected documents and results.

No production change was needed. Reviewed parity is777/871;94 declarations and
the broader completion gates remain open.

Validation passes: 3,641 runtime tests, runtime type checks and repository checks.

### Pivot filter reapplication and source/report history

The original label, value and top-one rank filters now retain their exact
definitions, member sets and totals through native reload. The loaded runtime
then changes North from10 to30: manual results remain stale until refresh, after
which the label filter yields North30, the value filter yields both regions50,
and the rank filter changes its winner from South to North30. Refresh history and
a second reload preserve the changed results.

Removing a report and its source now has a focused history regression that
restores the exact original document, source, generated cells and total30, then
redoes both removals. Command history replaces the retired arbitrary engine
checkpoint API; that migration is explicit in the evidence.

No production change was needed. Reviewed parity is781/871;90 declarations and
the broader completion gates remain open.

Validation passes: 3,645 runtime tests, runtime type checks and repository checks.

### Pivot structural movement and source protection

The original structural fixtures now cover row movement of sources, generated
regions and dependent formula references, including exact history restoration.
Column insertion retains the original field identities and allocates a distinct
reserved field ID; deleting that column restores the original schema. Native
reload preserves the intermediate and final documents.

Report splits, report deletion and movement beyond the grid reject without any
publication. Live source deletion is also guarded, while partial source-row
removal retains the manual result until refresh. Renaming sheets preserves
source/report ownership; deleting the report sheet removes its result and keeps
the source.

No production change was needed. Reviewed parity is784/871;87 declarations and
the broader completion gates remain open.

Validation passes: 3,648 runtime tests, runtime type checks and repository checks.

### Table-backed Pivot identities and guarded naming

The original table-source fixture now preserves table and column identities
through row and column movement, then refreshes to total30. Deleting the complete
table or its measure column rejects atomically. The runtime explicitly counts
table movement as a source-input change: revisions1/2/3 coexist with the retained
manual capture1 until refresh, when capture3/result2 become current. This differs
from the legacy source counter and is recorded as an API migration.

Case-insensitive report-name conflicts reject without mutation. Renaming keeps
the stable report ID; deleting its source remains guarded until the report is
removed. Native reload and undo preserve the renamed document. ID-based lookup
and commands replace the legacy name-based getter/deletion API.

No production change was needed. Reviewed parity is786/871;85 declarations and
the broader completion gates remain open. A fresh inventory confirms that five
earlier report cases (generated-cell formulas, write protection, spills, reverse
collisions and adjacent table expansion) still need reviewed mappings.

Validation passes: 3,650 runtime tests, runtime type checks and repository checks.

### Generated Pivot formulas, write guards, spills and adjacent edits

The original formula fixture now checks generated labels and currency formatting,
SUM60 remaining stale until refresh produces70, movement producing0 at the old
range and35 at the new reference, then deletion returning the reference to blank.
Exact move history and native reloads preserve those states.

Direct writes, mixed input/deletion batches, clears and both formatting APIs reject
without changing the workbook. Authored bold formatting remains separate from
the generated currency format. The original SEQUENCE spill is blocked by the
Pivot; removing the report releases the array, which then spills1 through5.

An actual single-cell editing command commits the safe adjacent value while
suppressing table expansion into the report, with exact history and reload.
The broader reverse-collision case remains open pending review of the legacy
leftward table-resize API.

No production change was needed. Reviewed parity is790/871;81 declarations and
the broader completion gates remain open.

Validation passes: 3,654 runtime tests, runtime type checks and repository checks.

### Reverse Pivot collisions and the resize API boundary

The remaining report-lifecycle case now checks unavailable merges, table creation
and totals growth, sorting and border writes against the original generated
region. Every supported runtime operation rejects without mutation. The side
table's original proposed leftward overlap is tested against the same placement
validator used by current resizing; its original bounds remain unchanged.

Current session/runtime resizing retains the top-left corner and changes the
bottom/right edges. That differs from the retired arbitrary-bounds resize API,
so the evidence explicitly identifies the participant-level check for the old
leftward descriptor. An additional supported row resize verifies coordinator
rollback against the generated region.

No production change was needed. All44 report-lifecycle declarations now have
reviewed evidence. Overall parity is791/871;80 declarations and the broader
completion gates remain open.

Validation passes: 3,655 runtime tests, runtime type checks and repository checks.

### Pivot definition normalization and legacy version handling

The standalone Pivot package now verifies the original complete default shape
and version6 emission for value calculations, collapsed members, sorting and
numeric/manual grouping. The native-format adapter separately verifies removal
of legacy persistence metadata and detached ownership of every original nested
field. Mutating the input cannot change the migrated definition.

Missing and unknown definition versions reject with the native adapter's typed
unsupported-version error. The retired owner-restoration helper and its error
message are explicitly mapped to this adapter boundary; calculated-result
initialization remains a separate import step.

No production change was needed. Reviewed parity is794/871;77 declarations and
the broader completion gates remain open.

Validation passes: 147 Pivot tests,83 native-format tests, both package type checks
and repository checks.

### Pivot placement precedence and replacement-output cycles

The original preflight fixtures now verify that a result may grow beyond the
grid from an in-grid anchor, while an out-of-grid anchor rejects. The complete
stack of simultaneous blockers is checked in order: source, merge, table, active
Pivot, proposed Pivot, spill and authored cell, followed by successful placement
when all are removed.

The one-cell dependency fixture preserves A1 reading B1: an active generated B1
causes a cycle, removing that output permits the plan, and proposing B1 again
restores the cycle. Scoped final-region inputs replace the old active/proposed
wrapper API; this ownership change is explicit in the evidence.

No production change was needed. Reviewed parity is797/871;74 declarations and
the broader completion gates remain open.

Validation passes: 3,658 runtime tests, runtime type checks and repository checks.

### Pivot Show Details from retained source rows

The replacement runtime now exposes bounded Pivot details reads and an atomic
`pivot.showDetails` command. The standalone Pivot package matches detail,
subtotal and total coordinates against captured rows, reapplies record filters
and grouping, and restricts extracts to visible leaves after value filtering.
It returns original source fields and values and rejects missing or inconsistent
lineage. Allocation accounting covers preparation, lookup keys and output rows.

Extraction uses the definition, locale and source snapshot of the published
result. Editing a manual source does not change its details until refresh;
persistence and history preserve that distinction. The new worksheet contains
literal values, so formula-like source text cannot become an executable formula.
Failed extraction or sheet creation publishes nothing and consumes no identity.

The session exposes Show Details through a revision-bound context-menu command,
selects A1 on the new worksheet and restores selection with undo/redo. Queued
completion respects newer navigation and clipboard activity. React supplies the
existing localized label and dispatches the semantic command.

All six original drill-through declarations now have reviewed public-runtime
coverage, including table-backed reports on another sheet. Reviewed parity is
803/871; 68 declarations and the broader completion gates remain open.

Validation: all 153 Pivot tests, the full runtime and session suites, additional
focused resource/clipboard checks, package type checks and repository checks.
A Bun.WebView test verifies the menu, retained values, worksheet creation,
undo/redo and saved reload. Screenshots were inspected for menu and extract.

### Deterministic Pivot refresh order and shared-source planning

Independent refreshes now follow worksheet order, then row, column and report
identity. This ordering is used for actual computation attempts and supplied as
a priority to dependency planning. Upstream dependencies still run before their
consumers. The root owns workbook presentation order; the graph receives only
numeric priorities and scoped providers. Sorting and priority storage share the
command's resource budget.

The original three refresh-planner declarations have reviewed replacement
coverage. The original report positions are checked against both the candidate
plan and actual computation order. A B4 edit inside the A1:C5 automatic source
updates every shared report, while an outside (10,10) edit preserves the retained
results. Fresh comparison of unchanged captures retains the candidate and its
results; North-to-South publishes all reports at source revision 2 in one commit.
The old partial source-cache fixture is explicitly mapped to a valid runtime
capture rather than being treated as a supported raw-cache injection API.

Reviewed parity is806/871;65 declarations and the broader completion gates remain
open. Validation passes: 3,671 runtime tests, runtime type checks and repository
checks. The existing sibling-repair test now expects B before A because B is
above A; its repair and atomic-publication assertions remain intact.

### Pivot result consumers and timeline persistence

The original named-range lifecycle now has public-runtime coverage for exact
report geometry and SUM values through total removal, cross-sheet movement,
document restoration and Pivot deletion. Workbook scope is explicit in the new
name representation. The ordinary chart case verifies original categories,
series captions and values, and exact source identity after reshape and move.
JSON host-save restoration preserves both chart data and the Pivot-backed name.

The original four-date timeline fixture verifies that Product cannot create a
timeline, Date creates one through the slicer infrastructure, and changing its
presentation from month to quarter survives host-save restoration. The test
preserves original dates, values, report/timeline anchors and timeline dimensions.
Persistence callbacks now belong to the host; they subscribe to committed
snapshots instead of being injected into the workbook engine.

No production change was needed for these three declarations. Reviewed parity
is809/871;62 declarations and the broader completion gates remain open.
Validation passes: 3,674 runtime tests, runtime type checks and repository checks.


### Slicer lifecycle parity and source-field default names

Eight original slicer lifecycle declarations now have reviewed public-runtime
coverage: sheet duplication remaps identities and connections; off-axis selection
survives report edits; deleting objects, reports or the host sheet clears the
appropriate filters; host save/load preserves selection and connections; connecting
and disconnecting reports preserves one selection; distinct-source connections
are rejected; and failed batch placement leaves both reports and selection intact.
The fixtures preserve the original East/West values, report anchors and exact
filtered totals. Public command inputs and host persistence replace legacy engine
mutation and injected persistence APIs explicitly.

Review exposed a default-name mismatch: session insertion generated Slicer 1 or
Timeline 1 instead of using the source field name. Both insertion definitions now
use the field name, as the original creation policy did. Session regressions verify
the command default, created name and subsequent default, and browser checks
verify the actual accessible object names for slicer and timeline insertion.

All 3,682 runtime and 1,600 session tests pass, as do session/runtime/app builds,
both Bun.WebView browser flows and repository checks. Screenshots were inspected.
Reviewed parity is 817/871; 54 declarations and the broader completion gates remain
open. This does not complete production cutover or legacy retirement.

### Original Pivot conditional-format scope lifecycle

Five original scope declarations now have focused public-runtime counterparts.
They retain the original North/South, Product and Sales fixture, B2 report, B16
copy and E4 cross-sheet destination. Assertions compare expanded rule coverage
against every semantic measure cell before and after compact-to-tabular layout,
copying and movement, and verify rule cleanup on report deletion or one-cell
format clearing. Host JSON save/load preserves scope and exact coverage.

The identity-exhaustion case loads two scoped rules with the original near-limit
ordinal pattern, rejects duplication with `identityLimit`, preserves the exact
snapshot without publication, and then creates the next report with the unconsumed
identity. This is a typed-command migration from the original thrown RangeError.
Semantic rule authoring uses empty ranges, replacing the legacy ignored placeholder;
the scope read model additionally carries report and measure labels.

No production change was needed. All 3,687 runtime tests, the runtime build and
repository checks pass. Reviewed parity is 822/871; 49 declarations and the broader
completion gates remain open.

### Retained Pivot source and result ownership

The two original source-cache declarations and orchestrator ownership declaration
now have explicit API-migration evidence. Valid source captures retain the original
Region/North data and A1:B3 binding while adding the header and blank data required
by complete capture validation. Caller changes to command inputs or loaded source
fields, records, ranges and revision cannot alter retained data; snapshot writes
are rejected. Policy-only source edits leave revision unchanged, manual data edits
leave older captures intact until refresh, and range changes advance the binding
revision even when nonblank records do not change.

The replacement computation cache is command-local and may reuse equal calculation
data across source bindings while attaching the new source snapshot. That is
separate from the authored-versus-retained revision contract tested here. The
original orchestrator's mutable result clones and last-refresh-error field migrate
to immutable loaded result snapshots and owned command rejection diagnostics.
A real collision at row 1, column 2 verifies nested diagnostic ownership, repeated
rejection and unchanged runtime state.

No production change was needed. The three focused regressions, full runtime
suite, runtime build and repository checks pass. Reviewed parity is 825/871;
46 declarations and the broader completion gates remain open.

### Exhaustive reference-move contracts for the authored schema

The original four reference-move contract declarations now cover the replacement
schema. A root-owned policy classifies every authored document field, and the
move composition must supply every visited family through its derived type.
A feature-owned cell policy classifies every authored cell field and requires the
move participant to supply content and hyperlink references. Calculated values,
spills and programs remain separate from authored transfer records.

Source and object policies include explicit region header/data geometry, and both
runtime dispatchers now have exhaustive guards. The original stable table-source,
slicer and image fixture passes through the scoped participants without replacing
any identity. These contracts remain internal to their respective layers; the
initial aggregate policy placement was corrected after the boundary check caught
it inside a feature module.

All 3,694 runtime tests passed; after the module-placement correction the thirteen
focused contract/source/object cases, runtime build and repository checks pass.
Reviewed parity is 829/871; 42 declarations and the broader completion gates remain
open.

### Range-transfer ownership and history contract

Six original transfer declarations now have reviewed replacements. An exhaustive
root-owned policy classifies every authored sheet and workbook field; the captured
range type derives its five transferable stores from that policy. Host metadata,
merge guards and excluded worksheet settings remain explicit. Range-document
import accepts omitted border sides and rejects each original malformed border
contribution. Export/import owns nested cell notes, borders, conditional formats,
validation and widths independently of caller mutation.

The merge/spill regression exercises capture directly: merged ranges reject,
authored records exclude spill ownership and captured values retain spill output.
Clear and fill cases compare actual before/after worksheet keys against each
original exact store list. History no longer infers a partial snapshot from effect
hints: every original unknown or malformed hint is rejected as fabricated authority,
while a real token restores and redoes the entire exact workbook document.

The six focused cases, full runtime suite, runtime build and repository checks
pass. Reviewed parity is 835/871; 36 declarations and the broader completion gates
remain open.

### Reference-move preflight ownership diagnostics

Three original declarations now have public command coverage for fourteen cases:
source table/filter/merge intersections, missing source worksheets, and the ten
same-sheet/cross-sheet combinations of partially moved chart references. The
original geometry, chart type and reference-field paths are retained; public
construction supplies valid owners in place of incomplete raw document records.

The chart cases exposed missing owner diagnostics. Range projection errors now
carry the chart host and exact source/category/series field path through the
command rejection boundary. The result and owner are immutable. Failed moves
preserve snapshot identity, the original reference formula and zero publications.
The command-level `invalidRangeMove` code replaces the old standalone preflight
codes, with the cause and owner preserved explicitly in the reviewed mappings.

All 3,714 runtime tests, runtime/session builds and repository checks pass.
Reviewed parity is 838/871; 33 declarations and the broader completion gates remain
open. The remaining reference-move graph and payload cases still require review.

### Complete reference graph and moved payload coverage

The final three reference-move declarations now have reviewed replacements.
The authored worksheet reference policy is exhaustive alongside the document
policy. Payload tests verify the original mixed local/disjoint formula,
hyperlink, conditional-format formula and validation-list target after movement,
including the calculated value and exact history.

A combined public move exercises named ranges and formula-name bases, table
calculated/total formulas, Pivot source bindings and revisions, every chart
source/text/axis reference path, conditional formats and validation. Disjoint
references, local-name scope and chart placement remain fixed. A scoped participant
also preserves the original overlapping Pivot-result name, while the public fixture
uses valid tables and Pivot captures. JSON loading and undo/redo restore the exact
whole result.

The old helper-only skipFormulaRanges option was not used by the production move
path. The replacement command rejects that extra field and rewrites all references
once; the evidence records this removed helper option explicitly rather than
claiming the old opt-out still exists. All 3,717 runtime tests, the runtime build
and repository checks pass. Reviewed parity is 841/871; 30 declarations and the
broader completion gates remain open.

### Dependency membership, calculation order and cycles

All thirteen original dependency-graph declarations now have runtime evidence.
The original formulas cover single and multiple cells, ranges, cross-sheet reads,
literals, nested calls, workbook names and lambda shadowing. Replacement assertions
inspect committed actual-read dependencies, preserving compact range storage and
expanding only in the test helper. An IF branch change additionally proves that
inactive reads leave the dependency set; static AST extraction is no longer the
runtime contract.

Trace functions verify completion order for the original chain and diamond,
including one shared-dependency evaluation. Cell outcomes prove two-cell and self
cycles, while an independent node still completes beside a cycle. Demand-driven
calculation replaces the old returned topological-order/cycle-set API explicitly.

All 3,730 runtime tests, the final focused thirteen cases, runtime build and
repository checks pass. Reviewed parity is 854/871; the remaining seventeen
legacy declarations concern async Pivot computation. The broader production,
responsiveness and retirement gates remain open.


### Async Pivot executor ownership, failure and atomic publication

Seven additional legacy cases now exercise the public runtime with the original
Region/Sales fixture: retained executor output ownership, detached input records,
slicer failure, shared-source batch publication, second-source failure attribution,
cancellation with late output, and host startup failure.

Host startup and promise failures now become typed computation rejections with
PivotTable/source ownership. The boundary preserves domain and allocation errors;
completion validation remains a runtime error. Host failures terminate refresh
preparation rather than retrying an unavailable worker through fixed-point passes.
Failed work preserves the exact prior snapshot, including slicer state and totals.

Sequential shared-budget execution and command-local reuse replace parallel
duplicate executor jobs. Source revisions identify content rather than counting
refreshes. Returned command diagnostics replace mutable lastRefreshError state.
These API differences are recorded explicitly in the seven assertion mappings.
The existing slicer failure test now requires the typed rejection; its four
previously mapped test bodies and shared fixture are unchanged.

Reviewed parity is 861/871, leaving ten automatic-refresh/concurrency cases.

Validation: all 3,737 runtime tests (759 files), runtime/parity TypeScript builds,
repository checks, and diff checks pass.

### Async grouping, shared-source contention and formula invalidation

Three further original async fixtures now have direct public-runtime assertions.
The Date/Sales fixture proves year/month grouping has not materialized before
executor startup and checks the exact generated row fields and seven source-member
field identities after computation. Competing refreshes of both shared-source
reports publish once, with the second completion rejected as stale. The session
expands Refresh to siblings; the low-level command receives those report IDs.
Command-local reuse requires one computation per command for identical reports.

The B2=D1 fixture proves an edit outside the source range invalidates its calculated
source value. The source edit, formula and automatic result publish together only
when execution completes. This replaces the legacy early cell publication followed
by a separate automatic refresh. Source revisions identify content rather than
counting unchanged refreshes. The assertion ledger records these API differences.

Reviewed parity is 864/871. The remaining seven cases are source-scan avoidance,
explicit-refresh contention, and automatic refresh interleavings with move,
duplicate, create, rename and delete. Current authored-command preparation rejects
intervening authored roots wholesale; those automatic-refresh variants need
implementation and direct verification, not credit from explicit-refresh tests.

Validation: all 3,740 runtime tests (760 files), runtime/parity TypeScript builds,
repository checks, and diff checks pass.

### Avoid unrelated automatic-source materialization

Automatic refresh now reuses a published source capture when the retained report,
source identity/revision, locale and complete source inputs remain unchanged.
Change detection includes authored cells, formula results, generated cells and
coverage, table metadata and range validity. It runs once per shared source in
that pass. New, stale or changed captures still resolve, and dependency-cycle
validation remains in place. The source-input adapter is shared with revision
stamping so these two paths observe the same input boundaries.

The original K21 unrelated-edit fixture now proves zero source resolutions and
executor calls, both before and after a real B2=25 refresh. The affected edit
remains private until computation completes, then publishes total55 and one
result revision. The new pipeline's four affected-source captures are explicitly
checked and documented in the mapping: detection, preparation, settlement and
final validation replace the legacy single-capture lifecycle.

All 3,741 runtime tests (761 files), runtime/parity builds, repository checks and
diff checks pass. Reviewed parity is 865/871. The remaining six cases concern
explicit-refresh contention and move/duplicate/create/rename/delete interleavings
with an in-flight automatic refresh.

### Replan pending source edits after Pivot lifecycle publication

Cell-input commands now retain their authored worksheet and semantic preconditions
while permitting intervening Pivot/source/object changes. They prepare against the
current document and generated regions. Worksheet growth is permitted when the
remaining worksheet fields retain their identities; changed cell inputs, shrinking
geometry and other authored semantic changes still invalidate the pending command.
Explicit revision expectations are transferred only after validating the original
expectation. Allocator changes caused by new reports cannot overwrite current IDs.

The coordinator supports a private publication-invalidation predicate paired with
its existing re-preparation continuation. Obsolete work is canceled through the
queue, its delivery is revoked, and preparation restarts with the same submission
identity and command budget. It does not wait for the old host promise. Predicate
failures, reentrant cancellation/disposal and late output cannot publish or leave
replacement jobs running. Independent work can decline eager invalidation.

The five original move/duplicate/create/rename/delete fixtures now preserve the
B2=25 edit, total55, current report identities/placement/name, source stamps and
result revisions. Exact latest-base history and JSON reload pass. Additional
cases cover conflicting cell writes and a move that grows the worksheet.
Atomic source-edit/result publication and command-local reuse are recorded in
these mappings instead of reproducing the old early cell publication and parallel
worker jobs. Reviewed parity is 870/871; explicit-refresh contention with a pending
automatic edit remains to be reviewed.

The session integration check exposed overly broad invalidation on independent
manual-report refresh. Eager restart now watches automatic result changes while
letting independent manual computation finish and reuse validated output. Committed
structural effects explicitly invalidate pending cell coordinates, including empty
cell targets where an inserted row could otherwise resemble harmless grid growth.

Validation: all 3,754 runtime tests (763 files), 11 focused session integration
tests, runtime/parity and session builds, repository checks, and diff checks pass.

### Complete baseline assertion mapping: explicit/automatic contention

The last async declaration now has direct evidence for both lower-level runtime
completion orders and session foreground ordering using the original East/West
sales fixture. An automatic refresh belongs to its atomic source-edit command.
A session Refresh waits for that foreground edit; a descriptor with an obsolete
revision rejects, and a fresh descriptor refreshes the edited value. Both commands
retain exact publication-order history.

At the concurrent runtime boundary, an explicit refresh that publishes first
reads the still-published source, invalidates the obsolete automatic calculation,
and lets the intact edit re-prepare. Late old output cannot overwrite the final
25/55 input/total. When the edit publishes first, the older explicit result rejects
stale. This intentionally replaces legacy cancellation-before-explicit-start and
its single publication with atomic command ownership; the ledger records these
differences instead of treating scheduler counts as identical behavior.

All 871 baseline declarations now have reviewed assertion mappings. This closes
the declaration inventory, not the rewrite. The current default main entry still
loads App/spreadsheet-store, and legacy consumers/manifests remain. The next phase
is final consumer/adapter verification, default application cutover, production
UI/worker/persistence and scale checks, then retirement with dependency evidence.

Validation: all 3,756 runtime tests (764 files), all 1,602 session tests (217 files),
both package builds, repository checks, complete-ledger verification, and diff
checks pass.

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

Increment 445 restores custom-number-format previews and adds source startup diagnostics. See the corresponding cutover-audit entry for implementation and verification evidence. Repeated reloads pass, but the original blank reload still has no established cause; overall acceptance and retirement remain open.

Increment 446 strengthens the shared XLSX differential oracle with diagnostics and byte/document ownership checks, extends remaining formula/grid/rich-text fixtures, and verifies malformed/oversized input rejection through both adapters. All 121 bridge tests, its build and repository checks pass. Exact scope and the explicit table-override diagnostic difference are recorded in the cutover audit; adapter and overall retirement gates remain open.

Increment 447 verifies five chart export-loss cases directly from matching authored legacy/replacement commands, plus imported chart defaults, multi-series Pie import and defined-name warning/rejection behavior. The 126 bridge tests, bridge build and repository checks pass. See the cutover audit for exact coverage; broader acceptance and retirement remain open.

Increment 448 applies the user's final-product scope (old-native migration is not required) and makes formula selection/cleanup resumable. Isolated 50,000-formula samples show shorter worst stalls for move/write/copy/sort with similar total duration; insert/fill remain around 720 ms. Full validation passes all builds/checks and 11,450 tests across 37 workspaces, plus 171 compiled browser cases / 2,781 assertions. The unchanged bundle budgets pass. See the cutover audit and recorded benchmark for limitations and remaining responsiveness/memory/retirement work.

Increment 449 removes unused fill table-inference coordinate collection on sheets
without tables. See the cutover audit and `fill-preparation-2026-09-12.json` for
focused validation and diagnostic evidence. Responsiveness remains incomplete;
this does not replace increment 448's full-root/compiled-release evidence.

Increment 450 adds isolated retained-memory evidence for formula workbooks and
history release. The 50,000-formula process returns near its module baseline after
two lifecycles, but the 10,000-formula residual and full session/browser memory
still require attribution. See the cutover audit and retained-memory benchmark;
this evidence does not close the memory gate.

Increment 451 replaces session's legacy read-only aliases with core's identical
contract and detaches shared format previews from legacy settings. Eight session
files lose their legacy import; 48 remain. Session tests, builds, repository checks
and unchanged bundle budgets pass. Full legacy retirement is still incomplete.

Increment 452 replaces legacy workbook re-export imports with identical public
domain definitions. Production session legacy bindings fall from 258 to 173;
46 consumer files and the engine-specific APIs remain. Tests/builds/checks pass
with unchanged production bundle size; this is partial retirement, not completion.

Increment 453 removes obsolete browser-save migration from startup and deletes the
unused legacy App entry. Current native saving/reopening and corrupt-current-save
protection remain verified. The final app suite passes 926 tests; the affected
compiled release group passes 61 cases / 498 assertions. See the cutover audit for
scope and bundle evidence. Remaining legacy consumers still require retirement.

Increment 454 migrates every original print-preview DOM scenario to the current
host with guards against loading the legacy engine/store. All 15 current print
tests pass with the app build/checks and unchanged bundle. The old shell still
references its wrapper, so shell/store retirement remains incomplete.

Increment 455 migrates the six old print-menu scenarios and fixes focus restoration
after Ctrl+P from the document body. Shared preview focus fallback is host-owned.
All 927 app tests and 62 cases in the affected compiled release group pass, along
with builds/checks/bundle limits. Legacy retirement and the performance/memory
gates remain incomplete.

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

### Increment 462 — save/reopen automatic row minima

Automatic-height minima are now immutable retained workbook results, validated and persisted in native v2 documents. Runtime-owned manual-intent handling and whole-row rebasing work without a measurement host; same-size manual adoption is durable and undoable. The renderer receives records in candidate coordinates. Native files preserve the minimum; XLSX keeps the current height and reports the minimum loss explicitly.

The new compiled browser case proves save/reload followed by shrink back to a 40-pixel manual minimum, then exact saved undo/redo with one publication/save each. All 66 release cases / 540 assertions pass, alongside full runtime (3,837), session (1,677), renderer (523), native (91), bridge (127) and app (928) tests; two additional headless batch regressions pass in the focused ten-case suite. Relevant builds and repository checks pass with 871/871 reviewed mappings. JavaScript gzip is 1,100,136 bytes; the documented ceiling is now 1,101,000. See increment 462 in the cutover audit for evidence and scope.

Next: audit minimum ownership through sheet duplication and dimension-copy/row-transfer commands, including ordered batches. Native reload is closed; legacy retirement and broader responsiveness/memory acceptance remain open. The overall rewrite goal remains active.

### Increment 463 — ordered row-minimum ownership and sheet copies

Automatic row minima now update inside dimension, whole-row splice, sheet-delete and sheet-copy operations. This replaces the end-of-command metadata scan, so ordered batches copy the current minimum and a subsequent edit affects only its intended sheet. New headless cases cover native load and exact undo/redo; renderer/session tests cover shrinking a copied sheet independently. Range-copy/move tests verify that row minima remain attached to destination dimensions, matching the explicit exclusion of row heights from selected-data captures.

Session (1,677), renderer (526), repository checks (871/871 reviewed mappings), runtime/app builds and all 66 compiled release cases / 540 assertions pass. JavaScript gzip is 1,099,920 bytes, 216 bytes below increment 462, within the unchanged ceiling. The cutover audit records the complete runtime verification and initial timeout reruns. The next retirement work is the seven remaining file/hyperlink cases on the legacy host; broader acceptance/performance/memory gates remain open.

### Increment 464 — retire legacy file/print/layout suite

The final seven file and hyperlink scenarios now use the real current app mount, native/XLSX adapters and current autosave, with guards against legacy engine/store imports. Original scenario names and semantic assertions remain. The old `Spreadsheet.files-print-layout.dom.test.tsx` is deleted and the legacy import inventory regenerated. Download names now match the header's localized untitled name, covered in English and French.

Validation passes 928 app tests / 133 files, the final focused seven-case suite, build/type checks, repository checks with 871/871 mappings, and both affected compiled groups (71 cases / 634 assertions). JavaScript gzip is 1,099,930 bytes within unchanged budgets. Six other legacy-host DOM suites remain: charts, conditional formatting, grid/data, formula/formatting, Pivot and shell/validation. Their migration and the broader acceptance/performance/memory gates remain open.


### Increment 465 — retire legacy chart suite

All 21 former chart/color scenarios now exercise the current workspace with legacy-import guards; the old chart suite is deleted. Migration restored toolbar color pickers, fixed independent chart style edits losing fields under asynchronous publication, and cleaned empty pie-category style records on reset. The editor queue preserves external stale checks and invalidates captured series indexes after source/series mutations.

Session tests pass 1,681 / 231 files and app tests pass 929 / 133 files; migrated chart and color regressions, app build/type checks, repository checks (871/871 mappings), and compiled release/chart groups (71 cases / 706 assertions) pass. Visible browser color-menu geometry was verified and its screenshot inspected. JavaScript gzip is 1,100,793 bytes within unchanged limits. See increment 465 in the cutover audit for contracts and validation scope. Five legacy-host DOM suites plus legacy package removal and broader acceptance/performance/memory work remain; the overall goal stays active.


### Increment 466 — retire legacy conditional-format suite

All 46 conditional-format scenarios now exercise the current workspace and current format readers, retaining actual canvas, rule management, localization, Pivot scope and grid-reference assertions. Legacy import guards are active and the old suite is deleted. Rule creation now inserts at highest priority atomically, passive panels avoid unrelated selection renders, and same-value selection identity plus drag publication handling preserve reference dragging through overlay updates. The formatting toolbar groups color, conditional-format, border and alignment controls.

Full runtime (3,842), session (1,683), interaction (87) and app (929) suites pass, along with runtime/app builds and repository checks (871/871 mappings). The compiled release/grid groups pass 79 cases / 600 assertions, covering one-save rule priority, exact saved history, native reopen and repeated formula-range dragging; its screenshot was inspected. JavaScript gzip is 1,101,073 bytes, a 280-byte increase; the documented total ceiling is now 1,102,000 with other limits unchanged. The cutover audit records detailed evidence. Four legacy-host DOM suites and the broader removal/acceptance/performance/memory gates remain; the goal stays active.


### Increment 467 — migrate formula editing and Go To Special acceptance

The first 28 formula/formatting scenarios now exercise the current workspace with legacy-import guards. They cover special navigation, multiline edits and focus, formula assistance and localization, names/structured references, row sizing and cross-sheet formula editing. Original scenario names remain; the 28 migrated and 70 remaining cases match the original 98-case ordered list. Current layout/minimum-height contracts are documented in the cutover audit. The old copies are removed and the import inventory refreshed; production code and bundle limits are unchanged.

The focused 28-case suite and all 929 app tests / 134 files pass, together with final TypeScript checking and repository checks (871/871 reviewed mappings). Four legacy-host suites remain, including 70 cases in formula/formatting; legacy removal and broader acceptance/performance/memory work continue. This does not close the overall goal.


### Increment 468 — restore disjoint pointer selection

Ctrl/Command cell and header clicks now add ranges, and dragging extends only the final range. Session owns range semantics and merged-cell handling; interaction preserves formula picking/format-painter modes and pending-edit ownership. Eight original pointer-selection scenarios move to a current-host suite with legacy-import guards, plus a new Command-click case. All 98 original mixed-suite scenarios remain represented exactly once; 62 remain on the legacy host.

Full session (1,685), interaction (89) and app (930) tests, package/app builds, repository checks (871/871 mappings) and unchanged bundle budgets pass. The compiled release/grid groups pass 80 cases / 604 assertions, including the exact combined formatting union and saved undo/redo; the screenshot shows A1, C3:D4, column E and row 7 selected together. JavaScript gzip is 1,101,176 bytes. Detailed scope is recorded under cutover audit increment 468. Four legacy suites and broader retirement/performance/memory acceptance remain open.

### Increment 469 — shared dimensions for whole-axis selections

Header resizing now uses session-derived whole-axis bands, preserving disjoint selection and emitting one undoable dimensions command. Unselected handles remain independent, and competing selection/workbook changes cancel stale drags. Two legacy resize cases move to the current workspace with preview and saved-history coverage; 60 mixed-suite scenarios remain. Full session (1,686), renderer (529) and app (930) tests, scoped builds, repository checks and unchanged bundle budgets pass. JavaScript gzip is 1,101,520 bytes. Auto-fit and remaining preview work are still open; this increment does not complete retirement or the overall goal. See cutover audit increment 469.

Compiled release/grid verification also passes 81 cases / 610 assertions, including preview-before-commit, exact saved dimensions, undo/redo and native reload. The selected-resize screenshot was inspected.

### Increment 470 — size badge and drag cancellation feedback

Resize previews now show the current dimension in a renderer-positioned badge constrained to the viewport. Window blur cancels resizing without a write. Three original preview/minimum-height cases move to the current host, with additional cancellation and off-viewport placement coverage; 57 cases remain in the mixed legacy suite. The final app suite passes 931 tests / 136 files, renderer 530 / 112, and compiled release/grid groups 81 cases / 611 assertions. Scoped builds, repository checks and unchanged bundle budgets pass (1,101,682 bytes JavaScript gzip). The updated badge screenshot was inspected. Auto-fit and broader retirement/acceptance remain open; see cutover audit increment 470.

### Increment 471 — restore header double-click auto-fit

The current grid now fits selected/disjoint header bands through session-owned capture, cancellation and one-step history. Renderer measures sparse formatted text with actual canvas font/padding and wrap width; app owns temporary DOM measurement. Five legacy scenarios migrate to the current resize suite, leaving 52 mixed-suite cases. Correcting hard-coded DOM mock padding also corrects four wrapping expectations; layout differences and cancellation/ownership guarantees are documented in the cutover audit.

Validation passes full session (1,691), renderer (534), app (931), scoped builds and repository checks. Compiled release/grid groups pass 82 cases / 618 assertions; the final focused browser case passes nine assertions including exact saved row and column undo/redo plus reload. The screenshot confirms text fits the resized cells. Final JavaScript gzip is 1,102,507 bytes, with an explicit 1 KB total-budget increase to 1,103,000; other limits stay unchanged. Four legacy host suites, broader legacy removal, responsiveness/memory and acceptance gates remain open.

### Increment 472 — border and merge acceptance on the current host

Fifteen original scenarios (11 borders, four merging) now run in current-workspace suites with legacy-import guards. They retain toolbar behavior, canvas geometry, hidden-edge ownership, merge anchors and selection semantics, with stronger absolute-coordinate seam checks and border undo/redo. The original names are verified exactly once, and the old copies are removed. No production changes are needed.

Focused acceptance and all 931 app tests / 138 files pass, along with final TypeScript checking, repository checks (871/871 mappings) and diff checks. The import inventory is refreshed. Thirty-seven mixed-suite cases and three other legacy host suites remain, along with broader retirement/acceptance/performance work. See cutover audit increment 472.

### Increment 473 — rapid off-grid selection and validation autofill

Grid movement now resolves off-grid targets without waiting for an animation frame and buffers pending-edit movement using interaction-owned pointer metadata. Autofill projects validation formula labels at destination coverage while retaining historical programs. The two original cases migrate to current selection acceptance, with a third pending-edit regression and exact formula/validation/history checks; 35 mixed-suite cases remain.

Full runtime (3,843), session (1,691), interaction (90), and app (932) suites pass, together with scoped builds, repository checks and unchanged bundle limits (1,102,587 bytes JavaScript gzip). Compiled release/grid groups pass 83 cases / 629 assertions, including the exact 200-cell off-grid selection and saved autofill undo/redo. The screenshot was inspected. Four legacy host suites and broader retirement/performance/memory acceptance remain open; see cutover audit increment 473.

### Increment 474 — current canvas acceptance and spill-child input presentation

Ten original canvas scenarios now run against the current workspace, leaving 25 cases in the mixed legacy suite. The spill-selection case exposed an empty formula bar for derived spill children; the runtime input reader now presents their localized values while preserving the anchor formula and leaving child inputs unauthored. Regression coverage includes booleans, formula-looking text, unchanged documents and retained snapshots.

Full runtime (3,844), session (1,691), app (932), and compiled browser (84 cases / 633 assertions) checks pass. Builds, repository checks with 871 reviewed mappings, and unchanged bundle limits pass; JavaScript gzip is 1,102,619 bytes. The localized spill-cell screenshot was inspected. The initial app run's bubble-chart timeout passed both an isolated rerun and the complete rerun. Two stale parity references from increment 473 were reviewed and refreshed. Four legacy host suites and broader retirement, responsiveness, memory and acceptance gates remain open; see cutover audit increment 474.

### Increment 475 — current text and font acceptance

Seven original formatting/layout cases now run on the current workspace, including font presets and loading, size controls, horizontal/vertical alignment, decorations and selection-independent overflow. Current form behavior is covered along with explicit size/reset semantics, undo/redo and unchanged document/history during selection. Eighteen mixed-suite cases remain.

All 30 current layout cases and the full app suite (932 tests / 138 files) pass, together with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. No production changes are required. Four legacy host suites and broader retirement, responsiveness, memory and acceptance work remain open; see cutover audit increment 475.

### Increment 476 — temporal presentation and current settings acceptance

Eleven number-format/settings scenarios now run against the current workspace, leaving seven mixed-suite cases. They exposed lost temporal provenance in grid, clipboard and filter text, plus a display-cache collision between date/time and scalar values. Session presentation now preserves those distinctions. Number-format menus also dismiss on grid pointer input, including touch. Display-language changes preserve workbook state and history.

Full session (1,693), app (932) and compiled browser (85 cases / 635 assertions) suites pass, together with scoped builds, repository checks (871/871 reviewed mappings) and unchanged bundle budgets (1,102,625 bytes JavaScript gzip). The localized-date screenshot was inspected. Four legacy host suites and broader retirement, responsiveness, memory and acceptance work remain open; see cutover audit increment 476.

### Increment 477 — mixed legacy host suite retired

The final seven clipboard, format-painter and filter scenarios now run against the current workspace with legacy-import guards and exact undo/redo checks. All 98 original scenarios are traced to current replacements, including four generated resize cases, and `Spreadsheet.formula-formatting.dom.test.tsx` is removed.

Focused acceptance and all 932 app tests / 139 files pass, along with TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No production changes are required. Three legacy host suites remain (grid-data, pivot and shell-validation), alongside broader package removal and responsiveness/memory/acceptance gates. See cutover audit increment 477.

### Increment 478 — current shell and status acceptance

Ten shell/status/menu scenarios now run against the current workspace with legacy-import guards. They cover renderer viewport ownership, status summaries and persistence, locale/number formats, zoom geometry and hit testing, responsive toolbars, keyboard focus and nested formatting commands. Browser-only preferences leave workbook data and history unchanged. Forty-eight shell-validation declarations remain.

All 932 app tests / 140 files pass, together with TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No production changes are required. Three legacy host suites and broader package retirement, responsiveness, memory and acceptance gates remain open; see cutover audit increment 478.

### Increment 479 — current named-range manager acceptance

Six named-range cases now run against the current workspace: shared entry points/history, auditing and table renaming, batch deletion, cross-sheet drafts and cancellation, unmount restoration, localized errors and generated-name inspection. Additional checks preserve the exact workbook/history during picking and verify one-step batch deletion with exact undo/redo. Forty-two shell-validation declarations remain.

All 932 app tests / 141 files pass, together with TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No production changes are required. Three legacy host suites and broader package retirement, responsiveness, memory and acceptance gates remain open; see cutover audit increment 479.

### Increment 480 — current command-entry acceptance and fill shortcut labels

Three compound formula-suggestion, fill and insert/delete scenarios now run on the current workspace. They preserve preview/editing/focus behavior, shortcut/menu/finder/dialog/context entry points, and reference relocation, with exact formula/fill undo/redo. Missing Ctrl+D/Ctrl+R labels are restored in command presentation.

All 932 app tests / 142 files, the focused compiled command-finder case (12 assertions), app build, repository checks (871/871 mappings), diff checks and unchanged bundle budgets pass. JavaScript gzip is 1,102,637 bytes. Shell-validation retains 41 cases (39 literal declarations plus two parameterized cases); three legacy host suites and broader retirement, responsiveness, memory and acceptance gates remain open. See cutover audit increment 480.

### Increment 481 — current rich deletion and clipboard completion

Three Delete Cells cases migrate to current-workspace acceptance, retaining rich cell contents, exact history, copied data, selection and blocked-command invariants. A session fix hides the old clipboard outline after successful shifts while preserving the payload and protecting a newer copy made during queued work. Both axes, rejected commands and the clipboard race have headless regression coverage.

All 1,696 session tests / 233 files, six focused command cases, session/app builds, repository checks (871/871 mappings), the focused compiled command-finder case (12 assertions), and unchanged bundle budgets pass. Total JavaScript gzip is 1,102,647 bytes. All 932 app tests / 142 files and diff checks also pass; see cutover audit increment 481. Shell-validation retains 38 cases; three legacy host suites and broader retirement, responsiveness, memory and acceptance gates remain open.

### Increment 482 — current table/PivotTable structural guard acceptance

Two original guard cases move to the current workspace, preserving whole-axis choices around tables while disabling directional shifts and every structural option inside protected PivotTable output. Additional assertions exercise disabled finder/context commands and verify exact document, history and selection preservation through cancellation and blocked clicks. Eight focused command cases and repository checks (871/871 mappings) pass with no production changes; all 932 app tests / 142 files, app TypeScript and diff checks also pass. See cutover audit 482.

Shell-validation retains 36 cases. Three legacy host suites and broader retirement, responsiveness, memory and acceptance gates remain open.

### Increment 483 — full Paste Special from the current context menu

The remaining compound Paste Special acceptance case migrates to the current workspace and exposes a missing full-dialog context entry. The current context menu now offers More paste options using session availability and an app-owned opening effect, reusing the existing dialog and localization. Arithmetic, transpose, skipped blanks, exact history, copied payload retention, cancellation and focus restoration are covered.

Nine focused command cases, all 1,697 session tests / 233 files, session/app builds, repository checks (871/871 mappings), and a new focused compiled-browser regression pass. Bundle limits remain unchanged and pass at 1,102,717 JavaScript gzip bytes. All 932 app tests / 142 files and diff checks also pass; see cutover audit 483. Shell-validation retains 35 cases; three legacy host suites and broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 484 — current Text to Columns acceptance

The original compound Text to Columns scenario now exercises the current workspace: toolbar/menu/finder entry points, quoted preview, destination validation, overwrite consent, source preservation, output selection and cancel focus. Additional checks prove drafts are read-only, invalid destinations disable Apply, and commits have one-step exact undo/redo. All ten focused command cases pass without production changes; all 932 app tests / 142 files, app TypeScript, repository checks (871/871 mappings) and diff checks also pass. See cutover audit 484. Shell-validation retains 34 cases, and broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 485 — current validation basics and checkbox selection

Three original list/checkbox/localized-message cases move to current-workspace acceptance. The migration exposes inactive checkbox clicks retaining the old selection. Session-owned completion now selects the toggled anchor with exact history while preserving later navigation during queued work. New headless coverage verifies that race and document/selection undo/redo; the compiled checkbox case now exercises an inactive cell.

All three focused validation cases, all 1,699 session tests / 233 files, session/app builds, repository checks (871/871 mappings), and the focused compiled checkbox case (16 assertions) pass. Unchanged bundle limits pass at 1,102,761 JavaScript gzip bytes. All 932 app tests / 143 files, app TypeScript and diff checks also pass; see cutover audit 485. Shell-validation retains 31 cases; broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 486 — current formula-backed validation acceptance

Two original cases move to current-workspace coverage for numeric formula operands and custom-formula validation across editor, formula-bar, paste and clear paths. Picking, source-selection restoration, anchors, reopening, French feedback and accepted/rejected writes remain covered. Additional assertions preserve the exact workbook/history during drafts and rejection and verify one-step numeric-rule undo/redo. Five current validation cases pass without production changes; the 29 remaining legacy shell cases, app TypeScript, repository checks (871/871 mappings) and diff checks also pass. See cutover audit 486. Shell-validation retains 29 cases; broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 487 — current text-length/date/time validation acceptance

Three original validation scenarios move to the current workspace, preserving calculated-text rejection/localization, temporal authoring/reopening and missing second-operand defaults. Additional checks inspect exact bounds, reopen both time operands, retain the document/history during drafts and cancellation, and verify exact two-rule undo/redo. All 34 cases across both affected DOM suites pass without production changes; app TypeScript, repository checks (871/871 mappings) and diff checks also pass. See cutover audit 487. Shell-validation retains 26 cases; broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 488 — current range/named-range validation sources

Three original cases move to current-workspace coverage for cross-sheet source picking, named-range sources, and deleted-source localization in dialogs and rejected write feedback. Fixtures use actual source-sheet row deletion. Additional checks preserve draft/rejection data and history and verify one-step exact undo/redo when replacing the source. All 34 cases across both affected DOM suites pass without production changes; app TypeScript, repository checks (871/871 mappings) and diff checks also pass. See cutover audit 488. Shell-validation retains 23 cases; broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 489 — current localized decimal validation acceptance

The final validation case from the legacy shell suite now exercises current-workspace numeric parsing, operand reopening, keyboard editing, formula-bar expressions, values-only paste and localized errors. Rejected writes preserve exact document/history and clipboard data. All 34 cases across both affected DOM suites pass without production changes; app TypeScript, repository checks (871/871 mappings) and diff checks also pass. See cutover audit 489. The current validation suite contains 12 migrated scenarios, while legacy shell-validation retains 22 non-validation cases. Broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 490 — current command entry-point consistency

Three original cases migrate to current command acceptance for menu/finder zoom identity, toolbar/finder clear-formatting equivalence and Alt+/ search/focus. Zoom preserves workbook/history, while clearing preserves cell input and has exact undo/redo; independent command results compare excluding only captured clock/random inputs. No production changes are required. All 32 affected DOM cases, app TypeScript, repository checks (871/871 mappings) and diff checks pass; see cutover audit 490. Shell-validation retains 19 cases; broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 491 — current workbook rename acceptance

Two original header-rename cases move to current shell acceptance, preserving workbook-qualified named-range formulas and rejecting worksheet-name collisions with conflicting local/global names. Successful rename has one-step exact document/header undo/redo; rejection preserves document/history and exposes the current editable error state. All 29 cases across both affected suites pass without production changes; app TypeScript, repository checks (871/871 mappings) and diff checks also pass. See cutover audit 491. Legacy shell-validation retains 17 cases, including its separate identity/persistence case. Broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 492 — current worksheet-tab accessibility acceptance

Three original sheet-tab scenarios move to the current workspace, retaining feedback, affordances, keyboard navigation, hide focus, and destructive-confirmation focus trapping. Added cancellation checks preserve document/history, and confirmed deletion has one-step exact undo/redo with restored active sheet. All 17 affected DOM cases pass without production changes; app TypeScript, repository checks (871/871 mappings) and diff checks also pass. See cutover audit 492. Legacy shell-validation retains 14 cases. Broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 493 — current worksheet visibility and color acceptance

Two original hide/unhide and tab-color cases now exercise the current workspace. Accessible focus/navigation, last-visible-sheet protection, tab order, white-color contrast and feedback remain covered. Additional assertions preserve draft state and verify exact history for visibility, applied color and cleared color. All 17 affected DOM cases pass without production changes; app TypeScript, repository checks (871/871 mappings) and diff checks also pass. See cutover audit 493. Legacy shell-validation retains 12 cases; broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 494 — current sheet move/copy/drag acceptance

Three original scenarios now exercise current-workspace reordering, duplication, Move or Copy and inactive-sheet dragging. Copied contents, order, focus trapping and feedback remain covered. Added assertions preserve active-sheet identity and drag-preview state and verify exact document history. All 17 affected DOM cases pass without production changes; app TypeScript, repository checks (871/871 mappings) and diff checks also pass. See cutover audit 494. Legacy shell-validation retains nine cases; broader retirement/acceptance/responsiveness/memory gates remain open.

### Increment 495 — current formula-bar and inspector controls

Three original shell scenarios now exercise current formula-bar expansion, explicit Accept/Cancel controls, inspector collapse and chart Setup/Customize tabs. Added checks preserve presentation-only state and verify canceled drafts plus exact accepted-edit undo/redo. All 21 affected DOM cases pass without production changes; app TypeScript, repository checks (871/871 mappings) and diff checks also pass. See cutover audit 495. Legacy shell-validation retains six cases; broader retirement/acceptance/responsiveness/memory gates remain open.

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
