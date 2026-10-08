# PivotTables Roadmap

Updated: 2026-08-01

Status: Milestones 0-6 complete; Milestone 7 not started

## Scope

This roadmap describes the path from no PivotTable support to an Excel-parity-oriented PivotTable platform in `msheet`.

The near-term goal is not to reproduce Power Pivot, OLAP, every Excel layout option, and PivotCharts in one pass. The goal is to establish the correct durable model for a PivotTable as a stateful workbook report, ship a useful single-source PivotTable workflow, and then add Excel's analysis and presentation depth in independently testable milestones.

A PivotTable is not a normal cell range and is not a dynamic-array formula. It is a durable report definition over a source, plus a derived result that occupies a protected generated worksheet region.

The central Excel authoring model is:

- Choose a tabular source.
- Place fields into Filters, Columns, Rows, and Values.
- Configure base aggregations such as Sum, Count, and Average.
- Filter, sort, group, expand, collapse, and refresh the result.
- Configure report layout, subtotals, grand totals, number formats, and styles.
- Optionally connect slicers, timelines, formulas, and PivotCharts.

## Roadmap Rules

Use these rules to keep implementation sequencing on the rails:

1. Do not begin multi-table, external-data, PivotChart, or slicer work before the single-source PivotTable model is durable and tested.
2. Do not let React or the app store derive pivot fields, aggregation results, result-cell meaning, filters, or placement.
3. Do not persist a PivotTable as a set of ordinary worksheet cells.
4. Do not couple the aggregation kernel to a particular visual layout.
5. Do not add `GETPIVOTDATA` until PivotTable identity and semantic result coordinates are stable.
6. Do not treat `PIVOTBY` as the implementation of PivotTables. It is a separate formula feature that may later reuse the aggregation kernel.
7. A milestone is complete only when its exit criteria and layer-appropriate tests pass.
8. Any exception to this sequence should be recorded in this document with the reason and the replacement invariant.

## Product Boundary

Keep these related features distinct:

- **PivotTable**: durable workbook object with field layout, refresh state, protected generated output, and interactive analysis.
- **`PIVOTBY` and `GROUPBY`**: dynamic-array formulas that spill computed results and have no field-list or report-object lifecycle.
- **`GETPIVOTDATA`**: formula integration that addresses a value by PivotTable identity and semantic field/item coordinates.
- **PivotChart**: chart source bound to a PivotTable result and field state.
- **Slicer and timeline**: floating sheet objects that dispatch filters to one or more compatible PivotTables.
- **Data Model / Power Pivot**: multi-table relationships, model measures, external connections, and OLAP-like semantics.

The first complete PivotTable should not depend on any of the adjacent features above.

## Architecture Invariants

### The definition is durable; the result is derived

Persist the source descriptor, field identities, axes, measures, filters, sort, layout, style, refresh configuration, and destination. Derive the displayed result from that definition.

For local workbook sources, the first version may rederive result and cache data when loading rather than serializing a full copy of source records. Keep the source/cache abstraction explicit so shared and external caches can be added later without changing PivotTable identity.

### The result is a protected generated region

Pivot output must:

- Participate in workbook cell-value resolution so formulas such as `=B7` can reference displayed pivot values.
- Expose semantic roles such as field header, item, subtotal, grand total, measure header, and value.
- Reject direct cell edits without destroying the PivotTable.
- Grow and shrink atomically during refresh or field changes.
- Detect collisions before replacing the previous valid result.
- Trigger dependent formula recalculation when its result version changes.
- Remain distinguishable from dynamic-array spill cells.

Existing spill collision and dependency behavior is a useful precedent, but PivotTables need their own object identity and region metadata.

### Stable ids are separate from labels

Commands and persisted definitions must refer to pivot, source, field, and measure ids rather than presentation labels.

- A table-backed field should follow its stable table-column id.
- A range-backed field needs a persisted field id independent of the current header text.
- Renaming a source header should update the display name without silently creating a different field when the source column is otherwise continuous.
- Duplicate and blank headers require deterministic normalization and validation.

### Refresh is atomic

A refresh computes and validates the next result before committing it.

- On success, replace the result and increment its version.
- On source or schema failure, keep the previous valid result and expose a structured error.
- On destination collision, keep the previous valid result and expose the blocking range.
- Never partially write a new PivotTable result.

Manual refresh is sufficient for the first user-facing version. Automatic refresh can be added later as a per-source policy.

### Semantic computation is layout-independent

The aggregation result should describe member trees, measures, totals, and semantic intersections before compact, outline, or tabular layout is applied. This prevents report layout from becoming part of aggregation correctness.

### Localization boundaries remain intact

- `locale` may affect source date/number interpretation, comparison, sorting, grouping, and formatting semantics.
- `functionLanguage` affects formula vocabulary, including future formula integrations.
- `displayLanguage` affects only app labels such as field-list and dialog text.

Do not push `displayLanguage` into workbook, session, renderer, or persistence.

## Target Architecture

- `packages/workbook`
  - Own durable PivotTable definitions, source descriptors, source/cache state, aggregation, filters, grouping, sort, refresh, result versions, generated regions, persistence, formula-visible values, and structural edit behavior.
  - Start the pure pivot domain under a focused workbook module. Extract a separate headless package only if reuse by `PIVOTBY`, external execution, or independent versioning makes the boundary valuable.

- `packages/session`
  - Own active PivotTable state, pivot selection meaning, field-list and dialog read models, command availability, PivotTable commands, and undo/redo integration.
  - Expose command descriptors for spreadsheet mutations rather than callbacks embedded in read models.

- `packages/interaction`
  - Convert pivot header, value, keyboard, pointer, expand/collapse, and filter-menu intents into session commands.
  - Remain independent of DOM nodes and React events.

- `packages/renderer`
  - Own result placement, viewport visibility, grid geometry, semantic pivot cell view models, hit testing, expand/collapse glyph placement, filter anchors, selection outlines, and generated-region painting.
  - React should not recalculate pivot cell geometry or semantic cell roles.

- `apps/msheet`
  - Own the Insert PivotTable flow, field-list React presentation, drag-and-drop mechanics, dialogs, DOM focus, pointer capture, transient drafts, and localized labels.
  - Render session and renderer models mechanically.

- `packages/core`
  - Contain only package-neutral pivot ids and descriptors that genuinely need to cross package boundaries.
  - Do not move aggregation behavior into `core`.

## Concept Map

```mermaid
flowchart TD
  A["Range or table source"] --> B["Pivot source descriptor"]
  B --> C["Resolved schema and source snapshot"]
  C --> D["PivotTable definition"]
  D --> E["Filter and group"]
  E --> F["Aggregate member trees"]
  F --> G["Totals and value transforms"]
  G --> H["Semantic pivot result"]
  H --> I["Workbook generated region"]
  I --> J["Renderer pivot view model"]
  J --> K["Canvas and DOM hosts"]
  L["Field-list read model"] --> K
  K --> M["Semantic commands and intents"]
  M --> D
  I --> N["Formula cell-value resolution"]
```

## Model Direction

The exact types should emerge through tests, but the durable shape should remain close to:

```ts
interface PivotTableDefinition {
  id: PivotTableId;
  name: string;
  sourceId: PivotSourceId;
  sheetId: string;
  anchor: CellCoord;
  rowFields: PivotFieldPlacement[];
  columnFields: PivotFieldPlacement[];
  reportFilters: PivotReportFilter[];
  measures: PivotMeasure[];
  sort: PivotSortRule[];
  layout: PivotLayoutOptions;
  style: PivotStyleOptions;
  refreshPolicy: PivotRefreshPolicy;
}

interface PivotMeasure {
  id: PivotMeasureId;
  sourceFieldId: PivotFieldId;
  caption: string;
  summarizeBy: PivotAggregation;
  valueCalculation?: PivotValueCalculation;
  numberFormat?: string;
}
```

The derived result should retain meaning rather than flatten immediately to cell values:

```ts
interface PivotResult {
  pivotTableId: PivotTableId;
  version: number;
  rowTree: PivotMemberNode[];
  columnTree: PivotMemberNode[];
  measures: PivotResultMeasure[];
  intersections: PivotValueIntersection[];
  grandTotals: PivotGrandTotals;
  sourceRevision: number;
}

interface PivotResultCell {
  value: CellValue;
  role:
    | "fieldHeader"
    | "member"
    | "measureHeader"
    | "value"
    | "subtotal"
    | "grandTotal";
  coordinates?: PivotSemanticCoordinates;
}
```

`PivotSemanticCoordinates` should be sufficient for selection meaning, drill-through, PivotCharts, and eventual `GETPIVOTDATA` without reverse-engineering labels from rendered cells.

## Aggregation Semantics

The computation pipeline should have explicit stages:

1. Resolve the source and schema.
2. Normalize source values without losing spreadsheet value types or errors.
3. Apply report and item filters that operate before aggregation.
4. Derive grouped field values.
5. Build ordered row and column member trees.
6. Aggregate each row × column × measure intersection.
7. Calculate subtotals and grand totals.
8. Apply post-aggregation value transforms such as percentages and running totals.
9. Apply value-dependent sort, value filters, and Top N at their defined stage.
10. Produce the semantic result.
11. Apply compact, outline, or tabular report layout.
12. Validate and commit the generated region atomically.

Tests must pin down the ordering of these stages. Filters, totals, value transforms, and sorting are not interchangeable operations.

Initial source-value rules must cover:

- Numbers, strings, booleans, dates, blanks, and errors.
- Numeric aggregation with blanks and mixed types.
- `Count` versus `Count Numbers`.
- Stable equality and ordering for grouping keys.
- Duplicate displayed labels backed by distinct typed values.
- Source formulas and recalculated source values.
- Filtered and hidden source rows, with an explicit policy rather than accidental renderer behavior.

## Milestone 0: Headless Pivot Kernel

Status: Complete

Implemented in Slice 0A on 2026-07-28:

- Added workbook-owned pivot field, record, definition, measure, member-tree, semantic-coordinate, result-cell, and structured-error contracts.
- Added a deterministic in-memory row × column aggregation kernel.
- Added nested row and column member paths with typed, stable member identities.
- Added `SUM`, row grand totals, column grand totals, and the overall grand total.
- Preserved the distinction between an empty intersection and a numeric zero.
- Attached row members, column members, and measure identity to every aggregate result.
- Added focused coverage for the reference Region × Product scenario, nested paths, mixed-type member identities, ignored nonnumeric measures, empty intersections, and invalid definitions.

Implemented in Slice 0B on 2026-07-28:

- Generalized the definition and result contracts to preserve multiple ordered measures.
- Added no-axis, row-only, column-only, and row × column result shapes without duplicate total accumulation.
- Added Count, Count Numbers, Average, Min, and Max alongside Sum.
- Defined Count as the number of nonblank values and Count Numbers as the number of numeric values.
- Kept missing intersections empty while returning zero for existing groups when Sum, Count, or Count Numbers has no contributing values.
- Added per-result source-record, nonblank-value, and numeric-value counts.
- Added validation for missing, duplicate, unknown, and unsupported measure definitions.
- Expanded focused coverage to ten pivot-kernel tests, including every initial shape and aggregation.

Implemented in Slice 0C on 2026-07-28:

- Added stable item-filter ids with typed include and exclude sets.
- Combined filters with AND semantics and applied them before member-tree construction and aggregation.
- Added total-source-row and included-row counts to the semantic result.
- Reused typed member identity for filter matching, including blanks, numbers, strings, booleans, and spreadsheet error types.
- Pinned spreadsheet date values to their numeric serial identity until calendar grouping is introduced in Milestone 4.
- Added deterministic empty include/exclude behavior and validation for duplicate or unknown filter definitions.
- Expanded focused coverage to thirteen pivot-kernel tests and completed the initial mixed-value fixture matrix.

Milestone 0 intentionally defers:

- Label filters, value filters, and Top N to Milestone 3.
- Calendar and numeric interval grouping to Milestone 4.
- Worksheet range/table source adapters, persistence, and generated regions to Milestone 1.

Build a pure, deterministic aggregation kernel before persistence or UI work.

Deliverables:

- Define pivot ids, source field descriptors, field placements, measures, filters, member nodes, semantic coordinates, and result types.
- Resolve a rectangular in-memory record source into stable typed fields.
- Support row and column member trees.
- Support no-axis, row-only, column-only, and row × column results.
- Support Sum, Count, Count Numbers, Average, Min, and Max.
- Support multiple measures in the result contract even if the first UI exposes only one.
- Support grand totals.
- Define deterministic default ordering and blank/error handling.
- Produce semantic result cells independently of worksheet layout.
- Add fixtures for mixed types, blanks, errors, dates, duplicate labels, and multiple measures.

Non-goals:

- Workbook persistence
- Generated worksheet placement
- Field-list UI
- Subtotals
- Grouping
- Value transforms
- Shared caches

Exit criteria:

- The same source and definition always produce the same semantic result.
- The kernel has no DOM, React, Zustand, renderer, or browser dependency.
- Workbook package tests cover all initial aggregation and type rules.
- The result contract can answer the source field/item coordinates behind every aggregate value.

## Milestone 1: Durable PivotTable and Generated Region

Status: Complete

Implemented in Slice 1A on 2026-07-28:

- Added stable range and table PivotSource descriptors.
- Added range-source field ids that remain stable when header labels change.
- Reused stable table-column ids and current table metadata names for table sources.
- Added a workbook source resolver that produces the kernel's existing field and record contracts.
- Read computed cell values while preserving physical source-row and source-column mappings.
- Excluded range/table headers and table total rows from source records.
- Included manually hidden and filter-hidden source rows by explicit policy.
- Supported headerless tables through their durable table-column metadata.
- Added structured errors for missing sheets/tables, invalid ranges, field-count mismatches, empty/duplicate range headers, and malformed table metadata.
- Added five focused source-adapter tests, including direct execution through the pivot kernel.

Implemented in Slice 1B on 2026-07-28:

- Added durable workbook document state for shared pivot source descriptors and PivotTable report definitions.
- Added workbook-owned source and report CRUD APIs with case-insensitive PivotTable name uniqueness and guarded source deletion.
- Added monotonically increasing source and result revisions to each report.
- Added manual refresh and atomic definition updates that compute the full next semantic result before committing.
- Preserved the previous successful result, definition, and revisions when source resolution or aggregation fails.
- Added structured refresh errors that retain the source/computation detail code and clear on the next successful refresh.
- Made a shared source-descriptor update refresh every dependent PivotTable in one document transaction.
- Persisted definitions and revisions while keeping semantic results as a derived workbook-owned runtime cache.
- Rederived local-source results during workbook load and document snapshot restoration without incrementing revisions.
- Added focused lifecycle coverage for refresh, failure recovery, shared-source updates, persistence/reload, snapshots, naming, and deletion.

Implemented in Slice 1C on 2026-07-28:

- Added a deterministic tabular layout over semantic pivot results without coupling aggregation to worksheet placement.
- Added semantic layout cells for row/column field headers, repeated tabular members, measure headers, values, blanks, and grand totals.
- Supported nested axes, multiple ordered measures, row-only, column-only, and no-axis report footprints.
- Added durable destination sheet/anchor properties and derived inclusive generated-region metadata.
- Made create, move, refresh, definition updates, and shared-source updates preflight the full next footprint before committing.
- Added structured collision regions for source overlap, ordinary cells, merged cells, dynamic-array spills, tables, other PivotTables, and grid overflow.
- Preserved the previous result, definition, destination, footprint, and revisions after an unsuccessful placement or resize.
- Validated proposed regions against one another during shared-source refresh so the batch remains atomic.
- Persisted destinations and rederived layouts/regions on load and snapshot restoration.
- Kept generated layout cells out of ordinary worksheet cell storage pending formula-visible value and edit-protection integration.

Implemented in Slice 1D on 2026-07-28:

- Added a workbook-level virtual-cell provider that resolves generated PivotTable cells without inserting them into worksheet cell storage.
- Made normal scalar and range formula references consume generated labels and values.
- Recalculated formula dependents after create, refresh, definition changes, shared-source refreshes, moves, removals, reloads, and snapshot restoration.
- Made dynamic-array projection treat every generated-region coordinate, including semantic blanks, as a spill blocker.
- Added structured `protectedPivotTableRegion` failures for direct input, clear, delete, bulk-write, and formatting APIs.
- Preflighted multi-cell writes atomically so a batch that touches one protected pivot cell commits nothing.
- Preserved pre-existing format-only cells beneath virtual pivot values while rejecting later direct formatting changes.
- Verified that generated values remain absent from persisted worksheet cells across refresh and reload.
- Expanded the focused workbook suite to 329 passing tests, including formula invalidation, move/removal behavior, spill protection, atomic write rejection, and reload rederivation.

Implemented in Slice 1E on 2026-07-28:

- Added one workbook-owned generated-region intersection preflight for non-cell mutations.
- Made merge preflight return the explicit package-neutral `protected-region` reason before any merge metadata or cells change.
- Rejected table creation, manual resize, and total-row expansion when the next table footprint intersects a PivotTable.
- Prevented table auto-expansion from engulfing a PivotTable when an otherwise safe adjacent cell edit would expand the table across the generated region.
- Guarded table duplicate removal plus value/color range and table sorts against generated-region intersections.
- Rejected shared border-edge patches whose owning cell belongs to a generated PivotTable region.
- Preserved existing command result contracts: merge commands return their reason, table commands return `null`, sort commands return `false`, and protected cell/border writes return their structured error.
- Added atomic rejection coverage proving PivotTable values, ordinary cells, table bounds, merges, and borders remain unchanged.
- Expanded the focused workbook suite to 331 passing tests and retained all 46 core tests.

Implemented in Slice 1F on 2026-07-28:

- Added workbook-owned row and column structural-edit preflight for generated PivotTable regions.
- Made insertions at or before a generated region move the complete report while rejecting insertions that would split it.
- Rejected row or column deletion that intersects a generated region and insertions that would push any part of it beyond the fixed grid.
- Transformed durable PivotTable anchors and runtime generated regions without changing source or result revisions.
- Kept formula references aligned with moved virtual PivotTable values.
- Transformed range-source coordinates through row and column edits while retaining surviving stable field ids and allocating deterministic ids for inserted source columns.
- Kept table-backed PivotSources attached to stable table and table-column ids as their tables move.
- Rejected complete deletion of a live range or table source and removal of fields used by live report definitions while allowing safe partial source edits; retained the previous manual-refresh result until the next refresh.
- Made sheet renames identity-safe, rejected deletion of a source sheet used by a surviving PivotTable, and removed destination-owned PivotTables when their sheet is deleted.
- Restored definitions, sources, destinations, and rederived results through document snapshots.
- Routed session structural commands through result-aware history so successful edits undo/redo and rejected edits create no history entry.
- Expanded the focused workbook suite to 335 passing tests and the session suite to 313 passing tests.

Implemented in Slice 1G on 2026-07-28:

- Routed session effective-cell and grid read models through the workbook's resolved cell API so renderer consumers receive virtual PivotTable labels, values, semantic blanks, stored formats, and conditional-format overlays.
- Added structured `dependencyCycle` preflight for PivotTable create, refresh, definition update, shared-source update, snapshot restore, and reload.
- Defined the initial dependency policy explicitly: a PivotTable source formula may not depend directly or transitively on any active or proposed PivotTable output.
- Preserved the previous valid result and revisions when a refresh is rejected for a dependency cycle, preventing iterative stale-result drift.
- Allowed relocation to exclude the moving report's old region from dependency preflight, so moving away can break a cycle non-destructively while the proposed destination and every other active PivotTable remain checked.
- Rebuilt persisted reports in two deterministic phases and activated them in sheet/anchor/id order.
- Quarantined reload-time placement losers by retaining their semantic result and layout but clearing the active generated region, so overlapping reports no longer compete through map iteration order and can still be moved to recover.
- Moved durable source revision ownership from each report to the shared PivotSource.
- Made refresh and source-descriptor updates advance the shared source revision, kept definition-only changes from advancing it, and stamped each runtime result with the source revision it consumed so stale dependent reports are observable.
- Added migration that promotes legacy per-report source revisions onto their shared source and strips the obsolete report property on the next document clone.
- Expanded the focused workbook suite to 338 passing tests and retained all 313 session tests.
- Extracted workbook-internal PivotTable lifecycle and runtime-result ownership from `SpreadsheetEngine` into a `PivotTableOrchestrator`, with focused dependency-cycle and placement-validation collaborators; the engine now remains the public façade and workbook integration boundary. Structural-edit result state crosses that boundary as cloned snapshots on both ingress and egress.
- Added direct collaborator contract coverage for active-region dependency exclusion and deterministic placement precedence across source, merge, table, active/proposed PivotTable, spill, and cell blockers.
- Added a deterministic 40,040-layout-cell structural-edit benchmark that times row insertion at the generated-region boundary while restoring the fixture outside each measured iteration.

Turn the kernel into a workbook-native report object.

Deliverables:

- Add range and table PivotTable source descriptors.
- Add durable PivotTable definitions to workbook document state.
- Add create, update, move, refresh, rename, and delete workbook commands.
- Add source schema validation and stable range-field ids.
- Add source and result revisions plus structured refresh errors.
- Implement a tabular first layout over the semantic result.
- Add a protected generated region with semantic cell metadata.
- Make generated values visible to normal formula references.
- Recalculate dependents when a committed pivot result changes.
- Detect destination collisions before create, move, field change, or refresh.
- Preserve the previous valid result when refresh fails.
- Define behavior for row/column insertion, deletion, source movement, source deletion, sheet rename, sheet deletion, and destination movement.
- Reject a source that overlaps its own generated result.
- Persist definitions and rederive local-source results on load.
- Integrate workbook undo/redo boundaries without storing transient partial computations.

Collision policy for this milestone:

- Never overwrite ordinary cells, merged cells, dynamic-array spills, tables, or another PivotTable.
- Return a structured blocking-region error.
- Keep the previous PivotTable result intact on an unsuccessful resize or refresh.

Non-goals:

- Compact and outline layouts
- Automatic refresh
- Field-list UI
- Pivot source based on another PivotTable
- Cross-workbook sources

Exit criteria:

- A headless test can create, persist, reload, refresh, move, and delete a PivotTable.
- Normal formulas can reference generated pivot cells and recalculate after refresh.
- Direct edits inside a generated region are rejected without corrupting the report.
- Structural edits and collisions have explicit, tested outcomes.

## Milestone 2: First User-Facing PivotTable

Status: Complete

Implemented in Slice 2A on 2026-07-28:

- Added a cloned workbook semantic query for generated PivotTable cells, including report identity, cell role, field/measure ids, semantic coordinates, and generated-region metadata.
- Added a session-owned PivotTable facet that resolves the current table or range source, validates its schema, profiles source fields, and owns initial placement heuristics.
- Defaulted numeric fields to Sum measures in Values and nonnumeric fields to Rows, with a Count fallback for all-text sources.
- Added one undoable create command that allocates a durable source, creates the report on a new sheet, activates the report anchor, and compensates fully when creation or placement fails.
- Added active PivotTable selection meaning and a read-only field-list read model with available fields plus Filters, Columns, Rows, and Values areas.
- Added a thin Insert PivotTable dialog and contextual field-list panel whose React components render session models without deriving source fields or placements.
- Added focused range-source, table-source, heuristic, generated-cell, failure-cleanup, undo/redo, DOM, and Bun.WebView coverage.

Implemented in Slice 2B on 2026-07-28:

- Added serializable session commands to add, remove, reorder, and move fields between Filters, Columns, Rows, and Values.
- Added value-aggregation commands for Sum, Count, Count Numbers, Average, Minimum, and Maximum, including regenerated default measure captions.
- Embedded valid add, move, reorder, remove, and aggregation command descriptors in the field-list read model so React does not derive PivotTable mutation rules.
- Protected the last remaining measure, rejected stale or duplicate placements, retained the previous report on workbook preflight failure, and recorded only successful mutations in session history.
- Made the contextual field-list panel interactive with localized controls and transient app-side error presentation.
- Added focused session, DOM, and Bun.WebView coverage for field-layout changes, aggregation, report updates, and undo/redo.

Implemented in Slice 2C on 2026-07-28:

- Added a session-owned filter read model with stable member identities, display labels, occurrence counts, selected-member state, and apply/clear command descriptors.
- Added undoable commands to apply or clear PivotTable member filters while rejecting empty, stale, or unknown member selections.
- Canonicalized the all-members-selected state to an inactive filter and preserved workbook-owned filter evaluation and report regeneration.
- Added an Excel-style searchable checkbox menu with select-all, member counts, clear/cancel/apply controls, and a visible active-filter indicator.
- Kept search, open-menu state, and draft checkbox selection app-side while leaving filter meaning and mutations in the session.
- Added focused session, DOM, and Bun.WebView coverage for member selection, filtering, clearing, report updates, and undo/redo.

Implemented in Slice 2D on 2026-07-29:

- Added session-owned contextual Refresh and Delete command descriptors to the active PivotTable field-list read model.
- Added manual Refresh over the workbook's atomic refresh primitive, preserving the prior report and surfacing a panel error when recomputation or placement fails.
- Kept Refresh out of the undo stack because it recomputes derived output rather than changing authoring state.
- Added undoable Delete with cleanup of an unshared PivotTable source and full restoration on undo.
- Added a compact localized header menu with refresh, confirmed deletion, outside-click dismissal, and Escape handling.
- Added focused session, DOM, and Bun.WebView coverage for stale results, successful and failed refresh, deletion, source cleanup, undo, and redo.

Implemented in Slice 2E on 2026-07-29:

- Added a shared session destination contract with workbook-ordered worksheet options and session-owned A1 anchor parsing, sheet lookup, and grid-bound validation.
- Extended creation to place PivotTables at explicit existing-sheet anchors without adding or removing the destination worksheet during undo and redo.
- Added a contextual Move PivotTable command that retains computed results, activates the new report anchor, skips no-op history, and records successful moves as one undoable document change.
- Preserved the prior placement when collision, source overlap, missing-sheet, or bounds preflight rejects a create or move; failed operations do not enter history.
- Added compact localized destination controls to the Create dialog plus a Move PivotTable entry and focused move dialog in the header action menu.
- Added focused session, DOM, and Bun.WebView coverage for existing-sheet creation, cross-sheet movement, validation, collision retention, and undo/redo.

Implemented in Slice 2F on 2026-07-29:

- Added an undoable session command for custom value-field captions with whitespace normalization, a 255-character limit, stale-measure rejection, and no-op history suppression.
- Preserved custom captions when aggregation changes while continuing to regenerate untouched default captions such as Sum of Sales to Average of Sales.
- Embedded caption command descriptors in Values-area items so React does not derive measure mutation semantics.
- Added a compact localized Value Field Settings dialog, opened from a right-side gear that appears on hover or keyboard focus.
- Regenerated report headers immediately after caption changes and retained workbook preflight failure handling through the existing definition-update command path.
- Added focused session, DOM, and Bun.WebView coverage for validation, custom/default caption behavior, report output, and undo/redo.

Implemented in Slice 2G on 2026-07-29:

- Added a session-owned Change Data Source command descriptor with worksheet and A1-range inputs, grid-bound validation, schema resolution, and no-op history suppression.
- Rebased changed range fields onto existing durable field ids by matching unique header names, so reordered columns preserve row, column, filter, measure, aggregation, and custom-caption meaning.
- Routed compatible source changes through the workbook's atomic shared-source update and recorded the successful source/report update as one undoable document change.
- Retained the previous source, generated report, and history when the proposed range is invalid, empty, missing required fields, colliding, cyclic, or otherwise fails workbook recomputation.
- Preserved table-backed source semantics when its displayed worksheet range is submitted unchanged, while allowing an explicit changed range to become the report's durable range source.
- Added a compact localized Change PivotTable Data Source dialog to the contextual action menu.
- Added focused session, DOM, and Bun.WebView coverage for validation, reordered columns, stable field identity, report regeneration, failure retention, no-op behavior, undo, and redo.

Implemented in Slice 2H on 2026-07-29:

- Extended session add and cross-area move commands with validated exact target indexes, while keeping existing descriptor-driven select controls backward compatible.
- Applied every add, move, or reorder drop as one definition update and one undoable history entry, with workbook recomputation and preflight remaining authoritative.
- Added app-owned pointer drag state with dedicated handles for available and placed fields, exact insertion indicators, a floating drag preview, Escape/cancel cleanup, and visible invalid-target feedback.
- Derived valid drop areas from session-provided add and move command descriptors, so React owns pointer geometry without duplicating PivotTable placement rules.
- Preserved the compact select, arrow, and remove controls as keyboard-accessible fallbacks.
- Added focused session, DOM, and Bun.WebView coverage for indexed insertion, cross-area movement, same-area reordering, available-field placement, last-measure rejection, undo, and real-browser pointer events.

Implemented in Slice 2I on 2026-07-29:

- Added a session-owned active PivotTable grid-overlay read model with generated-region bounds, semantic generated-cell roles, row/column/measure header coordinates, and report-filter identities.
- Added renderer-owned semantic cell view models and viewport-clipped generated-region outlines that split cleanly across frozen panes without painting internal seams.
- Added renderer-positioned field-header and report-filter anchors, with React rendering their geometry mechanically.
- Routed field-header affordances through the existing interaction controller so they select the corresponding generated cell and update PivotTable context.
- Added direct grid filter-menu invocation using the existing session-owned member/filter commands, including active-filter state on the grid anchor.
- Added focused session, renderer, DOM, and Bun.WebView coverage for semantic models, scrolling, frozen panes, header selection, filter invocation, and real-browser placement.

Implemented in Slice 2J on 2026-07-29:

- Added workbook-owned source-field kinds so date, date-time, and time cells retain their temporal semantics even though their computed values use numeric serials.
- Kept placement heuristics and locale-aware filter-member labels in session, carried temporal metadata into generated member cells, and added a distinct Date field badge in the app.
- Added an explicit workbook semantic `Grand Total` label for row and column total-label cells without pushing app `displayLanguage` into workbook.
- Made filter commands return their typed result to both field-list and grid menus; rejected report expansion now keeps the menu open and displays localized feedback.
- Added viewport-window parameters to the session grid-overlay query and changed its dense-layout access to allocate and traverse only requested pane intersections.
- Restored persisted PivotTable sources and definitions through the app local-storage loader.
- Added the complete Date/Region/Product/Units/Sales acceptance scenario to the Bun.WebView smoke suite, including Average Sales, a second measure, date filtering, refresh, ordinary formula reference, field-layout undo/redo, and save/reload.

Implemented in Slice 2K on 2026-07-29:

- Added explicit interaction intents for opening and closing PivotTable grid filter menus.
- Moved the active grid filter-menu target and its complete semantic read model into session, including stale-target cleanup when PivotTable context changes.
- Removed the grid overlay's join against the field-list model; React now reports renderer-owned filter identities through interaction and owns only DOM anchor geometry, focus, and menu rendering.
- Split PivotTable filter and grid-overlay derivation out of the session facet into focused read-model modules.
- Split field-area rendering and drag/drop geometry out of the field-list panel without changing command ownership or behavior.
- Added session, interaction, DOM, and real-browser coverage for the new intent path.

Implemented in Slice 2L on 2026-07-29:

- Added a shared display-format semantic query that distinguishes date, time, and date-time patterns using the selected compiled format section.
- Made Pivot source profiling use that semantic format as a conservative fallback for numeric formula results, preserving calculated date columns as nonnumeric fields with formatted filter members.
- Cached cloned source-field schema alongside each workbook Pivot result and retained it across successful refreshes, placement changes, failures, runtime snapshots, and restore.
- Removed full Pivot source resolution from grid-overlay reads; field labels now come from the cached result schema without materializing source records during renderer updates.
- Extended workbook, session, and Bun.WebView acceptance coverage to use formula-backed Date values and guard the overlay path against `resolvePivotSource()` calls.

Slices 2A through 2L cover the complete first authoring loop over local worksheet data, including pointer and keyboard field placement plus renderer-owned grid affordances.

Ship the first complete authoring loop over local worksheet data.

Deliverables:

- Add Insert > PivotTable from a selected range or table.
- Support placement on a new sheet or at a valid anchor on an existing sheet.
- Add a session-owned PivotTable field-list read model.
- Add field-list areas for Filters, Columns, Rows, and Values.
- Add semantic commands to add, remove, reorder, and move fields between areas.
- Add measure aggregation and caption commands.
- Apply initial field-placement heuristics:
  - Numeric fields default to Values.
  - Nonnumeric fields default to Rows.
  - Heuristics are session behavior, not React behavior.
- Add active PivotTable selection and contextual command availability.
- Add renderer view models for pivot cells, field headers, generated-region outlines, and filter anchors.
- Add interaction intents for selecting PivotTable cells and invoking field menus.
- Add manual Refresh, Change Data Source, Move PivotTable, and Delete PivotTable commands.
- Integrate all mutations with session undo/redo.
- Keep field-list drag/drop mechanics and transient UI state in the app.

Reference acceptance scenario:

1. Start with a source containing Date, Region, Product, Units, and Sales.
2. Create a PivotTable on a new sheet.
3. Place Region in Rows, Product in Columns, and Sales in Values.
4. Change Sales from Sum to Average.
5. Add Units as a second measure.
6. Place Date in Filters and select a subset.
7. Change source values and manually refresh.
8. Reference one generated value from an ordinary formula.
9. Undo and redo a field-layout change.
10. Save and reload without losing the PivotTable definition.

Non-goals:

- Label filters, value filters, and Top N
- Date grouping
- Expand/collapse
- Slicers
- PivotCharts
- Calculated fields
- `GETPIVOTDATA`

Exit criteria:

- The reference acceptance scenario passes in a real-browser smoke test.
- React does not derive source fields, aggregations, pivot coordinates, or grid placement.
- Workbook, session, interaction, renderer, and app tests pass for their respective responsibilities.

## Milestone 3: Everyday Excel Analysis

Status: Complete

Implemented in Slice 3A on 2026-07-29:

- Added durable per-axis-field sort rules for label and aggregate-value order, with stable field and measure ids and explicit ascending or descending direction.
- Applied item filters before value sorting and sorted every nested sibling group within its semantic parent scope.
- Added lightweight row and column prefix aggregates so sorting outer hierarchy members by Sum, Count, Count Numbers, Average, Min, or Max uses the mathematically correct source-level aggregate.
- Reused workbook locale and typed spreadsheet values for deterministic label comparison, kept blanks last, retained source order as the stable tie-breaker, and preserved member ids and semantic coordinates.
- Persisted and cloned sort rules, rederived sorted results on reload, and kept definition updates on the existing atomic refresh and placement path.
- Added session-owned sort command descriptors and read models, undo/redo integration, stale target validation, no-op suppression, and automatic cleanup when a sorted axis field or selected measure is removed.
- Added localized field-panel sort controls that mechanically render session options for row and column fields.
- Added focused workbook, session, DOM, and Bun.WebView coverage for label sorting, selected-measure value sorting, nested parent scopes, filtering stage order, persistence, undo/redo, and real-browser interaction.

Implemented in Slice 3B on 2026-07-29:

- Added durable per-axis-field label filters with Equals, Does Not Equal, Begins With, Ends With, Contains, and Does Not Contain operators.
- Applied label filters before member-tree construction, aggregation, and Slice 3A sorting, with case-insensitive locale-aware text matching and AND composition with item filters.
- Kept report/item filters and axis label filters as distinct durable definitions so label filters do not appear in the Filters area or the grid checkbox menu.
- Added session-owned label-filter read models and apply/clear command descriptors, input validation, no-op suppression, undo/redo, and automatic cleanup when a field leaves both axes.
- Preserved label filters while moving fields between Rows and Columns, and persisted and rederived them through workbook reload.
- Added a localized field-panel dialog whose operator and text drafts stay app-side until Apply, plus an active-state filter indicator on row and column fields.
- Added focused workbook, session, DOM, persistence, and Bun.WebView coverage for every operator, filter composition, pre-aggregation ordering, value-sort interaction, clear behavior, history, pruning, and reload.

Implemented in Slice 3B.1 on 2026-07-29:

- Added persistent dropdown buttons directly to row and column field header cells, matching the worksheet table-header interaction pattern.
- Added a renderer-owned, pane-aware anchor view model that carries session-owned sort and label-filter state without making React derive spreadsheet meaning or grid geometry.
- Added a localized Excel-style field menu for sorting, opening Label Filters, and clearing the active label filter while retaining the field-panel controls as a secondary path.
- Reflected active label filters and ascending or descending sorts in the header button icon and exposed the state through accessible menu semantics.
- Added focused session, renderer, DOM, and Bun.WebView coverage for the direct grid workflow.

Implemented in Slice 3C on 2026-07-29:

- Added durable per-axis-field value filters for Equals, Does Not Equal, Greater Than, Greater Than or Equal To, Less Than, Less Than or Equal To, Between, and Not Between against a selected measure.
- Evaluated value filters after source aggregation within each field’s semantic parent scope, then applied value sorting to the surviving members and recomputed displayed subtotals and grand totals from visible intersections.
- Added session-owned apply, clear, and common field-filter command descriptors with locale-aware numeric parsing, validation, no-op suppression, undo/redo, persistence, axis-move retention, and cleanup when the referenced field or measure is removed.
- Extended the grid header-cell menu with an Excel-style Value Filters dialog, active-condition summary, shared filtered icon, and “Clear Filter From” command covering both label and value filters.
- Added focused workbook, persistence, session, renderer, DOM, and Bun.WebView coverage for all comparison operators, nested scopes, row/column intersections, selected measures, totals, history, pruning, and the direct grid workflow.

Implemented in Slice 3D on 2026-07-29:

- Added durable Top and Bottom N item filters for axis fields against a selected measure, with exact positive item counts and stable field and measure ids.
- Ranked aggregated numeric values independently within every semantic parent scope after comparison value filters, preserved source order among retained items unless an explicit sort applies, and used source order as the deterministic tie-breaker.
- Rebuilt visible row, column, and grand totals from surviving intersections and excluded nonnumeric aggregate values from rank candidates.
- Added session-owned rank-filter read models and apply, clear, and common field-filter command descriptors with validation, no-op suppression, undo/redo, persistence, axis-move retention, and cleanup when the referenced field or measure is removed.
- Extended the grid header-cell menu with a localized Excel-style Top 10 dialog for Top or Bottom, item count, and value-field selection, plus active summaries and the shared filtered icon.
- Added focused workbook, persistence, session, renderer, DOM, and Bun.WebView coverage for top and bottom selection, nested scopes, comparison-filter composition, selected-measure sorting, totals, history, pruning, and the direct grid workflow.

Implemented in Slice 3E.1 on 2026-07-30:

- Added a durable four-state grand-total mode matching Excel's On for Rows and Columns, On for Rows Only, On for Columns Only, and Off for Rows and Columns choices, while defaulting legacy definitions to the prior rows-and-columns behavior.
- Kept grand-total visibility in the tabular layout stage so hiding totals contracts the generated report region without changing computed aggregates or stable semantic coordinates.
- Added session-owned grand-total options and command descriptors with validation, no-op suppression, undo/redo, persistence, and atomic placement checks through the existing PivotTable definition update path.
- Added a localized Grand totals selector to the PivotTable field panel, rendered mechanically from the session read model.
- Added focused workbook, persistence, session, DOM, production-build, package-boundary, Bun.WebView interaction, and visual coverage for all four modes and legacy defaults.

Implemented in Slice 3E.2 on 2026-07-30:

- Added durable per-field subtotal rules for row and column axes, with `None` and `Automatic` modes and a legacy default of no subtotals.
- Derived row subtotals, column subtotals, and nested row/column subtotal intersections strictly from visible leaf intersections, preserving correct `sum`, `count`, `countNumbers`, `average`, `min`, and `max` accumulator semantics without double-counting child totals.
- Projected automatic subtotals after each visible hierarchy group with stable semantic coordinates, dedicated subtotal value roles, and Excel-style `<member> Total` labels while keeping grand-total visibility independent.
- Added session-owned subtotal read models and commands with validation, no-op suppression, undo/redo, persistence, retention across row/column moves, and cleanup when a field leaves both axes.
- Added localized per-field subtotal selectors to the Rows and Columns cards in the PivotTable field panel.
- Added focused aggregation, layout, persistence, session, DOM, production-build, Bun.WebView interaction, and visual coverage for nested row/column subtotals, intersections, filtering, legacy defaults, history, and pruning.

Implemented in Slice 3F.1 on 2026-07-30:

- Added durable Compact, Outline, and Tabular report-layout modes, with legacy definitions defaulting to the existing tabular presentation.
- Kept report layout strictly in the projection stage so aggregate results, formula-visible member values, and semantic coordinates remain unchanged when the presentation changes.
- Added Compact Form with one indented Row Labels column, Outline Form with hierarchy members on separate rows and field columns, and Tabular Form with the existing repeated full paths and subtotals after groups.
- Added transient generated-cell indentation through the shared cell-format and canvas pipeline, including autofit measurement, without adding display whitespace to the stored member value.
- Added a session-owned report-layout read model and undoable command with validation, no-op suppression, persistence, placement checks, and a localized field-panel selector.
- Added focused aggregation validation, layout, persistence, session, renderer, DOM, production-build, Bun.WebView interaction, and visual coverage for all three modes and legacy defaults.

Implemented in Slice 3F.2 on 2026-07-30:

- Added a durable Repeat All Item Labels / Do Not Repeat Item Labels setting, with legacy definitions retaining the historical repeated-label behavior.
- Suppressed only duplicate tabular ancestor cells when repetition is disabled, leaving leaf labels, subtotal labels, aggregate values, formula-visible values, and semantic coordinates unchanged.
- Preserved the preference while switching layouts and exposed it as effective only in Tabular Form; Compact and Outline projections remain unchanged.
- Added a session-owned item-label read model and undoable command with validation, no-op suppression, persistence, and atomic placement checks.
- Grouped the localized Item labels selector with the Report layout control in the PivotTable field panel.
- Added focused layout, aggregation validation, persistence, session, DOM, Bun.WebView interaction, and visual coverage for repeated and suppressed labels, legacy defaults, history, and cross-layout behavior.

Implemented in Slice 3G.1 on 2026-07-30:

- Added durable collapsed row-member identities keyed by each member’s stable field/value path, with legacy definitions remaining fully expanded.
- Kept collapse presentation-only by computing hierarchy group aggregates independently of expansion state; hidden descendants remain present in the semantic result with unchanged values and coordinates.
- Projected collapsed row groups as a single aggregate row in Compact, Outline, and Tabular forms while preserving filters, sorting, subtotals, grand totals, and layout-specific labels.
- Added session-owned expand/collapse command descriptors with member validation, no-op suppression, undo/redo, persistence, refresh stability, and atomic placement checks when re-expanding.
- Added renderer-owned, pane-aware +/- anchors directly on the first visible row-member cell for each expandable group, with localized accessible labels and mechanical React dispatch.
- Added focused aggregation, layout, persistence, session, renderer, DOM, production-build, Bun.WebView interaction, and visual coverage for collapse, expand, reload, refresh, history, and semantic invariants.

Implemented in Slice 3G.2 on 2026-07-30:

- Added durable collapsed column-member identities keyed by each member’s stable field/value path, with legacy definitions remaining fully expanded.
- Extended presentation-only hierarchy aggregates to the complete row-group × column-group lattice, preserving correct intersections when either or both axes are collapsed.
- Projected collapsed column groups as one aggregate column while retaining hidden descendants in the semantic result and composing with filters, sorting, subtotals, grand totals, multiple measures, and row expansion state.
- Added session-owned column expand/collapse command descriptors with member validation, no-op suppression, undo/redo, persistence, refresh stability, axis isolation, and atomic placement checks when re-expanding.
- Reused the renderer-owned, pane-aware polished +/- affordance directly on column-member header cells, with explicit row/column axis metadata and mechanical React dispatch.
- Added focused aggregation, layout, persistence, session, renderer, DOM, production-build, Bun.WebView interaction, and visual coverage for column collapse, expansion, row/column group intersections, reload, refresh, history, and semantic invariants.

Implemented in Slice 3H.1 on 2026-07-30:

- Added an optional durable display format per value measure, with legacy definitions remaining Automatic.
- Projected the selected format onto detail, subtotal, collapsed-group, and grand-total value cells without changing aggregate values, semantic coordinates, or formula-visible values.
- Added one atomic session command for value-field caption and number-format changes, including validation, no-op suppression, undo/redo, persistence, refresh stability, and a settings read model carrying locale-aware preview settings.
- Extracted the existing conditional-format number picker into a shared display-format picker and reused it in Value Field Settings for Automatic, Number, Percent, Scientific, Currency, Currency rounded, and custom patterns.
- Added focused layout, generated-cell formatting, style-merging, persistence, session, DOM, production-build, Bun.WebView interaction, and visual coverage for per-measure formatting and custom patterns.

Implemented in Slice 3H.2 on 2026-07-30:

- Added durable PivotTable style intent with None, Light Green, and Medium Green presets plus Row Headers, Column Headers, Banded Rows, and Banded Columns options.
- Kept color palettes renderer-owned: the workbook persists only semantic preset and option choices, the session supplies per-cell Pivot roles and band indices, and the canvas resolves the actual fills, text colors, and bold treatment.
- Preserved historical documents by treating missing style settings as None, while newly created PivotTables start with the Light Green preset and banded rows.
- Added session-owned style read models and undoable commands with validation, no-op suppression, persistence, refresh stability, and render-key invalidation.
- Added a localized PivotTable style gallery with compact palette previews and accessible option toggles in the field panel.
- Added focused cloning, session, renderer, cell-source, DOM, production-build, Bun.WebView interaction, and visual coverage for presets, headers, totals, explicit-format precedence, and row/column banding.

Implemented in Slice 3H.3 on 2026-07-30:

- Materialized generated PivotTable cells into the shared clipboard payload as frozen literal values instead of reading only stored worksheet cells.
- Exported full, partial, and mixed PivotTable selections through the browser clipboard bridge using their displayed, localized text and per-measure number formats.
- Preserved rich in-app clipboard data so pasting creates ordinary cells with frozen values and relevant number formats, without formulas or PivotTable semantics.
- Kept generated reports immutable by degrading Cut selections that intersect a PivotTable to a value copy rather than scheduling generated-cell deletion.
- Added a literal-value workbook write path so formula-like Pivot labels remain text when pasted.
- Added focused workbook, session, DOM, toolbar, context-menu, keyboard clipboard, rich-payload paste, production-build, Bun.WebView interaction, and visual coverage.

Implemented in Slice 3I on 2026-07-30:

- Added a durable per-axis-field Show Items With No Data setting, with legacy definitions retaining the historical data-only member projection.
- Retained source-backed member combinations after filters on other fields remove every contributing record, while filters targeting the member’s own field—including value and rank filters—continue to take precedence.
- Emitted blank aggregates with zero contributing records instead of fabricating numeric zeroes, preserving totals, source record counts, stable member identities, and semantic coordinates.
- Preserved source order when no explicit sort applies, kept no-data members last for aggregate-value sorts, and composed the behavior across nested row and column hierarchies.
- Added a session-owned undoable field command and read model with no-op suppression, persistence, refresh stability, validation, and automatic cleanup when the field leaves both axes.
- Added a localized per-field checkbox beside the existing axis-field subtotal control.
- Added focused aggregation, sorting, filtering, cloning, persistence, legacy-default, session, DOM, production-build, Bun.WebView interaction, and visual coverage.

Item-selection filters, report-filter placement, search, select-all behavior, and direct grid filter invocation were completed in Milestone 2 Slices 2C, 2I, 2J, and 2K; Milestone 3 carries those deliverables forward rather than reimplementing them.

Add the filtering, sorting, totals, and layout controls needed for ordinary PivotTable work.

Deliverables:

- Item selection filters with search and select-all behavior.
- Report filters.
- Label filters.
- Value filters.
- Top and Bottom N by a selected measure.
- Sort members by label or aggregate value.
- Per-field subtotals.
- Row and column grand-total controls.
- Compact, outline, and tabular layouts.
- Repeat item labels.
- Show items with no data where the source model can support it.
- Expand and collapse hierarchy members.
- Preserve expansion state by stable member identity.
- Measure number formats.
- PivotTable style options and basic banding.
- Copying displayed results as values through the browser clipboard bridge.

Required semantic tests:

- Filters are applied at the correct pre- or post-aggregation stage.
- Sorting by values uses the selected measure and semantic parent scope.
- Subtotals do not double-count child totals.
- Collapsed members affect presentation without changing aggregate correctness.
- Layout changes preserve semantic coordinates and formula-visible values.

Exit criteria:

- Common filtering and sorting workflows do not require rebuilding the PivotTable.
- Switching among compact, outline, and tabular layout does not change aggregate values.
- Every visible aggregate retains stable semantic coordinates.

## Milestone 4: Grouping and Value Calculations

Status: Complete

Add Excel's second calculation layer and commonly used grouping workflows.

Implemented in Slice 4A on 2026-07-30:

- Added durable date grouping for Year, Quarter, Month, Day, and supported calendar combinations on row and column fields, while definitions without grouping remain ungrouped.
- Materialized stable derived calendar fields and records inside the workbook orchestration layer before aggregation, preserving the original source schema and definition identities for refresh, persistence, and session commands.
- Applied chronological calendar ordering by default, localized month member labels, ISO standalone day labels, and explicit-sort precedence.
- Added a session-owned grouping read model and undoable field command with validation, no-op suppression, persistence, refresh stability, stale axis-feature cleanup, collapse reset, and automatic pruning when the source field leaves both axes.
- Added a localized per-date-field grouping selector to the PivotTable field panel and kept derived grid headers free of commands that target non-durable field identities.
- Added focused materialization, aggregation, layout, cloning, persistence, refresh, default-behavior, session, DOM, production-build, and Bun.WebView visual coverage.

Implemented in Slice 4B on 2026-07-30:

- Established a 50 ms cooperative host-task budget and a 650 ms total-throughput ceiling for the deterministic 11,520-row nested-axis computation fixture.
- Added a host-neutral computation job with explicit progress snapshots, cancellation between stages, per-stage timing, budget evaluation, and no timer, promise, worker, DOM, or browser ownership.
- Routed the existing synchronous `computePivotResult` facade—and therefore workbook and session PivotTable refresh paths—through that job boundary.
- Split the former aggregation entry point into a small facade, a base-aggregation pipeline module, isolated definition validation, and an explicit post-aggregate value-calculation stage.
- Represented base aggregation with a distinct internal result type so `Show Values As` can extend the value-calculation stage without becoming part of base aggregation.
- Retained atomic workbook commits: jobs expose no partial semantic result, and cancellation before value projection leaves the previous report untouched.
- Added a budget-enforced direct computation-job benchmark alongside the end-to-end refresh benchmark. On the implementation baseline, the direct job averaged about 224 ms and end-to-end nested refresh averaged about 403 ms.
- Kept the synchronous facade as a transitional executor. Its base-aggregation stage still exceeds the 50 ms host-task budget on the complex fixture, making host scheduling or off-thread execution an explicit follow-up before heavier value transforms.

Implemented in Slice 4B.1 on 2026-07-30:

- Added a workbook-owned serializable computation request/response contract that preserves spreadsheet errors across structured-clone boundaries while keeping the numeric backend host-neutral.
- Added asynchronous refresh and definition-update tasks with explicit cancellation, document-revision stale-result rejection, repeated dependency and placement validation, and atomic publication only after the complete result returns.
- Added a session-owned computation controller that serializes rapid commands per PivotTable, permits independent PivotTables to compute concurrently, exposes busy state through the field-list read model, and records successful worker-backed definition changes as one undo entry.
- Added a dedicated app module Worker for refresh and field-definition commands, with actual cancellation by worker termination and a synchronous fallback for non-browser hosts and DOM tests.
- Kept source materialization, document ownership, layout, placement, and commit on the workbook host; only the aggregation/value-calculation request crosses the worker boundary.
- Added workbook stale/cancel/transport tests, session atomic-history/queue/cancel tests, app executor tests proving non-blocking completion and termination, and real-browser coverage through all 12 PivotTable Bun.WebView journeys.
- Re-ran the deterministic complex benchmark after the worker boundary: direct computation averaged about 244 ms under the 650 ms ceiling, while the synchronous end-to-end baseline remained about 456 ms.

Implemented in Slice 4B.2 on 2026-07-30:

- Routed every existing PivotTable definition change through the queued asynchronous computation path in browser hosts, including totals, report layout, repeated labels, style options, and row or column expansion state in addition to field commands.
- Reused one session-owned definition-command preparer for synchronous headless callers and asynchronous browser callers, keeping validation, no-op detection, and definition transformations identical across hosts.
- Kept source changes, placement moves, and deletion on the workbook host because they mutate document ownership rather than the PivotTable calculation definition.
- Preserved per-PivotTable command ordering, stale-result rejection, cancellation, atomic publication, and one undo entry per successful setting change.
- Added focused session coverage proving cumulative queued rebasing across the presentation commands and atomic worker-backed hierarchy collapse.

Implemented in Slice 4B.3 on 2026-07-31:

- Moved date, numeric, and manual grouping materialization plus source-member indexing into the computation job's measured `prepare` stage, so browser hosts now send raw resolved records to the PivotTable Worker before derived records are built.
- Extended the Worker output contract to return the effective grouped fields and normalized definition needed for host-side layout, keeping document ownership, placement, and atomic commit on the workbook host.
- Cached localized month labels per locale, replacing one `Intl.DateTimeFormat` construction per grouped row with one formatter per locale.
- Added a raw-input asynchronous boundary test proving derived date fields do not exist before executor start, and advanced the development-only computation transport schema to version 2.
- Added separate budgets for the synchronous raw-source handoff and the complete 11,520-row Year > Quarter > Month refresh. The host dispatch averages about 7.4 ms against a 50 ms ceiling; source resolution through grouping preparation, aggregation, layout, placement, and commit averages about 78 ms against a 250 ms ceiling.
- Revalidated the real browser date-grouping journey through the module Worker.

Implemented in Slice 4C on 2026-07-30:

- Made repeated instances of one source field in Values an explicit product workflow, with each instance retaining its own stable measure id, aggregation, caption, number format, position, generated cells, and semantic coordinates.
- Added deterministic Excel-style automatic caption disambiguation (`Sum of Sales`, `Sum of Sales2`, and so on), including collision-free caption updates when an instance changes aggregation.
- Enforced non-empty, case-insensitively unique value-field captions at the durable computation boundary and surfaced a specific duplicate-name error through the session and localized Value Field Settings UI.
- Kept row, column, and report-filter duplicate protections unchanged while labeling the available-field Values command as “add another” when the source field is already represented there.
- Verified independent refresh, persistence, undo/redo, formatting, aggregation, queued Worker computation, generated output, and real-browser behavior.

Implemented in Slice 4D.1 on 2026-07-30:

- Added the first `Show Values As` mode, Percent of Grand Total, as a measure-level calculation that can sit beside an untransformed instance of the same source field.
- Implemented the calculation in the explicit post-aggregate value-calculation stage, using the complete filtered grand total for the same measure while leaving base aggregates unchanged.
- Kept value and rank filters defined against base aggregate values so switching the display calculation does not change which members pass those filters.
- Applied the percentage transform consistently to detail values, row and column totals, subtotals, collapsed group values, and the grand total; a zero denominator produces the spreadsheet `#DIV/0!` error.
- Added an Excel-style Show Values As selector to Value Field Settings, with `0.00%` as the default percentage display format and one atomic, undoable Worker-backed settings command for caption, calculation, and number format.
- Bumped the development-only PivotTable persisted-definition schema to version 2 and preserved the calculation mode across save, restore, refresh, and Worker transport.
- Added focused workbook pipeline, filtering, subtotal, collapse, zero-total, validation, persistence, session, DOM, production-build, and Bun.WebView coverage.

Implemented in Slice 4D.2 on 2026-07-30:

- Added Percent of Row Total and Percent of Column Total to the same measure-level `Show Values As` model and Value Field Settings selector.
- Introduced coordinate-aware denominator lookup over the untouched semantic result: row percentages retain the cell’s row path and clear its column path, while column percentages retain the column path and clear the row path.
- Included hierarchy group cells in denominator lookup so nested subtotals and collapsed row/column intersections use their own semantic totals instead of falling back to the grand total.
- Preserved the existing post-aggregate contract: value and rank filters still use base aggregates, ordinary measures remain untouched, percentage modes default to `0.00%`, and zero row or column denominators produce `#DIV/0!`.
- Verified side-by-side raw, row-percentage, and column-percentage measures across nested axes, subtotal and group intersections, persistence, Worker-backed commands, undo/redo, DOM presentation, and real-browser output.

Implemented in Slice 4D.3 on 2026-07-30:

- Added Percent of Parent Row Total and Percent of Parent Column Total without introducing Base Field or Base Item configuration.
- Defined parent denominators semantically by removing the deepest row or column member while retaining the opposite-axis coordinates; top-level members therefore compare with the corresponding grand-total axis.
- Reused materialized subtotal and hierarchy group cells so parent percentages remain correct for nested axes even when parent subtotals are hidden or groups are collapsed.
- Preserved percentage formatting, base-value filtering, zero-denominator errors, Worker execution, persistence, and atomic undo/redo through the existing measure-settings path.
- Added nested row/column, subtotal, group-intersection, top-level fallback, persistence, session, DOM, and real-browser coverage for both parent modes.

Implemented in Slice 4D.4 on 2026-07-30:

- Replaced the scalar `showValuesAs` option with a discriminated `valueCalculation` model so calculations with parameters do not add unrelated optional properties to `PivotMeasure`.
- Added Difference From with Previous, Next, and explicit Base item choices over any row or column Base field.
- Defined Previous and Next against final sorted and filtered sibling order, and resolved explicit items within the current parent group; nested descendants compare only with matching descendants in the peer group.
- Left totals that do not contain the Base field and cells without a valid peer blank, propagated spreadsheet errors, and retained the measure's ordinary number format instead of forcing percentage formatting.
- Added conditional Base field and Base item controls to Value Field Settings, with session-owned source-member options and one atomic Worker-backed settings command.
- Bumped the development-only persisted PivotTable definition schema to version 3 and deep-cloned explicit Base item values across persistence, session history, and result snapshots.
- Added workbook, session, DOM, build, boundary, and real-browser coverage, including proof that Difference From executes through the browser Worker.

Implemented in Slice 4D.5 on 2026-07-30:

- Added Percent Difference From on the same parameterized Base field/Base item model as Difference From, including Previous, Next, and explicit item comparisons.
- Calculated `(current - base) / base` after aggregation against the untouched semantic result, so sorting, filtering, nested scopes, and hidden group aggregates retain the established peer-resolution rules.
- Returned blank when no comparison peer exists, propagated spreadsheet errors, and produced `#DIV/0!` when the comparison aggregate is zero.
- Reused the conditional Value Field Settings controls and atomic Worker-backed command while applying the standard `0.00%` default format.
- Added workbook, session, persistence, DOM, production-build, boundary, and Bun.WebView coverage with visible Worker-backed output.

Implemented in Slice 4D.6 on 2026-07-30:

- Added Running Total with a required Base field and no irrelevant Base item option.
- Accumulated untouched base aggregates through the final sorted and filtered sibling order, restarting inside each parent group and matching deeper descendants by semantic value.
- Preserved ordinary subtotals and grand totals when their coordinates do not contain the Base field, and propagated spreadsheet errors encountered in a cumulative series.
- Reused the session-owned Base field read model and atomic Worker-backed Value Field Settings command.
- Added workbook, session, DOM, production-build, boundary, and Bun.WebView coverage with visible cumulative output.

Implemented in Slice 4D.7 on 2026-07-30:

- Added Percent Running Total on the same required Base field model as Running Total, with no Base item control.
- Divided each cached cumulative aggregate by the final cumulative aggregate in its semantic sibling series, preserving final sorted and filtered order, parent restarts, and matching nested descendants.
- Rendered subtotal and grand-total coordinates outside the Base field as `100%`, returned `#DIV/0!` for zero-total scopes, and applied the standard `0.00%` default format.
- Reused the session-owned Base field read model, atomic Worker-backed settings command, and cumulative prefix cache.
- Added workbook, session, DOM, production-build, boundary, and Bun.WebView coverage with visible Worker-backed output.

Implemented in Slice 4D.8 on 2026-07-30:

- Added Rank Smallest to Largest with a required Base field and no Base item control.
- Ranked numeric base aggregates within each final filtered sibling series, restarting inside parent groups and matching nested descendants across row and column axes.
- Used Excel-style competition ranks for ties, ignored blank and nonnumeric peers, and left subtotal and grand-total coordinates outside the Base field blank.
- Cached every rank in a semantic peer series after one numeric sort, keeping the Worker-side value-calculation stage sub-quadratic.
- Reused the session-owned Base field read model and atomic settings command, with workbook, session, DOM, production-build, boundary, and Bun.WebView coverage.

Implemented in Slice 4D.9 on 2026-07-30:

- Added Rank Largest to Smallest on the same required Base field model, with no Base item control.
- Reused the filtered semantic sibling series and parent-scoped row/column behavior from ascending rank while reversing only numeric rank order.
- Preserved Excel-style competition ranks for ties, blank nonnumeric peers, blank totals outside the Base field, and one-sort-per-series caching.
- Added workbook, session, DOM, production-build, boundary, and Worker-backed Bun.WebView coverage.

Implemented in Slice 4E on 2026-07-30:

- Added durable numeric interval grouping for number fields placed in Rows or Columns, configured with explicit Starting at, Ending at, and By values.
- Materialized one stable derived interval field before aggregation, using lower-inclusive buckets, an end-inclusive final bucket, and explicit underflow and overflow members.
- Preserved numeric interval order independently of labels, remapped axis features to the derived field, and rebuilt groups deterministically across refresh and Worker transport.
- Added a session-owned grouping read model and validated atomic commands with no-op suppression, stale-axis pruning, undo/redo, persistence schema version 4, and grouping removal.
- Added an Excel-style accessible grouping dialog with shared modal focus containment, localized controls, inline validation, active summaries, and clear-grouping behavior.
- Added workbook, session, DOM, production-build, boundary, and Worker-backed Bun.WebView coverage with visible grouped output.

Implemented in Slice 4F on 2026-07-30:

- Added Excel-style manual item rollups from the grid: select two or more row or column members from one field, right-click, and choose Group; selecting a grouped member exposes Ungroup.
- Persisted stable group ids, automatic collision-free `GroupN` names, and source member values in the normalized PivotTable definition, with the development-only schema advanced to version 5.
- Materialized one derived grouped field before aggregation while retaining ungrouped source members, rebuilding the same rollups after refresh and Worker transport without changing source data.
- Kept member selection and command availability session-owned, reused the standard grid context menu for presentation, and routed Group and Ungroup through the queued asynchronous computation path as atomic undoable operations.
- Prevented undersized or overlapping groups, name collisions, and combinations with automatic date or numeric grouping; dormant items survive source refreshes and removing an axis field prunes its manual groups.
- Added workbook materialization and persistence coverage, session selection/read-model/context-menu/undo coverage, DOM interaction coverage, and a Worker-backed Bun.WebView journey with visual proof.

Implemented in Slice 4G on 2026-07-30:

- Added durable, independently configurable captions for manually grouped fields and every manual group, with the development-only persisted-definition schema advanced to version 6.
- Preserved group ids, source-member assignments, generated PivotTable member ids, and hierarchy state when captions change by separating member identity from visible group text.
- Added a session-owned settings read model and one validated, no-op-aware report command that saves all caption changes through the queued Worker computation path as one atomic undo entry.
- Added an accessible Manual Group Settings dialog with shared modal focus containment, source-member summaries, localized validation, and a compact field-panel entry point.
- Added workbook identity and persistence coverage, session command/read-model/undo coverage, DOM keyboard and interaction coverage, production-build validation, and Worker-backed Bun.WebView visual proof.

Deliverables:

- Date grouping by year, quarter, month, day, and supported combinations.
- Numeric interval grouping with start, end, and step.
- Manual item grouping.
- Multiple instances of the same source field in Values.
- `Show Values As`:
  - Percent of grand total
  - Percent of row total
  - Percent of column total
  - Percent of parent row total
  - Percent of parent column total
  - Difference from
  - Percent difference from
  - Running total
  - Percent running total
  - Rank smallest to largest
  - Rank largest to smallest
- Base field and base item selection for transforms that require them.
- Rename and configure grouped fields without losing stable identities.

Non-goals:

- DAX measures
- OLAP calculated members
- External cube semantics

Exit criteria:

- Base aggregation and `Show Values As` are represented as distinct model stages.
- Multiple views of the same source field can appear side by side without aliasing each other's configuration.
- Grouping survives refresh when source members remain compatible.

## Milestone 5: Spreadsheet and Exploration Integration

Status: Complete

Make PivotTables participate deeply in the rest of the spreadsheet.

Implemented in Slice 5A on 2026-07-31:

- Added a workbook-owned semantic PivotTable data query over stable report, measure, field, and member identities, independent of generated-cell layout and viewport geometry.
- Resolved value fields by their unique report caption, with an Excel-style source-field-name alias when it identifies exactly one measure, and matched typed or localized displayed member values against the current semantic result.
- Queried detail intersections, hidden hierarchy aggregates, subtotals, and grand totals from semantic result cells plus presentation-independent group cells, so sort, compact/tabular layout, and expand/collapse changes do not invalidate an existing item coordinate.
- Added a narrow host resolver to formula evaluation and registered `GETPIVOTDATA` in the reference function pack with 126 field/item pairs, formula-assist metadata, and French `LIREDONNEESTABCROISDYNAMIQUE` localization.
- Returned post-aggregate `Show Values As` results, including multiple independent measures, while mapping invalid references and missing/filtered items to `#REF!` and invalid displayed fields to `#VALUE!`.
- Kept PivotTable publication and formula recalculation in one workbook mutation, so successful synchronous and Worker-backed report commits expose only the complete next semantic result to dependent formulas.
- Added formula-pack and workbook coverage for argument validation, host delegation, localized parsing, semantic totals, value calculations, sort, layout, collapse, filtering, refresh, error mapping, and localized date grouping.

Implemented in Slice 5B on 2026-07-31:

- Made the session editor generate `GETPIVOTDATA` when a formula points at a generated PivotTable value, using the clicked cell's stable measure and row/column member coordinates instead of letting React or the renderer reconstruct report meaning.
- Generated an absolute reference to the report anchor, including quoted cross-sheet qualification, and localized the function name, argument separators, booleans, and numeric literals through the workbook's formula dialect.
- Verified every candidate against the workbook's semantic PivotTable query before insertion. PivotTable headers, ambiguous coordinates, unsupported blank/error items, and workbooks without the function pack retain ordinary cell-reference behavior.
- Preserved normal range semantics for reference drags: a click inserts the semantic scalar expression, while extending that active reference replaces it with the selected A1 range.
- Added focused session and interaction coverage for detail values, grand totals, evaluation, localization, cross-sheet formulas, fallbacks, and pointer routing, plus a repeatable Bun.WebView journey that enters a formula and clicks a rendered PivotTable value on the canvas.

Implemented in Slice 5C on 2026-07-31:

- Added workbook-owned drill-through lineage for generated PivotTable value cells. Every successfully published result now retains a cloned runtime snapshot of the resolved local-source fields, records, and worksheet row identities that actually fed that result.
- Resolved contributing records from semantic member coordinates after date, numeric, and manual grouping, while applying item and label filters directly and constraining totals to the final visible leaf set produced by value and rank filters.
- Kept manual-refresh behavior deterministic: edits to live source cells do not change Show Details until the PivotTable is refreshed, and a lineage count mismatch fails closed instead of publishing an incorrect row set.
- Added a session command and read model that writes the original source headers and typed values to a new ordinary worksheet in one document-history transaction, activates the sheet, and supports undo/redo.
- Exposed **Show Details** only for non-empty generated value cells in the cell context menu, with English and French presentation strings and no PivotTable semantics derived by React.
- Added workbook, session, DOM, and repeatable Bun.WebView coverage for detail and grand-total rows, value-filtered totals, source snapshot refresh behavior, menu availability, typed worksheet output, and history.

Implemented in Slice 5D on 2026-07-31:

- Added a durable conditional-format target for all generated cells belonging to one PivotTable measure, identified by stable PivotTable and measure IDs rather than a frozen worksheet range.
- Kept the existing conditional-format evaluator range-based by materializing semantic targets inside the workbook, then rematerializing them after refresh, definition changes, report-layout changes, expansion/collapse, source updates, persistence restore, and moves between worksheets.
- Removed scoped rules when their PivotTable is deleted, migrated them with moved reports, and made clearing any covered Pivot value remove the whole semantic rule instead of leaving fragments that a refresh would restore.
- Added a session read model that exposes the applicable PivotTable name and measure caption for the active generated value cell, plus scoped conditional-format commands that keep Pivot semantics out of React.
- Added an English/French rule-editor target choice between selected cells and all cells showing the active Pivot measure, a semantic rule-list label, and workbook, session, form, DOM, persistence, and repeatable Bun.WebView coverage.

Implemented in Slice 5E on 2026-07-31:

- Added session-owned PivotTable selection commands for the entire generated report, all generated label cells, and all visible value cells, exposed as stable command descriptors that carry PivotTable identity and semantic target rather than cell coordinates.
- Derived exact selection ranges from the latest headless Pivot layout at dispatch time, coalescing adjacent cells while retaining genuine gaps in compact reports, collapsed hierarchies, and other sparse layouts.
- Preserved the active cell when it belongs to the requested target, moved it to the first semantic range otherwise, and kept selection-only commands out of document history.
- Added a localized **Select** submenu to the PivotTable cell context menu with **Entire PivotTable**, **Labels**, and **Values** commands; React renders the session descriptors mechanically.
- Added session, context-menu DOM, report-layout recomputation, and repeatable Bun.WebView coverage, including a compact report whose value selection contains discontiguous ranges.

Implemented in Slice 5F on 2026-07-31:

- Added a durable source-owned refresh policy with a migration-safe `manual` default and an opt-in `onSourceChange` mode shared by every PivotTable using that source.
- Added workbook-native **Refresh All** planning that resolves each shared source once, advances its revision once, computes and preflights every dependent report deterministically, and publishes all successful source/report revisions in one document transaction.
- Compared post-recalculation source snapshots for opted-in range and table sources after workbook mutations, automatically refreshing all dependent reports only when their effective schema or records changed; unrelated edits remain no-ops.
- Preserved every previous report when a Refresh All or automatic-refresh batch fails, retained structured refresh errors for the affected report, and exposed those errors through the session field-list read model.
- Added session-owned Refresh All and undoable refresh-policy command descriptors plus a localized field-list menu with **Refresh**, **Refresh All**, and **Refresh automatically when source changes** controls.
- Added workbook, persistence, session, DOM, and repeatable Bun.WebView coverage for shared-source revisions, automatic and manual behavior, undo/redo, Refresh All, menu state, and real-browser result updates.

Implemented in Slice 5G on 2026-07-31:

- Added workbook-native PivotTable duplication that copies the currently published report without forcing a source refresh, assigns a fresh PivotTable identity and default name, and intentionally reuses the durable source.
- Deep-cloned report configuration and Pivot-scoped conditional-format rules so layout, filters, grouping, measures, value calculations, styles, and formatting can diverge independently; rebased report-local filter/rule IDs while retaining source-derived field, measure, and grouped-member identities.
- Preserved the source snapshot used by the published result for Show Details, started the copied report at result revision 1, and kept placement/dependency failures atomic with no partial report or consumed history entry.
- Added a session-owned duplicate command and suggested nearby destination, activated and selected the new report after creation, and made duplication one undoable document-history transaction.
- Added a localized **Duplicate PivotTable…** action and destination dialog, plus workbook, session, DOM, and repeatable Bun.WebView coverage for shared-source identity, retained results, independent configuration, placement failure, and undo/redo.

Implemented in Slice 5H on 2026-07-31:

- Added a package-neutral durable Pivot result reference keyed by stable PivotTable identity, without persisting generated worksheet geometry in consumer descriptors.
- Let named ranges attach that semantic source while remaining materialized as ordinary ranges for formulas and existing consumers; workbook refresh, reshape, move, restore, and deletion now rematerialize or remove the dependent name atomically.
- Added an ordinary-chart `pivotTableResult` data source that resolves the latest generated report region at read time and reuses the existing rectangular chart-data pipeline, so charts follow report layout, filters, refreshes, moves, and persistence without source rewrites.
- Made full-report selection infer Pivot-backed names and charts in session, and exposed PivotTable result choices through the localized chart editor without moving Pivot semantics into React.
- Established the shared identity-based chart source contract needed by the future PivotChart layer while explicitly leaving Pivot field buttons and chart-owned field state for Milestone 6.
- Added core cloning/normalization, workbook formula/chart/persistence, session authoring, DOM editor, and real-browser coverage for result consumers.

Deliverables:

- Implement `GETPIVOTDATA` over PivotTable identity and semantic coordinates.
- Add Excel-like generated-reference behavior when a user points a formula at a PivotTable value.
- Add Show Details/drill-through to a new worksheet for local sources.
- Add PivotTable-aware conditional-format scope.
- Add PivotTable selection commands such as select labels, values, or entire report.
- Add refresh-all integration and per-source automatic refresh policy.
- Add copy, duplicate, and move-between-sheet behavior.
- Define how named ranges and charts may consume a PivotTable result.
- Establish a shared chart data-source contract for the PivotChart milestone.

Exit criteria:

- `GETPIVOTDATA` remains stable across sort, filtering, expansion, refresh, and report-layout changes when the addressed semantic item still exists.
- Drill-through rows match the source records contributing to the selected aggregate.
- Refresh and formula recalculation form one deterministic workbook transaction.
- Named ranges and ordinary charts retain PivotTable identity and follow the latest result region across refresh, reshape, move, and restore.
- The chart source contract identifies Pivot output without embedding generated-region coordinates or renderer geometry.

## Milestone 6: Shared Sources and Interactive Controls

Status: Complete

Add reusable source/cache state and sheet-level controls.

Implemented in Slice 6A on 2026-08-01:

- Added a workbook-owned runtime Pivot cache keyed by stable `PivotSourceId`, with one cloned resolved schema, record set, source-row mapping, and lineage snapshot for each published source revision.
- Kept the durable PivotSource responsible for source identity, binding, revision, and refresh policy while retaining field layout, filters, measures, date/numeric/manual grouping, sort, expansion, presentation, and style on each independent PivotTable definition.
- Made report creation and definition changes reuse the published source cache, so edits to live manual-refresh source cells do not leak into a report through an unrelated field, filter, grouping, or layout command.
- Changed explicit synchronous and Worker-backed Refresh on one PivotTable into a refresh of its shared source: the source resolves once, every connected PivotTable computes and preflights, and the source revision plus all report results publish in one workbook transaction.
- Preserved every connected report and the prior cache when any shared-source computation, dependency, or placement preflight fails; concurrent refreshes of the same source cannot publish mixed revisions.
- Changed automatic-refresh dirtiness comparison from duplicated per-report snapshots to the source-keyed cache snapshot while retaining per-report published lineage for Show Details.
- Locked grouping as report-owned for this milestone. Future slicers may connect through an ungrouped source field across all reports; a grouped-field connection must require the same canonical grouping signature on every target report.
- Added workbook, refresh-planner, asynchronous computation, and session regression coverage for single-resolution cache reuse, manual-refresh isolation, source-wide explicit refresh, atomic failure, concurrent refresh publication, and stale report-command rejection.

Implemented in Slice 6B on 2026-08-01:

- Added a package-neutral durable slicer sheet object with a floating anchor, stable source/field identity, explicit PivotTable connections, and canonical selected-member keys; an omitted selection represents the unfiltered all-members state.
- Added a dedicated workbook-owned `slicerItems` filter so slicers can filter an ungrouped source field that is not placed on a report axis without appearing as a report-filter field in the PivotTable field list.
- Made slicer selection, clearing, object deletion, PivotTable deletion, host-sheet deletion, definition changes, persistence restore, duplication, and structural anchor edits preserve or clean up slicer/filter ownership consistently.
- Kept Slice 6B intentionally single-report at the mutation boundary while reserving a plural durable connection descriptor for the compatibility validation and atomic multi-Pivot connection management delivered in Slice 6C.
- Added session-owned slicer insert and selected-object read models with member counts, selection state, connection labels, and serializable create/apply/clear command descriptors; selection changes participate in ordinary document undo/redo without React callbacks.
- Added core cloning, workbook filtering/lifecycle/persistence, and session command/read-model coverage. React/renderer presentation remains a later slice.

Implemented in Slice 6C on 2026-08-01:

- Added workbook-native atomic PivotTable definition batches that reuse one source cache per source, compute every target report, preflight dependency and placement changes as a group, and publish all definitions, result revisions, dependent consumers, and the initiating slicer mutation in one document transaction.
- Enabled one durable slicer to connect to any non-empty set of compatible PivotTables that share its `PivotSourceId` and expose the same ungrouped source field; different-source and missing-field reports are rejected without changing the slicer or any report.
- Made slicer selection, clearing, active connection additions/removals, and multi-connected slicer deletion update every affected PivotTable atomically. A failed computation or placement preflight retains every previous report revision, filter, and selected-member key.
- Added session-owned connection options with compatibility and connection state plus serializable toggle descriptors carrying the complete target PivotTable-id set. Connection changes use ordinary document history and keep React out of compatibility and filter semantics.
- Added workbook coverage for multi-report filtering, connect/disconnect behavior, incompatible reports, persistence, deletion, and batch failure rollback, plus session coverage for connection descriptors and undo/redo. Visible renderer/React presentation remains Slice 6D.

Implemented in Slice 6D on 2026-08-01:

- Added renderer-owned placement for slicer sheet objects through the existing pane-aware floating-object overlay, preserving scroll, frozen-pane, z-order, selection, move, resize, duplicate, and delete behavior without app-side geometry.
- Exposed slicer semantics for every visible object through session read models, including per-member toggle descriptors, clear commands, connection compatibility, and connection toggle descriptors; React renders and dispatches these models without owning filter rules.
- Added an Insert slicer field menu to the PivotTable field-list panel, a localized floating slicer card with member counts and multi-selection state, clear-filter feedback, and an accessible report-connections menu.
- Added session, renderer, DOM, and Bun.WebView coverage for off-selection read models, renderer placement, visible insertion, multi-report connection changes, filtering, clearing, hit targets, and real-browser presentation.

Implemented in Slice 6E on 2026-08-01:

- Added timelines as a durable date-specific presentation of the existing slicer sheet object, preserving source/field identity, report connections, persistence, object lifecycle, atomic multi-report filtering, and ordinary document undo/redo.
- Restricted timeline insertion and connections to compatible ungrouped date/date-time fields, with a default month interval and durable year, quarter, month, and day interval selection.
- Added session-owned chronological period buckets, localized labels, exact source-member counts, single-period commands, and contiguous range commands. Timeline selection resolves buckets back to canonical source members before dispatching the shared slicer filter command.
- Reused renderer-owned floating-object placement and added a localized Insert timeline field menu plus a horizontal, accessible period control with interval selection, Shift-click range extension, filter feedback, clear, and report connections.
- Added core cloning, workbook lifecycle/persistence, session range/history, DOM integration, and Bun.WebView coverage for date-only insertion, placement, interval changes, filtering, contiguous ranges, and clearing.

Implemented in Slice 6F on 2026-08-01:

- Added a durable PivotChart marker to the existing identity-based `pivotTableResult` chart source, so ordinary charts can still consume a Pivot result while PivotCharts retain their distinct lifecycle and field-control behavior.
- Added a Pivot-specific semantic chart projection that derives categories and series from Pivot row, column, and measure identities while excluding report grand totals and subtotals. PivotCharts therefore follow field reshapes without treating generated report coordinates as their durable schema.
- Made PivotChart refresh synchronization source-driven: charts resolve the currently published Pivot result on demand, so source-wide refresh publishes every connected PivotTable and all of its PivotChart consumers atomically without a second chart cache or revision.
- Added session-owned insertion and read models plus serializable commands for creating PivotCharts and activating their backing PivotTables. Axis, legend, filter, and value field buttons are derived live from the current Pivot definition rather than persisted as duplicate chart state.
- Reused renderer-owned floating-object placement and the existing chart runtime, then added a localized PivotChart editor title, insertion control, and accessible field-button toolbar that returns users to the backing PivotTable field list.
- Made PivotTable and sheet deletion clean up owned PivotCharts while preserving ordinary charts' existing detached-source behavior, and added core, workbook, session, renderer, DOM, and Bun.WebView coverage for persistence, refresh, reshape, totals-free projection, history, placement, field synchronization, and lifecycle.

OOXML follow-up implemented on 2026-08-19:

- Added workbook-owned import/export of native chart-space `pivotSource` metadata, resolving the worksheet/PivotTable name back to durable PivotTable identity.
- Regenerated current totals-free semantic category/value series as display formulas and caches while keeping the PivotTable source authoritative; imported stale chart formulas are discarded for PivotCharts.
- Added exact round-trip, unresolved-source, Microsoft Open XML SDK, and LibreOffice gates. LibreOffice currently preserves the PivotTable but removes its PivotChart on XLSX resave, and that behavior is pinned as a consumer-specific limitation.

Deliverables:

- Allow compatible PivotTables to share a PivotSource/PivotCache.
- Define which grouping and refresh properties belong to the shared source versus an individual PivotTable.
- Add slicers as floating sheet objects.
- Allow a slicer to connect to compatible PivotTables sharing a source.
- Add date timelines after date grouping and slicer connections are stable.
- Add PivotCharts through the chart data-source contract.
- Keep chart field state synchronized with its PivotTable.
- Refresh all PivotTables and PivotCharts sharing a source atomically.

Exit criteria:

- Refreshing a shared source updates all connected PivotTables consistently.
- Slicer selection is a semantic command and is not owned by React callbacks.
- A PivotChart updates after pivot field, filter, grouping, or refresh changes.

## Milestone 7: Data Model and External Sources

Status: Not started

Treat this as a separate data-platform expansion, not as unfinished core PivotTable work.

Potential deliverables:

- Multiple related workbook tables.
- Relationship management and validation.
- Distinct Count where supported by the source model.
- Model measures and calculated measures.
- External connection descriptors.
- Asynchronous refresh lifecycle, progress, cancellation, and error recovery.
- Persisted or externalized cache records where a source cannot be reconstructed locally.
- Advanced compatibility with Excel PivotTable definitions and caches;
  canonical import/export now covers relationship-validated local range/table
  caches and the everyday durable definition subset, including deterministic
  source-based cache/report regeneration, grouping-signature-aware shared
  caches, native date/numeric/manual `fieldGroup` metadata, label/value/top-or-
  bottom-count filters, generated-group-field targeting, and label/value axis
  sorts. Calculated or OLAP sources, grouped item-selection filters, explicit
  date bounds, sub-day grouping, unsupported advanced filter families, and
  advanced format metadata remain deferred.
- OLAP-like hierarchies, if explicitly chosen.

Explicitly deferred pending a separate product decision:

- Full Power Pivot parity
- DAX language implementation
- Power BI dataset connectivity
- Excel cube-function parity
- Arbitrary database credential and connection management

Exit criteria must be defined in a separate data-model roadmap before this milestone begins.

## Performance and Scale

Performance work starts with the kernel rather than being deferred until the UI exists.

- Run `npm run bench:pivot` with deterministic fixtures to baseline refresh across tall sources, wide sources, high-cardinality dimensions, and multiple measures.
- Track dependency-cycle preflight separately across generated-region area, source-formula volume, and transitive dependency depth.
- Track structural-edit cost separately with a deterministic approximately 40k-layout-cell PivotTable; keep fixture restoration outside each measured iteration and rerun this baseline before raising supported PivotTable sizes.
- Keep aggregation out of renderer frame construction and React render paths.
- Version source snapshots and pivot results so unchanged inputs do not recompute accidentally.
- Avoid materializing more combinations than the semantic result requires.
- Measure both refresh time and retained memory.
- Treat 50 ms as the maximum cooperative host task and 650 ms as the total-throughput regression ceiling for the deterministic 11,520-row nested-axis computation fixture.
- Drive PivotTable computation through the host-neutral job contract before choosing a browser worker or another scheduling implementation.
- Keep synchronous execution as a compatibility adapter only; it does not satisfy the 50 ms host-task budget for complex nested reports.
- Commit a result only after the full next result and footprint are valid.

## Error Model

Expose structured errors through workbook/session read models. Do not make React infer failures from missing output.

Initial error categories:

- Invalid or deleted source
- Missing or duplicate source headers
- Empty source
- Unsupported source shape
- Missing source field
- Invalid aggregation for source values
- Invalid filter or grouping configuration
- Destination collision
- Source/result overlap
- Result exceeds worksheet bounds
- Refresh failed
- Persisted definition version unsupported

Errors should include ids and ranges needed for session commands and renderer highlights, while app code supplies localized presentation text.

## Validation Strategy

### Workbook

Add tests for:

- Aggregation semantics and type handling.
- Source/schema resolution.
- Persistence and migration.
- Source and result revisions.
- Refresh success and failure.
- Generated-region value resolution and edit protection.
- Formula dependencies on generated values.
- Collision detection.
- Structural row, column, sheet, range, and table changes.
- Undo/redo transaction boundaries.

Run:

```sh
npm --workspace @msheet/workbook run test
```

### Session

Add tests under `packages/session/src/__tests__/` for:

- Field-list read models.
- Active PivotTable state.
- Command availability and dispatch.
- Filter, measure, layout, refresh, move, and delete commands.
- Undo/redo integration.
- Semantic selection and dialog read models.

Run:

```sh
npm --workspace @msheet/session run test
```

### Interaction

Add tests under `packages/interaction/src/__tests__/` for:

- Pivot cell and header intents.
- Keyboard navigation.
- Expand/collapse and field-menu invocation.
- Drag/drop field intent normalization where it is not purely DOM mechanics.

Run:

```sh
npm --workspace @msheet/interaction run test
```

### Renderer

Add tests under `packages/renderer/src/__tests__/` for:

- Generated-region layout.
- Semantic cell view models.
- Pane-aware placement and viewport clipping.
- Hit testing.
- Filter and expand/collapse anchors.
- Selection outlines.
- Layout changes and result resizing.

Run:

```sh
npm --workspace @msheet/renderer run test
```

### App

Add focused React tests and repo-local Bun.WebView smoke coverage for:

- Creating a PivotTable.
- Field-list drag/drop.
- Changing a measure.
- Filtering and refreshing.
- Collision and error presentation.
- Focus and keyboard behavior.
- Save/reload flows.

Use the repo-local `msheet-bun-webview` skill and run:

```sh
npm run test:webview
```

For broad milestone completion, also run:

```sh
npm run check
npm run build
```

## Cross-Milestone Correctness Matrix

Keep permanent regression fixtures that combine:

- Range and table sources.
- Numbers, strings, booleans, dates, blanks, errors, and mixed-type fields.
- Zero, one, and multiple row/column fields.
- Zero, one, and multiple measures.
- Filters before aggregation and filters based on aggregate values.
- Subtotals and grand totals.
- Layout changes.
- Grouping and refresh.
- Source schema changes.
- Formulas referencing generated values.
- Collisions with ordinary cells, tables, merged cells, spills, and other PivotTables.
- Save/load and undo/redo.

Add new capabilities to the shared matrix rather than testing every milestone only in isolation.

## Decisions Locked for the First Slice

- Sources: local rectangular range and local workbook table.
- Destination: new sheet or explicit existing-sheet anchor.
- Refresh: manual.
- First report layout: tabular.
- Initial aggregations: Sum, Count, Count Numbers, Average, Min, and Max.
- Initial totals: grand totals.
- Result representation: protected generated region with semantic metadata.
- Persistence: durable definition; local-source result may be rederived on load.
- Collision behavior: fail atomically and preserve the previous result.
- Editing: generated cells are selectable and copyable but not directly editable.
- Formula visibility: normal cell references can read generated values.
- UI ownership: session read models plus semantic commands; app owns only DOM mechanics and presentation.
- Package strategy: begin inside workbook/session/interaction/renderer boundaries; do not create a pivot package solely for organizational symmetry.

## Open Decisions Before Milestone 1

Resolve these through small design tests rather than app prototypes:

- Whether generated-region metadata should extend a general workbook region abstraction or use a PivotTable-specific index.
- How formula dependency aliases map generated coordinates back to a PivotTable result version.
- The exact precedence rules when structural edits move a source or destination through another generated region.
- Whether local filtered-out table rows participate in a PivotTable source by default.
- How range-backed stable field ids survive inserted, deleted, and reordered source columns.
- The serialized schema version and migration policy for PivotTable definitions.

## Excel Reference Surfaces

- [Create a PivotTable to analyze worksheet data](https://support.microsoft.com/en-us/excel/get-started/create-a-pivottable-to-analyze-worksheet-data)
- [Use the Field List to arrange fields in a PivotTable](https://support.microsoft.com/en-us/excel/get-started/use-the-field-list-to-arrange-fields-in-a-pivottable)
- [Overview of PivotTables and PivotCharts](https://support.microsoft.com/en-us/excel/overview-of-pivottables-and-pivotcharts)
- [Show different calculations in PivotTable value fields](https://support.microsoft.com/en-us/excel/show-different-calculations-in-pivottable-value-fields)
- [Calculate values in a PivotTable](https://support.microsoft.com/en-us/office/calculate-values-in-a-pivottable-11f41417-da80-435c-a5c6-b0185e59da77)
- [Use slicers to filter data](https://support.microsoft.com/en-us/excel/get-started/use-slicers-to-filter-data)
- [Work with PivotTables using the Excel JavaScript API](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-pivottables)
