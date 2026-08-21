# Bubble Chart v1 Contract and Resolution Blueprint

Updated: 2026-08-21

Status: bounded contract for the Bubble resolution refactor

This document is the rubric for stabilizing the existing Bubble chart
implementation. It does not add another chart milestone. The refactor is done
when the behavior below is owned by one workbook-level resolution pipeline,
the existing editor/rendering/XLSX coverage passes, and the invariants have
direct regression tests.

## Scope

Bubble v1 supports two authoring forms:

1. **Implicit source-layout inference** derives one Bubble series from an
   ordinary rectangular range selected as `chart.source`.
2. **Explicit per-series role mapping** stores X, Y, and size roles on
   `ChartSeriesSpec` using `xValuesSource`, `valuesSource`, and
   `bubbleSizeSource`. Y may instead use `sourceIndex` as a fallback into an
   ordinary configured chart source.

These forms must normalize to the same internal workbook-owned Bubble series
definition before visibility or presentation is applied.

This refactor does not add Bubble PivotCharts, two-dimensional role ranges,
per-point category ranges, per-point styles, 3D bubbles, negative-bubble
rendering, custom Bubble scale, width-based sizing, Bubble-size data labels,
or new chart-source kinds. Existing generic chart-source behavior remains
unchanged outside Bubble resolution.

## Durable authoring contract

### Implicit source layout

Implicit inference applies only when all of these are true:

- `chart.type` is `"bubble"` and the chart is not a PivotChart;
- `chart.source` is an ordinary range source;
- the source resolves, without visibility filtering, to exactly three aligned
  numeric value series;
- the source orientation is `"columns"` or `"rows"` and agrees with the
  resolved mapping; and
- `chart.series` is absent, or is the existing three-entry presentation-only
  form with `sourceIndex` values `0`, `1`, and `2` and no explicit X, Y, or
  size role range.

For column orientation, the supported conceptual layout is:

```text
[optional labels] | X | Y | size
```

For row orientation, it is the transpose:

```text
[optional labels]
X
Y
size
```

The general range mapper continues to determine whether a header band and a
category-label band exist. X is source series 0, Y is source series 1, size is
source series 2, and the effective Bubble series retains Y's `sourceIndex` of
`1`. A Y header supplies the inferred series name. Headerless data keeps all
points and does not invent a name cell.

The inferred role ranges are durable derived definitions: they come from the
unfiltered source bounds and mapping, not from visible cell lists. Inference
does not persist explicit role ranges merely because the chart is opened or
rendered. A semantic editor command that changes a role may materialize all
three derived ranges into explicit series configuration, as it does today.

If the implicit shape is not exactly recognized, the resolver does not guess a
different X/Y/size assignment.

### Explicit series roles

An explicit Bubble series is resolved independently from every other series.
Each role range must be one-dimensional: either one column or one row. X, Y,
and size ranges may:

- be vertical or horizontal;
- start at unrelated row or column offsets;
- reside on the same sheet or on different sheets; and
- have different declared lengths.

`valuesSource` is the explicit Y origin. When it is absent, `sourceIndex` may
provide Y from `chart.source`. An explicit `valuesSource` takes precedence
over `sourceIndex`; existing materialized configurations that contain both
continue to resolve to the same cells.

`name` takes precedence over `nameSource`, which takes precedence over an
available source-series label. Presentation-only properties (`color`,
`style`, `chartType`, and `axisGroup`) do not participate in role resolution.
Bubble v1 itself remains a Bubble-only, primary-axis series as enforced by the
existing combination capabilities.

### Incomplete editor states

Missing X, Y, or size is a valid durable editing state. The workbook and
session must retain the series, its present roles, name, and presentation while
the user clears and re-adds another role. In particular:

- a source-less series with only some explicit roles remains in the editor;
- a `sourceIndex` Y remains editable when its visible source cells are hidden;
- opening the editor while every data row is hidden still exposes the full
  declared or inferred ranges; and
- an incomplete series is not completed from `categorySource` or an unrelated
  global source.

An incomplete series has no renderable Bubble points until X, Y, and size are
all available. This is an empty-render state, not a reason to delete or rewrite
the durable series.

### Meaning of `chart.source`

For Bubble charts, `chart.source` is an inference and default-selection input,
not a universal runtime prerequisite.

- Implicit inference requires the ordinary range source described above.
- An explicit series whose Y comes from `sourceIndex` depends on that source
  for its Y role only.
- A series with explicit range roles does not depend on the existence,
  visibility, sheet, or shape of `chart.source`.
- If a configured source resolves to no visible data, the resolver still uses
  its unfiltered form for durable inference and source-index lookup. It must
  not return `null` before independently resolving explicit series.
- Failure or exclusion of one source-index series must not suppress a valid
  explicit series.

The current required `ResolvedChartData.source` field may temporarily carry a
configured source or compatibility provenance derived from an explicit Y
range. That output field must not be fed back into Bubble resolution as a
global authority. Changing the public field to optional is not required by
this refactor.

## Point alignment and visibility

### Logical index and range lengths

Role values are joined by zero-based logical position, not by worksheet row or
column number. For example, the first cell of an offset X range joins the first
cell of its Y and size ranges.

Declared ranges remain intact in the durable definition. Different lengths do
not cause padding, truncation, mutation, or an editor error. A renderable point
at logical index `i` requires an X, Y, and size value at `i`; unmatched trailing
role values therefore do not produce points.

Visibility also joins by logical index. If logical index `i` is excluded in
any role of a series, it is excluded from all roles of that series. This is why
an excluded first cell in a two-cell X range selects the second cells of
longer Y and size ranges instead of shifting their first values into the
point.

### Hidden and filtered cells

The `ChartDataOptions` flags exclude content only when set to `false`.
Resolution follows these rules:

- Implicit role definitions are always derived from the unfiltered source
  shape first. Hidden headers, a hidden category-label row/column, or hidden
  data cannot change X/Y/size inference.
- Visibility is then applied to the varying axis of the role ranges. A hidden
  or filtered position excludes that logical point.
- Hiding the fixed row of a horizontal role or the fixed column of a vertical
  role excludes that role, so the affected series has no visible points.
- Explicit X/Y/size visibility is evaluated on each reference's own sheet.
- Role visibility is series-local. Hiding series A's role cells cannot filter,
  reindex, or remove series B, including when A and B use different sheets.
- `categorySource`, when present, is a shared label range. Excluding one of its
  varying-axis positions excludes that logical position from the applicable
  Bubble points; it does not become a Bubble role.

The session editor consumes durable definitions and ignores visibility
exclusions when displaying or materializing ranges. Rendering consumes the
visibility-filtered projection.

## Category-label semantics

Bubble X coordinates are numeric X role values only. Category labels are
optional display metadata for point names and data labels.

- Implicit `[label | X | Y | size]` layouts may infer labels from the label
  band.
- `categorySource` overrides inferred labels.
- Explicit complete role mappings without labels use ordinal fallback strings
  (`"1"`, `"2"`, and so on) for the logical point span.
- A shorter category override is padded with ordinal fallbacks and a longer
  override is truncated to the Bubble point span, preserving current generic
  chart behavior.
- Numeric category labels remain labels. They are never promoted to a missing
  X role.

Per-series category-label arrays for multiple explicit series with different
local visibility masks are outside Bubble v1. The existing shared category
model remains the boundary for this refactor.

## Rendering contract

`packages/charts` receives resolved visible data and does not infer source
roles. A point is rendered only when:

- X and Y are numeric, nonblank values allowed by their numeric axes;
- size is numeric and strictly greater than zero; and
- all three values exist at the same logical position.

Blank, nonnumeric, zero, and negative sizes are omitted. A logarithmic axis
also omits nonpositive values on that axis. Bubble blank-cell mode remains a
gap even if another chart blank-cell policy is selected.

Radius is area-proportional: `radiusRatio = sqrt(size / largestRenderedSize)`,
using the largest currently renderable Bubble across the chart. X and Y use
numeric axes. Live cell changes, print rendering, series colors, fill, line,
and effective Y-source presentation continue through the existing chart render
read model. Presentation changes must never alter role selection, point
values, visibility, or cardinality.

## XLSX compatibility contract

The standalone `@msheet/xlsx` package owns SpreadsheetML syntax. The
`@msheet/workbook-xlsx` bridge maps formulas to the workbook-owned Bubble
definitions and owns compatibility diagnostics.

- Valid classic SpreadsheetML Bubble series import with X, Y, and size formulas
  preserves all three role references, including source-less and cross-sheet
  formulas.
- Complete explicit series export their declared X, Y, and size formulas.
- An implicitly inferred source exports the derived X, Y, and size formulas;
  re-import may normalize it to explicit role references without losing or
  adding a role.
- Headerless Bubble data exports without inventing a series-name formula.
- An incomplete series is never repaired by substituting numeric categories
  for X or synthesizing a size role. Because the supported XLSX Bubble model
  requires all three formulas, export omits the unsupported chart and returns
  a structured warning.
- Bubble category labels are not represented by the supported XLSX model.
  Export omits them and returns the existing structured warning.
- Bubble 3D, negative-bubble display, custom scale, width-based sizing, and
  Bubble-size data labels normalize to the supported 2D, positive-only,
  scale-100, area-sized, label-disabled form with compatibility warnings.
- Series order, role references, supported names, and supported styles remain
  stable. A colorless fill component must not erase an explicit series color.
- Scatter/Bubble PivotCharts remain unsupported by the existing export policy
  and warn rather than silently changing chart meaning.

Native `.msheet` persistence continues to preserve the durable chart spec,
including explicit role references and incomplete editor states. XLSX never
silently adds or removes an X, Y, or size role.

## Required invariants

These are direct test requirements, not review heuristics:

1. Presentation never changes resolved Bubble data.
2. Hiding or filtering series A cannot change series B.
3. Explicit roles never depend on global source visibility.
4. Categories never become X values.
5. Incomplete explicit series remain durable and editable.
6. XLSX never silently adds or removes X, Y, or size roles.

Additional existing guarantees remain in force: implicit row and column
inference are equivalent under transpose; visibility never changes inferred
durable ranges; role values align by logical point position; and only complete,
valid, positive-size points render.

## Canonical workbook-owned pipeline

Add one format-neutral Bubble resolver in `packages/workbook`, adjacent to the
existing chart data resolver. It should accept a normalized
`ChartSheetObjectSpec`, host-sheet context, cell/source resolution callbacks,
and effective data options. Its internal result should separate definitions
from presentation:

```ts
type BubbleRoleOrigin =
  | { kind: "range"; reference: ChartRangeReference }
  | { kind: "sourceSeries"; sourceIndex: number };

interface ResolvedBubbleSeriesDefinition {
  specIndex: number;
  sourceIndex?: number;
  name: /* literal, cell, source-label, or fallback origin */;
  roles: {
    x?: /* origin plus unfiltered cells and values */;
    y?: /* origin plus unfiltered cells and values */;
    size?: /* origin plus unfiltered cells and values */;
  };
  presentation: /* normalized series presentation only */;
}

interface ResolvedBubbleChart {
  durable: {
    categories: /* unfiltered inferred/explicit label definition */;
    series: ResolvedBubbleSeriesDefinition[];
  };
  visible: {
    categories: ResolvedChartLabel[];
    series: ResolvedChartSeries[];
  };
  provenance?: ChartDataSource;
}
```

The exact internal type names may differ, but the separation may not. Missing
roles must be represented as missing fields, not dropped series.

The pipeline order is fixed:

1. Normalize the chart and classify implicit versus explicit authoring.
2. Resolve the configured source without exclusions only if inference or a
   source-index role needs it.
3. Materialize internal durable role origins and labels without mutating the
   persisted chart.
4. Resolve every series' X/Y/size roles independently and retain incomplete
   definitions.
5. Build per-series logical visibility indexes from each role's own sheet and
   the shared category-label mask.
6. Project complete visible series to the existing `ResolvedChartData` shape.
7. Apply presentation after the data projection.

`SpreadsheetEngine.getResolvedChartData` delegates Bubble charts to this
pipeline. The session receives the durable definitions through a narrow
workbook API and stops reconstructing them from visible data. The XLSX bridge
uses the same format-neutral definitions for role formula selection and cache
generation. `packages/charts`, `packages/renderer`, and React consume outputs
mechanically and do not resolve spreadsheet roles.

This removes the current duplicate `deriveExplicitBubbleSource` helpers and
the session-side inferred-range recovery as sources of truth. A synthetic
range may remain only as compatibility provenance in `ResolvedChartData`; it
must not drive resolution.

## Sequential implementation plan

Implement these stages in order. Each stage must preserve unrelated worktree
changes and keep its focused validation green before the next begins.

### Stage 1: Freeze workbook behavior with invariant tests

- Add workbook regressions for the six required invariants.
- Include the known case where a configured source is fully hidden while a
  complete explicit series on another sheet remains visible.
- Cover column and row inference, same- and cross-sheet explicit roles,
  incomplete roles, mismatched lengths, fixed-axis hiding, varying-axis
  hiding/filtering, and independent multi-series visibility.
- Do not change production behavior in this stage except to make test fixtures
  reusable.

### Stage 2: Introduce the canonical workbook resolver

- Add the internal durable/visible Bubble result and mode classifier.
- Route Bubble `getResolvedChartData` through it before generic source
  resolution can return `null`.
- Preserve the existing public `ResolvedChartData` result and presentation.
- Delete Bubble-only source derivation, inference, and visibility branches from
  `applyChartConfiguration` only after equivalent tests pass.
- Keep non-Bubble and PivotChart paths untouched.

### Stage 3: Make session editing consume durable definitions

- Expose a narrow workbook query for durable Bubble series definitions.
- Replace `getUnfilteredBubbleDataOptions`,
  `getInferredBubbleSeriesContext`, and cell-list-to-range reconstruction with
  that query.
- Keep implicit presentation edits on the Y source series.
- Keep clearing/re-adding roles, hidden-all-data editing, cross-sheet sheet IDs,
  name preservation, and undo/redo behavior unchanged.

### Stage 4: Make XLSX export consume the canonical definitions

- Use the workbook resolver's durable role origins for implicit and explicit
  Bubble formula generation.
- Remove the workbook-XLSX copy of explicit-source derivation and any duplicate
  implicit role selection.
- Keep standalone SpreadsheetML parsing/writing in `packages/xlsx`.
- Preserve every existing warning and round-trip policy in this document.

### Stage 5: Verify rendering and app integration

- Confirm `packages/charts` still receives complete visible role arrays and
  performs only numeric-axis, positive-size, radius, label, and style work.
- Change renderer or app code only if the canonical output exposes a confirmed
  integration regression; do not move resolution into either layer.
- Run the two existing Bubble DOM/WebView flows, including live size changes,
  inferred editor ranges, and hidden-row behavior.

### Stage 6: Remove compatibility scaffolding and validate broadly

- Remove unused duplicate helpers and obsolete Bubble branches.
- Run boundary checks and focused builds.
- Review the final diff against this document; unrelated chart cleanup and new
  Bubble features are explicitly deferred.

## Validation matrix

| Layer | Required coverage | Command |
| --- | --- | --- |
| Workbook | canonical resolution, invariants, visibility, role alignment | `npm --workspace @msheet/workbook run test` |
| Session | durable editor ranges, incomplete states, materialization, undo/redo | `npm --workspace @msheet/session run test` |
| Charts | positive-size rendering, numeric axes, radius, Y-source style | `npm --workspace @msheet/charts run test` |
| Native format | lossless durable role references | `npm --workspace @msheet/msheet-format run test` |
| XLSX bridge | implicit/explicit/cross-sheet/headerless/incomplete diagnostics | `npm --workspace @msheet/workbook-xlsx run test` |
| Standalone XLSX | Bubble XML formulas and normalization warnings | `npm --workspace @msheet/xlsx run test` |
| App DOM | editor authoring and live-update integration | `npm --workspace @msheet/app run test -- Spreadsheet.charts.dom.test.tsx` |
| Real browser | Bubble creation and inferred-role UI flows | `cd apps/msheet && bun test ./tests/webview/smoke-charts.test.ts` |
| Boundaries | package ownership and omitted-argument audit | `npm run check` |
| Builds | all touched package type boundaries | `npm run build` |

The final implementation gate is all required commands passing plus
`git diff --check`. External XLSX/LibreOffice lanes are required only if the
standalone SpreadsheetML representation changes; reusing the existing record
shape in the workbook bridge does not require broadening to that lane.

## Deliberately unresolved outside this refactor

The current shared `categories` array cannot express distinct category-label
sequences for multiple explicit Bubble series after different series-local
visibility exclusions. No existing Bubble test promises that model. This
refactor must preserve current behavior and must not invent a per-series label
schema. If that product behavior is later required, it needs a separately
scoped core/render read-model change.
