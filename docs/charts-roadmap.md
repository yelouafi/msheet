# Charts Roadmap

Updated: 2026-08-20

Status: Core milestones 0-3 and the PivotChart path are substantially
implemented; Bubble v1 is implemented, while the remaining advanced chart
types, analysis features, and sparklines remain open.

## Scope

This roadmap describes the path from no chart support to an Excel-parity-oriented chart platform in `msheet`.

The near-term product goal is not to clone every Excel chart option at once. It is to establish the durable architecture for floating sheet objects, range-bound chart data, chart editing, and live worksheet-driven rendering, then expand chart types and editing depth in clean slices.

Primary Excel reference surfaces:

- Create charts from selected worksheet data, recommended charts, and chart templates.
- Choose from Excel's available chart type catalog.
- Select chart data, add or edit series, and switch row/column orientation.
- Add chart elements such as titles, legends, axes, gridlines, data labels, trendlines, and error bars.
- Support PivotCharts and sparklines as adjacent but separate milestones.

## Architecture Targets

Charts should follow the repo's package boundaries:

- `packages/workbook`: durable chart and sheet-object model, persistence, structural range updates, chart source descriptors, and chart mutation commands that affect workbook state.
- `packages/session`: semantic chart commands and read models, active chart selection, chart source inference, command availability, chart editor read models, and undo/redo integration.
- `packages/charts`: headless chart render read models, chart-spec normalization for rendering, series/category/legend/axis derivation, default chart palettes, and plot mark models. It must stay DOM-free and React-free.
- `packages/renderer`: sheet-object placement view models, viewport visibility, hit testing, resize/move handles, and geometry for chart overlays.
- `apps/msheet`: React chart editor UI, DOM focus, pointer capture mechanics, localized presentation labels, and mechanical chart host rendering from chart render read models.
- `packages/core`: shared chart, sheet-object, anchor, source, and chart-spec types that need to be package-neutral.

Do not push React, DOM, browser APIs, or app localization below `apps/msheet`. Do not let app code infer chart data semantics from raw worksheet state; chart source inference belongs in session/workbook and chart placement belongs in renderer.

## Concept Map

```mermaid
flowchart TD
  A["Workbook cells, tables, named ranges"] --> B["Chart data source descriptor"]
  B --> C["Resolved chart data read model"]
  C --> D["Chart spec"]
  D --> E["@msheet/charts render read model"]
  E --> F["Floating sheet object view model"]
  F --> G["React chart host"]
  F --> H["Move, resize, select handles"]
  D --> I["Chart editor read model"]
  I --> J["Session chart commands"]
  J --> D
```

## Milestone 0: Sheet Objects Foundation

Build the reusable floating-object platform before chart-specific UI gets large.

Deliverables:

- Add persisted `sheetObjects` to workbook document state.
- Add a sheet-object kind for `chart`; keep room for future image, shape, comment, slicer, and embedded object kinds.
- Define anchors as sheet-relative placement, not raw screen pixels. A first version can use top-left cell plus offsets and a fixed width/height.
- Add z-order, object selection, delete, duplicate, move, and resize commands.
- Add structural edit behavior for anchored objects when rows or columns are inserted/deleted/resized.
- Add renderer view models for visible sheet objects and hit-test targets.
- Add app overlay rendering that mechanically renders objects from renderer view models.

Validation:

- Workbook tests for persistence, cloning, undo/redo, and structural transforms.
- Session tests for object selection and commands.
- Renderer tests for placement, viewport clipping, hit testing, and resize handles.
- App smoke test for selecting, moving, resizing, and deleting a placeholder chart object.

## Milestone 1: Charts v1 Over Ranges

Ship the first real chart flow over a single rectangular worksheet range.

Deliverables:

- Add `ChartSpec` and `ChartDataSource` types.
- Support a rectangular range source on one sheet.
- Infer categories, series names, and values from the selected range.
- Support `switchRowColumn`.
- Render chart objects that update when source cells change.
- Add `createChartFromSelection`, `updateChartSpec`, `updateChartSource`, and `deleteChart` commands.
- Add a compact chart editor panel.

Initial chart types:

- Column
- Bar
- Line
- Area
- Pie
- Doughnut
- Scatter

Initial chart elements:

- Chart title
- Legend
- Category axis
- Value axis
- Gridlines
- Data labels, basic value labels only

Non-goals for this milestone:

- Non-contiguous sources
- PivotCharts
- Combo charts
- Secondary axes
- Trendlines
- Error bars
- Chart sheets
- Full Excel style/theme gallery

## Milestone 2: Data-Bound Charts

Make charts spreadsheet-native instead of just range snapshots.

Current status:

- Implemented durable range, table, and named-range source descriptors.
- Implemented a durable PivotTable-result source descriptor keyed by PivotTable identity; ordinary charts resolve the report's latest generated region without becoming PivotCharts.
- Table sources use stable table and column ids, follow table renames, and expand with table rows.
- Named-range sources resolve through the current named-range definition and structural edits.
- Implemented explicit policies for hidden rows, hidden columns, filtered rows, and blank cells.
- The chart editor exposes range, table, and named-range source pickers, including stable table-column selection and totals-row policy.

Deliverables:

- Support table-backed sources.
- Support named-range-backed sources.
- Make table charts expand when table rows or columns are added.
- Decide and document filtered/hidden row behavior.
- Preserve chart source descriptors through copy/paste and sheet structural edits.
- Add source labels and reference highlights while editing chart data ranges.
- Add command descriptors for adding, removing, renaming, and reordering series.

Preferred source model:

```ts
type ChartDataSource =
  | { kind: "range"; sheetId: string; range: CellRange; orientation: "rows" | "columns" }
  | { kind: "table"; tableId: string; columnIds?: string[]; includeTotals?: boolean; orientation: "rows" | "columns" }
  | { kind: "namedRange"; name: string; orientation: "rows" | "columns" }
  | { kind: "pivotTableResult"; pivotTableId: string; orientation: "rows" | "columns" };
```

This model should stay semantic. The resolved values used for rendering can be a session/workbook read model, but the persisted source should keep pointing at workbook entities.

## Milestone 3: Everyday Excel Editing Parity

Bring the common Excel chart editing workflows into msheet.

Domain foundation implemented:

- Independent per-series X, Y, and bubble-size range references.
- Per-series chart type and primary/secondary axis assignment.
- Structured axis, legend, title, data-label, chart-area, plot-area, line, fill, marker, and palette specifications.
- Backward-compatible legacy title/visibility/color fields remain normalized and persisted.
- The chart editor exposes the durable source choices, independent series ranges, combo/axis assignment, per-series fill, outline, line, dash, transparency, and marker settings, value-axis bounds, number formats, logarithmic scales, crossing rules, category-axis settings, legend/data-label settings, data policies, and palette presets.
- Rendering consumes mixed column/line/area series, horizontal bar/line combinations, secondary-axis scatter overlays, dual-axis scatter series with independent numeric X and Y scales, straight scatter-series lines, per-series fill/line/marker presentation, independent primary/secondary value and category axes, explicit axis min/max/major unit, axis number formats, logarithmic scaling, explicit crossing baselines, category reversal/rotation, explicit scatter X values, positioned and overlay legends with plot-space reservation, composed and formatted data labels with per-chart positions, legend keys, percentages, and pie/doughnut callouts, blank-cell policy, hidden/filtered-row policy, title visibility, and chart palettes.
- The canonical XLSX codec preserves the supported per-series combinations,
  original series order, and primary/secondary axis pairs through multiple
  OOXML chart groups; Microsoft SDK and LibreOffice fixtures cover the same
  matrix.
- XLSX export regenerates formula-linked string/numeric chart caches from the
  current worksheet snapshot; import validates those caches but keeps formula
  references authoritative.
- Workbook-theme-linked, system, and preset solid chart colors plus DrawingML
  tint, shade, luminance-modulation, and luminance-offset transforms normalize
  to durable concrete-RGB chart styles with an explicit warning.
- DrawingML gradient fills normalize to midpoint RGB/transparency and percentage
  patterns normalize by deterministic foreground/background blending; both
  re-export as solid fills until native durable fill definitions are added.

Deliverables:

- Change chart type.
- Select Data panel/dialog.
- Add/edit/remove data series.
- Edit series name from a cell reference or literal.
- Edit category label range.
- Switch Row/Column.
- Toggle chart elements from the editor.
- Basic axis options: min, max, major unit, number format, label rotation.
- Basic style presets using workbook/chart theme colors.
- Per-series color and line options.
- Data labels with value, category name, series name, and percentage where applicable.

Chart element backlog:

- Title
- Subtitle, if we choose to support it as an msheet extension
- Legend
- Category axis
- Value axis
- Secondary axis
- Gridlines
- Data labels
- Data table
- Trendline
- Error bars

## Milestone 4: Advanced Chart Types

Expand toward Excel's broader chart catalog after the chart platform and editing model are stable.

Implemented:

- Mixed column/line/area combo charts.
- Horizontal bar/line combo charts with independent bottom/top value axes.
- Secondary-axis scatter overlays with independent numeric X scaling.
- Dual-axis scatter charts with independent primary/secondary numeric X and Y scaling.
- Straight scatter-series lines controlled by the per-series line style.
- Secondary value axes with independent automatic or explicit scaling.
- Optional top secondary category axes with independent ordering and label rotation.
- Bubble charts with independent X, Y, and size ranges, area-proportional
  radii, live cell updates, print rendering, native persistence, and classic
  SpreadsheetML import/export. Blank, nonnumeric, zero, and negative sizes are
  intentionally omitted; 3D, negative-bubble, custom-scale, and width-sized
  XLSX options normalize with compatibility warnings.

Priority order:

1. Histogram
2. Pareto
3. Waterfall
4. Funnel
5. Box and whisker
6. Radar
7. Stock
8. Treemap
9. Sunburst

Likely late or explicitly scoped:

- Surface charts
- 3D variants
- Map charts, because they require geography semantics and likely external data/service policy
- Chart templates
- Chart sheets

## Milestone 5: Analysis Features

Add higher-level analytical chart features once core charts are reliable.

Deliverables:

- Trendlines for line, scatter, and relevant bar/column charts.
- Error bars with standard error, percentage, standard deviation, and custom range inputs.
- Moving average trendlines.
- R-squared display where applicable.
- Log scale axes.
- Date axes.
- More complete missing/blank cell handling.
- Per-point formatting and label overrides.

## Milestone 6: PivotChart Path

Status: durable PivotCharts and the supported native OOXML binding are complete.

The PivotTable foundation and sequencing are tracked in the
[PivotTables Roadmap](./pivot-tables-roadmap.md).

Required foundations:

- [x] Pivot/data model: source table or range, fields, aggregations, grouping, filters, sort, and refresh.
- [x] Pivot output model: generated worksheet region or virtual read model.
- [x] Pivot field list UI.
- [x] Shared chart data-source contract that can point at pivot output.

PivotChart deliverables:

- [x] Create chart from pivot output.
- [x] Preserve chart relationship to pivot source, including workbook-owned
  `c:pivotSource` import/export for supported semantic PivotTables.
- [x] Update chart when pivot fields, filters, or refresh results change.
- [x] Add slicer and timeline controls as sheet objects.

The OOXML writer regenerates category/value references from the current
totals-free PivotChart projection, but those formulas are only a display
snapshot. Import binds by PivotTable identity and ignores stale formula
overrides. Scatter, non-contiguous, or semantically flattened PivotCharts remain
outside the export subset and warn. Microsoft Open XML SDK validation passes;
LibreOffice currently removes PivotCharts while retaining PivotTables on XLSX
resave.

## Sparklines

Sparklines should be tracked as a sibling milestone, not as floating charts.

Excel treats sparklines as small charts inside worksheet cells. In msheet, they belong closer to cell formatting and renderer cell painting than to sheet objects.

Sparkline v1:

- Line
- Column
- Win/loss
- Source range descriptor
- Destination cell or range
- High/low/first/last/negative marker colors
- Axis and empty-cell options later

## Suggested Build Sequence

1. Sheet Objects Foundation
2. Charts v1 Over Ranges
3. Data-Bound Charts
4. Everyday Excel Editing Parity
5. Advanced Chart Types
6. Analysis Features
7. PivotChart Path
8. Sparklines as a parallel renderer/cell-format track

## Validation Matrix

Match tests to the layer changed:

- Workbook model, persistence, chart sources, structural edits: `packages/workbook`.
- Shared chart/source/sheet-object types and helpers: `packages/core`.
- Chart commands and read models: `packages/session`.
- Placement, hit testing, resize handles, and object overlay view models: `packages/renderer`.
- React chart editor and overlay host: `apps/msheet`.
- Visual chart rendering: repo-local webview visual checks.

For boundary-touching chart slices, run the focused package tests plus `npm run check`.

## Open Product Decisions

- Should v1 charts render as SVG, canvas, or a hybrid?
- How much chart layout should `packages/charts` own before renderer needs chart-specific hit testing or canvas drawing?
- Should chart source resolution include formatted values or raw values by default?
- How should hidden rows, filtered rows, and hidden columns affect chart data?
- Should charts follow workbook theme colors or use a separate chart palette first?
- How much Excel chart style parity is needed before advanced chart types?
- Should embedded chart objects be allowed to overlap frozen panes and grid overlays?
- Should chart objects print/export with sheets in the first chart milestone?

## Reference Links

- [Create a chart from start to finish - Microsoft Support](https://support.microsoft.com/en-us/excel/get-started/create-a-chart-from-start-to-finish)
- [Available chart types in Office - Microsoft Support](https://support.microsoft.com/en-us/excel/available-chart-types-in-office)
- [Create a chart with recommended charts - Microsoft Support](https://support.microsoft.com/en-us/excel/create-a-chart-with-recommended-charts)
- [Add a data series to your chart - Microsoft Support](https://support.microsoft.com/en-us/office/add-a-data-series-to-your-chart)
- [Change how rows and columns of data are plotted in a chart - Microsoft Support](https://support.microsoft.com/en-us/office/change-how-rows-and-columns-of-data-are-plotted-in-a-chart-2be5cea4-715a-4637-9a67-73b99c8dc5e7)
- [Add, change, or remove error bars in a chart - Microsoft Support](https://support.microsoft.com/en-us/office/add-change-or-remove-error-bars-in-a-chart)
- [Use sparklines to show data trends - Microsoft Support](https://support.microsoft.com/en-us/excel/get-started/use-sparklines-to-show-data-trends)
- [Overview of PivotTables and PivotCharts - Microsoft Support](https://support.microsoft.com/en-us/office/overview-of-pivottables-and-pivotcharts-527c8fa3-02c0-445a-a2db-7794676bce96)
