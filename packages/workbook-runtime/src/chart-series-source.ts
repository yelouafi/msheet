import {normalizeBounds} from "@msheet/core/bounds";
import type {CellCoord, CellRange} from "@msheet/core/types";
import type {ChartDataSource, ChartRangeReference, ChartSeriesSpec, ChartSheetObjectSpec} from "./model/chart";
import type {Immutable} from "./internal/owned-data";

export const chartSeriesRangeReferenceKeys = ["sourceLine", "valuesSource", "xValuesSource", "bubbleSizeSource"] as const;
export function chartUsesSourceIndex(chart: Immutable<ChartSheetObjectSpec>): boolean {
  return Boolean(chart.pivotChart || chart.type === "bubble" || chart.source?.kind === "range" && chart.source.layout === "bubble");
}
/** Extents transport the line through edits; only sheet and series coordinate identify it. */
export function chartSourceLineIdentity(reference: Immutable<ChartRangeReference>, orientation: "rows" | "columns") {
  const axis: "row" | "col" = orientation === "rows" ? "row" : "col";
  if (!reference.range || reference.areas !== undefined || reference.range.start[axis] !== reference.range.end[axis]) return undefined;
  return {sheetId: reference.sheetId, axis, coordinate: reference.range.start[axis]};
}
export type ChartLinePoint = {readonly sheetId: string | null; readonly row: number | null; readonly col: number | null};
/** Ignore sparse slots and other sheets, but require a real point on this sheet.
 * All resolution paths use the same physical-line predicate. */
export function chartSourceLineMatchesPoints(identity: NonNullable<ReturnType<typeof chartSourceLineIdentity>>,
  points: Iterable<ChartLinePoint>, visit?: () => void): boolean {
  let real = false;
  for (const point of points) {
    visit?.();
    if (point.sheetId !== identity.sheetId || point.row === null || point.col === null) continue;
    real = true;
    if (point[identity.axis] !== identity.coordinate) return false;
  }
  return real;
}
/** First in matrix order wins when a multi-area source repeats a physical line. */
export function resolveChartSeriesSource<T extends {readonly sourceIndex?: number; readonly valuesSource?: Immutable<ChartRangeReference>; readonly sourceLines?: readonly Immutable<ChartRangeReference>[]}>(
  spec: Immutable<ChartSeriesSpec>, sources: readonly T[] | undefined, orientation?: "rows" | "columns"): T | undefined {
  if (!spec.sourceLine) return spec.sourceIndex === undefined ? undefined : sources?.find(source => source.sourceIndex === spec.sourceIndex);
  if (!orientation) return undefined;
  const identity = chartSourceLineIdentity(spec.sourceLine, orientation);
  if (!identity) return undefined;
  return sources?.find(source => chartSourceLineMatchesPoints(identity, sourceLinePoints(source.sourceLines ?? (source.valuesSource ? [source.valuesSource] : []))));
}
function* sourceLinePoints(references: readonly Immutable<ChartRangeReference>[]) {
  for (const reference of references) for (const area of reference.areas ?? (reference.range ? [reference.range] : [])) {
    yield {sheetId: reference.sheetId, ...area.start};
    yield {sheetId: reference.sheetId, ...area.end};
  }
}

/** A category line crosses the series axis, so its identity coordinate is on the other
 * axis. Charts with a cell source (range, table, name) key category styles by line.
 * PivotCharts, charts on a PivotTable result (a refresh rewrites its rows) and
 * sourceless charts keep positional styles. Bubble role inference does not change
 * which cells a category occupies, so Bubble charts use lines too. */
export function chartCategoryLineOrientation(chart: Immutable<Pick<ChartSheetObjectSpec, "pivotChart" | "source">>): "rows" | "columns" | undefined {
  // PivotCharts always read a PivotTable result, so the source kind covers them.
  if (!chart.source || chart.source.kind === "pivotTableResult") return undefined;
  return chart.source.orientation === "columns" ? "rows" : "columns";
}
/** One key per category line: its sheet and category-axis coordinate. */
export function chartCategoryLineKey(line: Immutable<ChartRangeReference>, orientation: "rows" | "columns"): string | undefined {
  const identity = chartSourceLineIdentity(line, orientation);
  return identity && JSON.stringify([identity.sheetId, identity.coordinate]);
}
/** Projection can land two lines on one coordinate; the first authored entry keeps it. */
export function dedupeChartCategoryLines<T extends {readonly sourceLine?: Immutable<ChartRangeReference>}>(styles: readonly T[], orientation: "rows" | "columns"): T[] {
  const seen = new Set<string>();
  return styles.filter(style => {
    const key = style.sourceLine && chartCategoryLineKey(style.sourceLine, orientation);
    if (key === undefined) return true;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}
/** Rectangles covered by a chart source; category identity only reads cells inside them. */
export type ChartSourceBounds = readonly Immutable<{readonly sheetId: string; readonly range: CellRange}>[];
export function chartRangeSourceBounds(source: Immutable<ChartDataSource> | undefined): ChartSourceBounds {
  if (source?.kind !== "range") return [];
  return (source.areas ?? (source.range ? [source.range] : [])).map(range => ({sheetId: source.sheetId, range}));
}
function inChartSourceBounds(bounds: ChartSourceBounds, sheetId: string, start: CellCoord, end = start) {
  return bounds.some(({sheetId: id, range}) => {
    const {topLeft, bottomRight} = normalizeBounds(range);
    return id === sheetId && start.row <= bottomRight.row && end.row >= topLeft.row && start.col <= bottomRight.col && end.col >= topLeft.col;
  });
}
/** A category occupies its label cell and every represented series' value at its index,
 * counting only cells inside the chart source: labels or values authored elsewhere
 * (category overrides, added or re-pointed series) never decide its identity. Resolving
 * and authoring both read these points. */
export function chartDataCategoryPoints(data: {readonly categories: readonly {readonly index: number; readonly cell: ChartLinePoint | null}[];
  readonly series: readonly {readonly points: readonly {readonly index: number; readonly y: {readonly cell: ChartLinePoint | null}}[]}[]},
  bounds: ChartSourceBounds, visit?: () => void) {
  const points = new Map<number, ChartLinePoint[]>(data.categories.map(category => [category.index, []]));
  const add = (index: number, cell: ChartLinePoint | null) => {
    visit?.();
    if (cell?.sheetId != null && cell.row !== null && cell.col !== null && inChartSourceBounds(bounds, cell.sheetId, cell as CellCoord)) points.get(index)?.push(cell);
  };
  for (const category of data.categories) add(category.index, category.cell);
  for (const series of data.series) for (const point of series.points) add(point.index, point.y.cell);
  return points;
}
/** The authored category-style entry for each category index of a chart keyed by line.
 * Every consumer resolves through this predicate: a line entry styles the first
 * category, in order, whose real points all lie on its line.
 * Decoded lines are unique and a category lies on one line, so no two entries share one. */
export function resolveChartCategoryStyles(chart: Immutable<Pick<ChartSheetObjectSpec, "pivotChart" | "source" | "categoryStyles">>,
  categories: readonly {readonly index: number; readonly points: readonly ChartLinePoint[]}[], visit?: () => void): ReadonlyMap<number, number> {
  const result = new Map<number, number>(), orientation = chartCategoryLineOrientation(chart);
  if (orientation) (chart.categoryStyles ?? []).forEach((style, presentationIndex) => {
    const identity = style.sourceLine ? chartSourceLineIdentity(style.sourceLine, orientation) : undefined;
    const category = identity && categories.find(category => chartSourceLineMatchesPoints(identity, category.points, visit));
    if (category) result.set(category.index, presentationIndex);
  });
  return result;
}
/** Category styles a chart keeps when its source is replaced: lines that still style a
 * category of the new source (`resolve` reads the new chart's categories). A changed
 * category axis or a reset clears lines; positional styles survive only between
 * positional charts. */
export function retainChartCategoryStyles(previous: Immutable<ChartSheetObjectSpec>, next: Immutable<ChartSheetObjectSpec>,
  resolve: (chart: Immutable<ChartSheetObjectSpec>) => ReadonlyMap<number, number>): Immutable<ChartSheetObjectSpec> {
  const {categoryStyles, ...rest} = next, orientation = chartCategoryLineOrientation(next);
  if (!categoryStyles?.length) return next;
  let kept: typeof categoryStyles = [];
  if (orientation === chartCategoryLineOrientation(previous)) {
    if (!orientation) kept = categoryStyles.filter(style => !style.sourceLine);
    else {
      const lines = dedupeChartCategoryLines(categoryStyles.filter(style => style.sourceLine && chartCategoryLineKey(style.sourceLine, orientation)), orientation);
      const resolved = new Set(resolve({...next, categoryStyles: lines}).values());
      kept = lines.filter((_, index) => resolved.has(index));
    }
  }
  return kept.length ? {...rest, categoryStyles: kept} : rest;
}
/** The line a new style for this category would persist: its source points' extent on
 * the first point's sheet, when that extent is one category-axis coordinate. */
export function chartCategorySourceLine(chart: Immutable<Pick<ChartSheetObjectSpec, "pivotChart" | "source">>, points: readonly ChartLinePoint[]): Extract<ChartRangeReference, {range: object}> | undefined {
  const orientation = chartCategoryLineOrientation(chart);
  const first = points.find(point => point.sheetId !== null && point.row !== null && point.col !== null);
  if (!orientation || !first) return undefined;
  const start = {row: first.row!, col: first.col!}, end = {...start};
  for (const point of points) {
    if (point.sheetId !== first.sheetId || point.row === null || point.col === null) continue;
    start.row = Math.min(start.row, point.row); start.col = Math.min(start.col, point.col);
    end.row = Math.max(end.row, point.row); end.col = Math.max(end.col, point.col);
  }
  const reference = {sheetId: first.sheetId!, range: {start, end}};
  return chartSourceLineIdentity(reference, orientation) ? reference : undefined;
}

/** Source-bound identities retire with their source. Explicit vectors and Pivot
 * ordinals have independent lifetimes. All source-removal walkers use this rule. */
export function detachChartSource(chart: Immutable<ChartSheetObjectSpec>): Immutable<ChartSheetObjectSpec> {
  const {source: _source, categoryStyles, ...rest} = chart;
  const positional = categoryStyles?.filter(style => !style.sourceLine);
  return {...rest, ...(chart.series && !chart.pivotChart ? {series: chart.series.filter(series =>
    series.valuesSource || !series.sourceLine && series.sourceIndex === undefined)} : {}),
  ...(positional?.length ? {categoryStyles: positional} : {})};
}
