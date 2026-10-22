import type {ChartRangeReference, ChartSeriesSpec, ChartSheetObjectSpec} from "./model/chart";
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
type ChartLinePoint = {readonly sheetId: string | null; readonly row: number | null; readonly col: number | null};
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

/** Source-bound identities retire with their source. Explicit vectors and Pivot
 * ordinals have independent lifetimes. All source-removal walkers use this rule. */
export function detachChartSource(chart: Immutable<ChartSheetObjectSpec>): Immutable<ChartSheetObjectSpec> {
  const {source: _source, ...rest} = chart;
  return {...rest, ...(chart.series && !chart.pivotChart ? {series: chart.series.filter(series =>
    series.valuesSource || !series.sourceLine && series.sourceIndex === undefined)} : {})};
}
