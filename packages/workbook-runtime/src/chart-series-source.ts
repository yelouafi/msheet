import type {ChartRangeReference, ChartSeriesSpec, ChartSheetObjectSpec} from "./model/chart";
import type {Immutable} from "./internal/owned-data";

export const chartSeriesRangeReferenceKeys = ["sourceLine", "valuesSource", "xValuesSource", "bubbleSizeSource"] as const;
export function chartUsesSourceIndex(chart: Immutable<ChartSheetObjectSpec>): boolean {
  return Boolean(chart.pivotChart || chart.type === "bubble" || chart.source?.kind === "range" && chart.source.layout === "bubble");
}
/** Extents transport the line through edits; only sheet and series coordinate identify it. */
export function chartSourceLineIdentity(reference: Immutable<ChartRangeReference>, orientation?: "rows" | "columns") {
  const areas = reference.areas ?? [reference.range!];
  const axis: "row" | "col" = orientation === "rows" ? "row" : orientation === "columns" ? "col"
    : areas.every(area => area.start.col === areas[0].start.col && area.end.col === areas[0].start.col) ? "col" : "row";
  const coordinate = areas[0].start[axis];
  if (!areas.every(area => area.start[axis] === coordinate && area.end[axis] === coordinate))
    throw new TypeError("A chart source line must occupy one series-axis coordinate.");
  return {sheetId: reference.sheetId, axis, coordinate};
}
/** First in matrix order wins when a multi-area source repeats a physical line. */
export function resolveChartSeriesSource<T extends {readonly sourceIndex?: number; readonly valuesSource?: Immutable<ChartRangeReference>; readonly sourceLines?: readonly Immutable<ChartRangeReference>[]}>(
  spec: Immutable<ChartSeriesSpec>, sources: readonly T[] | undefined, orientation?: "rows" | "columns"): T | undefined {
  if (!spec.sourceLine) return spec.sourceIndex === undefined ? undefined : sources?.find(source => source.sourceIndex === spec.sourceIndex);
  const identity = chartSourceLineIdentity(spec.sourceLine, orientation);
  return sources?.find(source => {
    return (source.sourceLines ?? (source.valuesSource ? [source.valuesSource] : [])).some(reference => {
      if (reference.sheetId !== identity.sheetId) return false;
      const areas = reference.areas ?? [reference.range!];
      return areas.length > 0 && areas.every(area => area.start[identity.axis] === identity.coordinate && area.end[identity.axis] === identity.coordinate);
    });
  });
}

/** Source-bound identities retire with their source. Explicit vectors and Pivot
 * ordinals have independent lifetimes. All source-removal walkers use this rule. */
export function detachChartSource(chart: Immutable<ChartSheetObjectSpec>): Immutable<ChartSheetObjectSpec> {
  const {source: _source, ...rest} = chart;
  return {...rest, ...(chart.series && !chart.pivotChart ? {series: chart.series.filter(series =>
    series.valuesSource || !series.sourceLine && series.sourceIndex === undefined)} : {})};
}
