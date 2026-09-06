import type { ChartSheetObjectSpec } from "../model/chart";
import type { ChartMatrixReadModel } from "./assemble-chart-matrix";
import type { CalculationBudget } from "../model/calculation-limits";
import type { Immutable } from "../internal/owned-data";

/** Classify unfiltered source roles; hiding a role must never promote another
 * source series into its place. Explicit role definitions take precedence. */
export function inferBubbleSourceRoles(chart: Immutable<ChartSheetObjectSpec>, source: Immutable<ChartMatrixReadModel> | null,
  budget: CalculationBudget) {
  if (!isImplicitBubbleSource(chart) || !source || source.series.length !== 3) return null;
  const [x, y, size] = source.series;
  if (x.values.length !== y.values.length || size.values.length !== y.values.length) return null;
  for (let index = 0; index < y.values.length; index++) {
    budget.charge("maxCellReads", 3);
    const points = [x.values[index], y.values[index], size.values[index]];
    const first = points[0];
    if (points.some(point => point.sheetId === null || point.sheetId !== first.sheetId || point.index !== first.index
      || (source.orientation === "columns" ? point.row !== first.row : point.col !== first.col))) return null;
  }
  return {x, y, size, presentationIndex: 1,
    spec: {...chart.series?.[1], sourceIndex: y.sourceIndex, style: chart.series?.[1]?.style ?? chart.seriesStyles?.[1]}};
}

export function isImplicitBubbleSource(chart: Immutable<ChartSheetObjectSpec>): boolean {
  return chart.type === "bubble" && chart.source?.kind === "range" && (!chart.series
    || chart.series.length === 3 && chart.series.every((spec, index) => spec.sourceIndex === index
      && !spec.valuesSource && !spec.xValuesSource && !spec.bubbleSizeSource));
}
