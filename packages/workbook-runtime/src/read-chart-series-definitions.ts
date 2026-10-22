import {chartSourceLineIdentity, resolveChartSeriesSource} from "./chart-series-source";
import {chartVectorReference} from "./features/chart-vector-reference";
import {readCandidateChartSeriesName} from "./read-candidate-chart-series-name";
import {ownData, type Immutable} from "./internal/owned-data";
import {readChartSourceMatrix} from "./read-chart-source-matrix";
import {inferBubbleSourceRoles, isImplicitBubbleSource} from "./features/infer-bubble-source-roles";
import type {ChartSeriesSpec, ChartSheetObjectSpec, ChartRangeReference} from "./model/chart";
import type {WorkbookState} from "./model/workbook";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";

export interface WorkbookChartSeriesDefinitions {
  readonly kind: "ordinary" | "pivot";
  readonly inferred: boolean;
  /** Complete authored order, including hidden and currently unrepresented series. */
  readonly series: readonly Immutable<ChartSeriesSpec>[];
  /** Resolved ordinary labels in complete definition order, including dormant series. */
  readonly seriesNames?: readonly string[];
  /** The logical Bubble series is presented by the Y slot in the three retained roles. */
  readonly implicitBubblePresentationIndex: number | null;
  /** Raw source vectors before visibility or presentation selection. Per-sheet
   * identity references follow first-real-point order; valuesSource requires one sheet. */
  readonly sourceSeries?: readonly Immutable<Pick<ChartSeriesSpec, "sourceIndex" | "valuesSource" | "nameSource"> & {name: string; sourceLines?: readonly ChartRangeReference[]}>[];
  readonly sourceCategorySource?: Immutable<ChartRangeReference>;
  readonly implicitBubbleRoles?: Immutable<Pick<ChartSeriesSpec, "valuesSource" | "xValuesSource" | "bubbleSizeSource" | "nameSource">>;
}
export function readChartSeriesDefinitions(state: Immutable<WorkbookState>, sheetId: string, chart: Immutable<ChartSheetObjectSpec>,
  limits: CalculationLimits, budget: CalculationBudget, options: {readonly includeSource?: boolean} = {}): Immutable<WorkbookChartSeriesDefinitions> {
  if (chart.pivotChart) return ownData({kind: "pivot", inferred: false, series: chart.series ?? [], implicitBubblePresentationIndex: null});
  // Conversion needs inherited category vectors even when values are explicit.
  if (!options.includeSource && chart.series && chart.series.every(series => series.sourceIndex === undefined && !series.sourceLine) && !isImplicitBubbleSource(chart)
    && !(chart.source?.kind === "range" && chart.source.layout === "bubble"))
    return ownData({kind: "ordinary", inferred: false, series: chart.series,
      seriesNames: chart.series.map((spec, index) => spec.name ?? readCandidateChartSeriesName(state, spec, budget) ?? `Series ${index + 1}`),
      implicitBubblePresentationIndex: null});
  const source = readChartSourceMatrix(state, sheetId, chart, limits, budget);
  const bubble = inferBubbleSourceRoles(chart, source, budget);
  const series: readonly Immutable<ChartSeriesSpec>[] = chart.series ?? (source?.series ?? []).map(series => {
    budget.charge("maxMaterializedCells", 1);
    return {sourceIndex: series.sourceIndex, ...(chart.seriesStyles?.[series.sourceIndex] ? {style: chart.seriesStyles[series.sourceIndex]} : {})};
  });
  const sourceSeries = source?.series.map(series => {
    budget.charge("maxMaterializedCells", 1);
    const real = series.values.filter(value => {budget.charge("maxCellReads", 1); return value.sheetId !== null && value.row !== null && value.col !== null;});
    const sheets = new Map<string, typeof real>();
    for (const point of real) {
      budget.charge("maxCellReads", 1);
      const points = sheets.get(point.sheetId!) ?? [];
      points.push(point); sheets.set(point.sheetId!, points);
    }
    return {sourceIndex: series.sourceIndex, name: series.name,
      sourceLines: [...sheets.values()].flatMap(points => {
        const first = points[0], start = {row: first.row!, col: first.col!}, end = {...start};
        for (const point of points) {
          budget.charge("maxCellReads", 1);
          start.row = Math.min(start.row, point.row!); start.col = Math.min(start.col, point.col!);
          end.row = Math.max(end.row, point.row!); end.col = Math.max(end.col, point.col!);
        }
        budget.charge("maxMaterializedCells", 1);
        const reference = {sheetId: first.sheetId!, range: {start, end}};
        return chart.source && chartSourceLineIdentity(reference, chart.source.orientation) ? [reference] : [];
      }),
      ...(real.length && real.every(value => value.sheetId === real[0].sheetId)
        ? {valuesSource: chartVectorReference(real, budget)} : {}),
      ...(series.label.source ? {nameSource: {sheetId: series.label.source.sheetId,
        cell: {row: series.label.source.row, col: series.label.source.col}}} : {})};
  });
  const sourceCategorySource = source?.categories.length && source.categories.every(category => category.source && category.source.sheetId === source.categories[0].source?.sheetId)
    ? chartVectorReference(source.categories.map(category => {
      budget.charge("maxMaterializedCells", 1);
      return {...category.source!, index: category.index, numericValue: null};
    }), budget) : undefined;
  return ownData({kind: "ordinary", inferred: !chart.series, series,
    seriesNames: series.map((spec, index) => spec.name ?? readCandidateChartSeriesName(state, spec, budget)
      ?? resolveChartSeriesSource(spec, sourceSeries, chart.source?.orientation)?.name ?? `Series ${index + 1}`),
    ...(sourceSeries ? {sourceSeries} : {}), ...(sourceCategorySource ? {sourceCategorySource} : {}),
    implicitBubblePresentationIndex: bubble?.presentationIndex ?? null,
    ...(bubble ? {implicitBubbleRoles: {
      valuesSource: chartVectorReference(bubble.y.values, budget),
      xValuesSource: chartVectorReference(bubble.x.values, budget),
      bubbleSizeSource: chartVectorReference(bubble.size.values, budget),
      ...(bubble.y.label.source ? {nameSource: {sheetId: bubble.y.label.source.sheetId,
        cell: {row: bubble.y.label.source.row, col: bubble.y.label.source.col}}} : {}),
    }} : {})});
}
