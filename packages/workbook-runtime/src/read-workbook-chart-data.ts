import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { chartPointCell } from "./features/chart-reference-vectors";
import type { ChartSheetObjectSpec } from "./model/chart";
import type { WorkbookChartData, WorkbookChartSample } from "./model/chart-read";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { ownData, type Immutable } from "./internal/owned-data";
import { readCandidateChartData } from "./read-candidate-chart-data";
import { readCandidatePivotChart } from "./read-candidate-pivot-chart";
import type { ChartReferencePoint } from "./features/chart-reference-vectors";

/** Normalize ordinary and semantic Pivot samples without fabricating coordinates
 * for missing intersections. Display geometry remains a renderer concern. */
export function readWorkbookChartData(state: Immutable<WorkbookState>, sheetId: string, chart: Immutable<ChartSheetObjectSpec>,
  limits: CalculationLimits, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend): Immutable<WorkbookChartData> | null {
  const chartType = chart.type ?? "column";
  if (chart.pivotChart) {
    if (chart.source?.kind !== "pivotTableResult") return null;
    const data = readCandidatePivotChart(state, chart.source.pivotTableId, budget, chart, numericBackend);
    if (!data) return null;
    const first = chart.series?.[0];
    const selected = first?.semanticKey !== undefined
      ? data.series.find(series => series.semanticKey === first.semanticKey)
      : first?.sourceIndex !== undefined && !first.valuesSource && !first.xValuesSource && !first.bubbleSizeSource && !first.nameSource
        ? data.series.find(series => series.sourceIndex === first.sourceIndex)
        : data.series[0];
    const series = chartType === "pie" ? selected ? [selected] : [] : data.series;
    budget.charge("maxMaterializedCells", data.categories.length + series.length);
    return ownData({kind: "pivot", chartType,
      pivot: {id: data.pivotId, sourceRevision: data.sourceRevision, resultRevision: data.resultRevision},
      categories: data.categories.map(category => ({index: category.index, text: category.text, semanticKey: category.key, cell: null})),
      series: series.map(series => {
        budget.charge("maxMaterializedCells", series.points.length);
        return {...series, chartType: series.chartType ?? chartType, points: series.points.map(point => {
          budget.charge("maxCellReads", 1);
          return {index: point.index, y: {value: point.value, numericValue: point.numericValue, cell: point.cell}};
        })};
      })});
  }
  const data = readCandidateChartData(state, sheetId, chart, limits, budget);
  if (!data) return null;
  const sample = (point: Immutable<ChartReferencePoint>): WorkbookChartSample => {
    budget.charge("maxMaterializedCells", 1);
    const source = chartPointCell(point);
    return {value: point.cell?.value ?? null, numericValue: point.numericValue, cell: source ? {sheetId: source.sheetId, row: source.row, col: source.col} : null};
  };
  budget.charge("maxMaterializedCells", data.categories.length + data.series.length);
  return ownData({kind: "ordinary", chartType, categories: data.categories.map(category => ({index: category.index, text: category.text,
    cell: category.source ? {sheetId: category.source.sheetId, row: category.source.row, col: category.source.col} : null})),
    series: data.series.map(series => {
      budget.charge("maxMaterializedCells", series.points.length);
      return {...series, points: series.points.map(point => {
        budget.charge("maxCellReads", 1);
        return {index: point.index, y: sample(point.y), ...(point.x ? {x: sample(point.x)} : {}), ...(point.bubbleSize ? {bubbleSize: sample(point.bubbleSize)} : {})};
      })};
    })});
}
