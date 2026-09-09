import {assembleBubbleMatrix} from "./features/assemble-bubble-matrix";
import {readChartReferenceVectors} from "./features/chart-reference-vectors";
import {createCandidateChartReader} from "./create-candidate-chart-reader";
import {readCandidateChartSource} from "./read-candidate-chart-source";
import type {ChartSheetObjectSpec} from "./model/chart";
import type {WorkbookState} from "./model/workbook";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import type {Immutable} from "./internal/owned-data";

/** Classify the retained source once, before chart visibility or type projection. */
export function readChartSourceMatrix(state: Immutable<WorkbookState>, sheetId: string, chart: Immutable<ChartSheetObjectSpec>,
  limits: CalculationLimits, budget: CalculationBudget, retainedReader?: ReturnType<typeof createCandidateChartReader>) {
  if ((chart.type === "bubble" || chart.source?.kind === "range" && chart.source.layout === "bubble") && chart.source?.kind === "range" && chart.source.range) {
    const {range, sheetId, orientation} = chart.source, columns = orientation === "columns";
    const width = columns ? range.end.col - range.start.col + 1 : range.end.row - range.start.row + 1;
    if (width === 3 || width === 4) {
      const reader = retainedReader ?? createCandidateChartReader(state, limits, budget);
      const references = Array.from({length: width}, (_, offset) => ({sheetId, range: columns
        ? {start: {row: range.start.row, col: range.start.col + offset}, end: {row: range.end.row, col: range.start.col + offset}}
        : {start: {row: range.start.row + offset, col: range.start.col}, end: {row: range.start.row + offset, col: range.end.col}}}));
      const direct = assembleBubbleMatrix(readChartReferenceVectors(references, limits, budget, reader.readAreas), orientation, budget);
      if (direct) return direct;
    }
  }
  const source = chart.type === "bubble" && chart.source?.kind === "range" ? {...chart.source, layout: "bubble" as const} : chart.source;
  return source ? readCandidateChartSource(state, sheetId, source, {}, limits, budget) : null;
}
