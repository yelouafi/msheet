import type { ChartDataOptions } from "@msheet/core/types";
import type { ChartDataSource } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { ownData, type Immutable } from "./internal/owned-data";
import { decodeDocumentChartRange } from "./features/document-chart-source";
import { selectChartRangeAxes } from "./features/chart-range-axes";
import { readCandidateChartMatrix } from "./read-candidate-chart-matrix";

/** Range source membership, including sparse unions. Missing axis intersections
 * become semantic null samples and are never read as worksheet cells. */
export function readCandidateRangeChart(input: Immutable<WorkbookState>, source: Immutable<Extract<ChartDataSource, {kind: "range"}>>,
  options: Immutable<ChartDataOptions>, limits: CalculationLimits, budget: CalculationBudget) {
  const state = ownData(input);
  const reference = decodeDocumentChartRange({sheetId: source.sheetId,
    ...(source.areas === undefined ? {range: source.range} : {areas: source.areas})}, state.document.sheets, budget);
  const selection = selectChartRangeAxes(reference, limits, budget, true);
  return selection ? readCandidateChartMatrix(state, {...selection, areas: reference.areas ?? [reference.range!]}, source.orientation, undefined, options, limits, budget, source.layout) : null;
}
