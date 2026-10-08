import { chartPointCell } from "./features/chart-reference-vectors";
import type { ChartDataOptions } from "@msheet/core/types";
import type { ChartRangeReference } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { ownData, type Immutable } from "./internal/owned-data";
import { readCandidateChartVectors } from "./read-candidate-chart-vectors";
import { chartLabelText } from "./features/chart-label-text";
import type { ChartMatrixCategory } from "./features/assemble-chart-matrix";

/** Explicit category references retain original logical indices and cell
 * provenance. Fallback labels use original positions, never filtered offsets.
 * Chart-wide alignment still decides which categories accompany each series. */
export function readCandidateChartCategories(state: Immutable<WorkbookState>, reference: Immutable<ChartRangeReference>,
  options: Immutable<ChartDataOptions>, limits: CalculationLimits, budget: CalculationBudget): readonly Immutable<ChartMatrixCategory>[] {
  const [points] = readCandidateChartVectors(state, [reference], options, limits, budget);
  budget.charge("maxMaterializedCells", points.length);
  return ownData(points.map(point => {
    budget.charge("maxCellReads", 1);
    const fallback = String(point.index + 1), text = chartLabelText(point.cell) ?? fallback;
    budget.charge("maxExpressionSteps", fallback.length + text.length);
    return {index: point.index, fallback, text, source: chartPointCell(point)};
  }));
}
