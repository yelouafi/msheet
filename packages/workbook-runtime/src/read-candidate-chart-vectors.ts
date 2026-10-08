import type { ChartDataOptions } from "@msheet/core/types";
import type { ChartRangeReference } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import type { Immutable } from "./internal/owned-data";
import { readChartReferenceVectors } from "./features/chart-reference-vectors";
import { projectChartVectorVisibility } from "./features/chart-vector-visibility";
import { createCandidateChartReader } from "./create-candidate-chart-reader";

/** Root-only chart read composition over one captured version. Features receive
 * exact read capabilities and one operation budget, never mutation authority.
 * The caller selects one alignment group; final chart assembly owns grouping. */
export function readCandidateChartVectors(input: Immutable<WorkbookState>, references: readonly Immutable<ChartRangeReference>[],
  options: Immutable<ChartDataOptions>, limits: CalculationLimits, budget: CalculationBudget) {
  const reader = createCandidateChartReader(input, limits, budget);
  const vectors = readChartReferenceVectors(references, limits, budget, reader.readAreas);
  return projectChartVectorVisibility(vectors, options, reader.visibility, budget);
}
