import type { SelectionRange } from "@msheet/core/types";
import { coalesceSelectionRanges } from "@msheet/core/selection";
import type { CalculationBudget } from "../model/calculation-limits";

/** Compact rectangle union with measured sweep/ordering work. Never enumerate
 * the cells contained in a rectangle or reserve a quadratic worst case. */
export function unionRuleRanges(ranges: readonly SelectionRange[], budget: CalculationBudget) {
  const result = coalesceSelectionRanges(ranges, {charge: units => budget.charge("maxDependencyEdges", units)});
  budget.charge("maxMaterializedCells", result.length);
  return result;
}
