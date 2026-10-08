import { rewriteFormulaReferenceCoordinates } from "@msheet/formula-language";
import type { AxisSplice } from "../internal/axis-splice";
import type { CalculationBudget } from "../model/calculation-limits";
import { projectStructuralGeneratedReferenceRanges } from "./structural-generated-reference-ranges";

/** One worksheet's reference projection with captured generated owners. Keep
 * endpoint direction/anchoring in syntax while geometry returns exact unions. */
export function rewriteStructuralGeneratedFormulaReferences(formula: string, hostSheetName: string, targetSheetName: string,
  regions: Parameters<typeof projectStructuralGeneratedReferenceRanges>[1], axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  budget.charge("maxExpressionSteps", formula.length + hostSheetName.length + targetSheetName.length);
  const result = rewriteFormulaReferenceCoordinates(formula, {hostSheetName, targetSheetName, mapRange(start, end) {
    const ranges = projectStructuralGeneratedReferenceRanges({start, end}, regions, axis, splice, budget);
    return {areas: ranges.map(range => ({
      start: {row: start.row <= end.row ? range.start.row : range.end.row, col: start.col <= end.col ? range.start.col : range.end.col},
      end: {row: start.row <= end.row ? range.end.row : range.start.row, col: start.col <= end.col ? range.end.col : range.start.col},
    }))};
  }});
  budget.charge("maxExpressionSteps", result.length);
  return result;
}
