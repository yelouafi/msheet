import { rewriteFormulaReferenceCoordinates } from "@msheet/formula-language";
import type { CellShift } from "../internal/cell-shift";
import type { CalculationBudget } from "../model/calculation-limits";

export function rewriteCellShiftFormulaReferences(input: string, hostSheetName: string,
  targetSheetName: string, shift: CellShift, budget: CalculationBudget): string {
  budget.charge("maxExpressionSteps", input.length + hostSheetName.length + targetSheetName.length);
  return rewriteFormulaReferenceCoordinates(input, {hostSheetName, targetSheetName, mapRange(start, end) {
    budget.charge("maxDependencyEdges", 1);
    return shift.mapRange({start, end});
  }});
}

/** A surviving cell formula cannot retain exact reference membership when a
 * deletion cuts through only part of a rectangle, or an insertion removes every
 * referenced cell at the fixed-grid boundary. Existing errors are not new loss. */
export function validateCellShiftFormulaReferences(input: string, hostSheetName: string,
  targetSheetName: string, shift: CellShift, budget: CalculationBudget): void {
  budget.charge("maxExpressionSteps", input.length + hostSheetName.length + targetSheetName.length);
  rewriteFormulaReferenceCoordinates(input, {hostSheetName, targetSheetName, mapRange(start, end) {
    budget.charge("maxDependencyEdges", 1);
    const range = {start, end};
    if (shift.kind === "insert" && shift.mapRange(range) === null)
      throw new TypeError("Cell insertion would invalidate a formula reference at the worksheet boundary.");
    if (shift.kind === "delete" && shift.affects(range) && shift.laneRelation(range) === "partial")
      throw new TypeError("Cell deletion would partially affect a formula reference range.");
    return range;
  }});
}
