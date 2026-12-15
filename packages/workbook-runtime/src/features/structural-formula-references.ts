import {projectWorksheetReferenceInterval} from "../internal/structural-range";
import { rewriteFormulaReferenceCoordinates } from "@msheet/formula-language";
import { referenceAxisSplice, type AxisSplice } from "../internal/axis-splice";
import type { CalculationBudget } from "../model/calculation-limits";

/** Pure formula text projection. No workbook or command capability is exposed. */
export function rewriteStructuralFormulaReferences(input: string, hostSheetName: string, targetSheetName: string,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget): string {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  budget.charge("maxExpressionSteps", input.length + hostSheetName.length + targetSheetName.length);
  splice = referenceAxisSplice(splice, axis);
  return rewriteFormulaReferenceCoordinates(input, {hostSheetName, targetSheetName, mapRange(start, end) {
    budget.charge("maxDependencyEdges", 1);
    const first = start[axis], last = end[axis];
    const mapped = projectWorksheetReferenceInterval({start, end}, axis, splice);
    if (mapped === null) return null;
    return {start: {...start, [axis]: mapped[first <= last ? 0 : 1]}, end: {...end, [axis]: mapped[first <= last ? 1 : 0]}};
  }});
}
