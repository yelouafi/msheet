import type { AuthoredTable } from "../model/workbook";
import type { CellShift } from "../internal/cell-shift";
import { cellShiftAxisProjection } from "../internal/cell-shift-axis-projection";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { prepareTableFormulaProjection } from "./structural-table-formulas";
import { rewriteCellShiftFormulaReferences, validateCellShiftFormulaReferences } from "./cell-shift-formula-references";

export function prepareCellShiftTableFormulas(previous: Immutable<AuthoredTable>, projected: Immutable<AuthoredTable>,
  host: {readonly id: string; readonly name: string}, target: {readonly id: string; readonly name: string},
  shift: CellShift, budget: CalculationBudget) {
  const moves = host.id === target.id && shift.affects(previous.range);
  if (moves && shift.laneRelation(previous.range) !== "contained") throw new TypeError("Cell shift would split a table formula owner.");
  return prepareTableFormulaProjection(previous, projected, host,
    formula => {
      validateCellShiftFormulaReferences(formula, host.name, target.name, shift, budget);
      return rewriteCellShiftFormulaReferences(formula, host.name, target.name, shift, budget);
    },
    moves && shift.axis === "row" ? cellShiftAxisProjection(shift) : undefined, budget);
}
