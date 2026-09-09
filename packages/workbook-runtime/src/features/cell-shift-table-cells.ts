import type { AuthoredCell, AuthoredTable } from "../model/workbook";
import type { CellStore } from "../internal/cell-store";
import type { CellShift } from "../internal/cell-shift";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { prepareTableCalculatedCells } from "./structural-table-cells";

export function prepareCellShiftTableCells(previous: Immutable<AuthoredTable>, projected: Immutable<AuthoredTable>,
  cells: CellStore<AuthoredCell>, targetSheetId: string, shift: CellShift, budget: CalculationBudget) {
  if (previous.id !== projected.id || previous.sheetId !== projected.sheetId) throw new TypeError("Cell shift table cell owners must agree.");
  const moves = previous.sheetId === targetSheetId && shift.affects(previous.range);
  if (moves && shift.laneRelation(previous.range) !== "contained") throw new TypeError("Cell shift would split a table cell owner.");
  return prepareTableCalculatedCells(projected, cells,
    moves && shift.axis === "row" && shift.kind === "insert" ? {start: shift.index, end: shift.index + shift.count - 1} : undefined, budget);
}
