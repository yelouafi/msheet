import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { normalizeBounds } from "@msheet/core/bounds";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { SingleWorkbookCommand } from "./commands";
import type { WorkbookState } from "./model/workbook";
import type { Immutable } from "./internal/owned-data";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { planCellShiftCandidate, prepareCellShiftCandidate } from "./prepare-cell-shift-candidate";

export function prepareRangeCellShift(...args: Parameters<typeof planRangeCellShift>) {
  return runPivotCalculationPlan(planRangeCellShift(...args));
}

export function* planRangeCellShift(state: Immutable<WorkbookState>, command: Immutable<Extract<SingleWorkbookCommand, {kind: "range.shiftCells"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<ReturnType<typeof prepareCellShiftCandidate>> {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidCellShift", message});
  if (Object.keys(command).some(key => !["kind", "sheetId", "operation", "axis", "range"].includes(key)))
    return reject("Unexpected cell-shift command field.");
  const range = command.range;
  if (typeof command.sheetId !== "string" || !Object.hasOwn(state.document.sheets, command.sheetId)) return reject("The worksheet does not exist.");
  if (!range?.start || !range.end || range.sheet !== undefined || (command.axis !== "row" && command.axis !== "column"))
    return reject("Cell shifting requires a local range and a row or column axis.");
  if (Array.isArray(range) || Object.keys(range).some(key => !["start", "end"].includes(key))
    || [range.start, range.end].some(cell => Array.isArray(cell) || Object.keys(cell).some(key => key !== "row" && key !== "col")))
    return reject("Unexpected cell-shift range field.");
  if (![range.start.row, range.start.col, range.end.row, range.end.col].every(value => Number.isSafeInteger(value) && value >= 0))
    return reject("Cell shifting requires integer coordinates.");
  const axis = command.axis === "row" ? "row" : "col", other = axis === "row" ? "col" : "row";
  const {topLeft, bottomRight} = normalizeBounds(range);
  return yield* planCellShiftCandidate(state, command.sheetId, axis, command.operation, topLeft[axis], bottomRight[axis] - topLeft[axis] + 1,
    topLeft[other], bottomRight[other], registry, limits, now, budget);
}
