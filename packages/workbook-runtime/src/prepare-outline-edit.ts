import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import type { WorkbookCommand } from "./commands";
import type { WorkbookState } from "./model/workbook";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { ownData, type Immutable } from "./internal/owned-data";
import type { Preparation } from "./internal/command-coordinator";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { prepareOutlineGroups } from "./features/outline-groups";
import {planCalculatedState} from "./prepare-calculated-state";

export function *planOutlineEdit(state: Immutable<WorkbookState>, command: Immutable<Extract<WorkbookCommand, {kind: "outline.create" | "outline.setCollapsed" | "outline.setCollapsedMany" | "outline.remove"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState>> {
  const {document} = state;
  if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId)) return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
  if (command.axis !== "row" && command.axis !== "column") return {status: "rejected", code: "invalidOutline", message: "Expected a row or column outline."};
  const sheet = document.sheets[command.sheetId];
  if (sheet.protection) return {status: "rejected", code: "worksheetProtected", message: "Remove worksheet protection before changing outlines."};
  const field = command.axis === "row" ? "rowGroups" : "columnGroups", current = sheet[field] ?? [];
  try {
    let nextObject = state.identities.nextObject;
    if (command.kind === "outline.create") {
      if (!Number.isSafeInteger(nextObject) || nextObject < 1 || nextObject >= Number.MAX_SAFE_INTEGER)
        return {status: "rejected", code: "identityExhausted", message: "Outline identity allocation is exhausted."};
      for (const sheetId in document.sheets) {
        if (!Object.hasOwn(document.sheets, sheetId)) continue;
        for (const groups of [document.sheets[sheetId].rowGroups, document.sheets[sheetId].columnGroups]) for (const group of groups ?? []) {
          budget.charge("maxCellReads", 1);
          if (group.id === `outline-${nextObject}`) throw new TypeError("Outline identity already exists.");
        }
      }
    }
    const groups = prepareOutlineGroups(current, command.axis === "row" ? sheet.gridRows : sheet.gridCols,
      command.kind === "outline.create" ? {kind: "create", id: `outline-${nextObject}`, start: command.start, end: command.end, collapsed: command.collapsed}
        : command.kind === "outline.setCollapsed" ? {kind: "collapse", id: command.groupId, collapsed: command.collapsed}
        : command.kind === "outline.setCollapsedMany" ? {kind: "collapseMany", writes: command.writes}
        : {kind: "remove", ids: command.groupIds}, budget);
    if (groups === current) return {status: "unchanged"};
    if (command.kind === "outline.create") nextObject++;
    const candidate = ownData({...state, identities: {...state.identities, nextObject}, document: {...document,
      sheets: {...document.sheets, [sheet.id]: {...sheet, [field]: groups}}}});
    return command.axis === "row" ? (yield* planCalculatedState(candidate, {}, registry, limits, now, budget, true, {visibilityChanged: true, includeVolatile: false}))
      : {status: "prepared", state: candidate};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidOutline", message: error.message};
    throw error;
  }
}

export function prepareOutlineEdit(...args: Parameters<typeof planOutlineEdit>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planOutlineEdit(...args));
}
