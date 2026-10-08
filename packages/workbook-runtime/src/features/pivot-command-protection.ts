import type { WorkbookCommand } from "../commands";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CommandRejection } from "../command-rejection";

/** Explicit Pivot operations check every affected owner. Automatic recalculation
 * is derived work, not an implicit user grant to edit Pivot definitions. */
export function checkPivotCommandProtection(command: Immutable<WorkbookCommand>, queries: {
  canUsePivot(sheetId: string): boolean;
  pivotSheetId(pivotId: string): string | undefined;
  sourcePivotSheets(sourceId: string): Iterable<string>;
}, budget: CalculationBudget): CommandRejection | undefined {
  const denied = (): CommandRejection => ({status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit this Pivot operation."});
  const sheet = (id: unknown) => {budget.charge("maxCellReads", 1); return typeof id === "string" && !queries.canUsePivot(id);};
  const pivot = (id: unknown) => {
    budget.charge("maxCellReads", 1);
    const owner = typeof id === "string" ? queries.pivotSheetId(id) : undefined;
    return owner !== undefined && sheet(owner);
  };
  const source = (id: unknown) => {
    if (typeof id !== "string") return false;
    for (const owner of queries.sourcePivotSheets(id)) if (sheet(owner)) return true;
    return false;
  };
  switch (command?.kind) {
    case "pivot.create": return sheet(command.sheetId) ? denied() : undefined;
    case "pivot.duplicate": return pivot(command.pivotId) || sheet(command.sheetId) ? denied() : undefined;
    case "pivot.rename": return pivot(command.pivotId) ? denied() : undefined;
    case "pivot.delete": case "pivot.refresh":
      if (Array.isArray(command.pivotIds)) for (const id of command.pivotIds) if (pivot(id)) return denied();
      return undefined;
    case "pivot.setDefinitions":
      if (Array.isArray(command.updates)) for (const update of command.updates) if (update && pivot(update.pivotId)) return denied();
      return undefined;
    case "pivot.setPlacements":
      if (Array.isArray(command.updates)) for (const update of command.updates)
        if (update && (pivot(update.pivotId) || sheet(update.sheetId))) return denied();
      return undefined;
    case "pivot.setSources":
      if (Array.isArray(command.updates)) for (const update of command.updates) if (update && source(update.sourceId)) return denied();
      return undefined;
    case "pivot.deleteSources":
      if (Array.isArray(command.sourceIds)) for (const id of command.sourceIds) if (source(id)) return denied();
      return undefined;
    default: return undefined;
  }
}
