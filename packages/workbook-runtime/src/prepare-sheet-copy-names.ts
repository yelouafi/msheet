import { copySheetScopedName } from "./features/sheet-copy-name";
import { prepareNameSheetCreation } from "./features/name-sheet-creation";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { AuthoredName, WorkbookState } from "./model/workbook";
import type { prepareWorkbookSheetCopyOwners } from "./prepare-sheet-copy-owners";

/** Existing names keep their definitions and existing caller history. The new
 * worksheet gets normal new-caller semantics; copied local name owners instead
 * carry the copied sheet's inherited scoped-name programs. */
export function prepareWorkbookSheetCopyNames(state: Immutable<WorkbookState>, plan: ReturnType<typeof prepareWorkbookSheetCopyOwners>, budget: CalculationBudget) {
  const source = state.document.sheets[plan.bindings.source.id];
  if (!source || source.name !== plan.bindings.source.name) throw new TypeError("Missing copied name source worksheet.");
  const sheets: Record<string, {id: string; name: string; gridRows: number; gridCols: number}> = Object.create(null);
  for (const sheet of Object.values(state.document.sheets)) {
    budget.charge("maxMaterializedCells", 1);
    sheets[sheet.id] = {id: sheet.id, name: sheet.name, gridRows: sheet.gridRows, gridCols: sheet.gridCols};
  }
  const created = {...sheets[source.id]!, ...plan.bindings.target};
  const existing = prepareNameSheetCreation(state.document.namedRanges, sheets, created, budget);
  const names: Record<string, Immutable<AuthoredName>> = Object.create(null);
  for (const [key, name] of Object.entries(existing)) {
    budget.charge("maxMaterializedCells", 1);
    names[key] = name;
  }
  for (const name of Object.values(state.document.namedRanges)) {
    budget.charge("maxCellReads", 1);
    if (name.scope?.kind !== "worksheet" || name.scope.sheetId !== source.id) continue;
    const copied = copySheetScopedName(name, plan.bindings, sheets, budget);
    if (Object.hasOwn(names, copied.key)) throw new TypeError("Copied defined-name scope collision.");
    budget.charge("maxMaterializedCells", 1);
    names[copied.key] = copied.name;
  }
  return ownData(names);
}
