import { prepareSheetCopyNames, type SheetCopyNamedOwner } from "./features/sheet-copy-names";
import { validateSheetCopyBindingOwners, type SheetCopyBindingOwners } from "./features/sheet-copy-bindings";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";
import { prepareWorkbookSheetCopyIdentities } from "./prepare-sheet-copy-identities";

/** One private reservation plan for owner cloning and reference rewriting. No
 * counters or authored owners are installed until the complete copy commits. */
export function prepareWorkbookSheetCopyOwners(state: Immutable<WorkbookState>, sheetId: string, budget: CalculationBudget) {
  const reservation = prepareWorkbookSheetCopyIdentities(state, sheetId, budget);
  const occupied = {sheets: [] as SheetCopyNamedOwner[], tables: [] as SheetCopyNamedOwner[], pivots: [] as SheetCopyNamedOwner[], objects: [] as SheetCopyNamedOwner[]};
  const copied = {sheets: [] as SheetCopyNamedOwner[], tables: [] as SheetCopyNamedOwner[], pivots: [] as SheetCopyNamedOwner[], objects: [] as SheetCopyNamedOwner[]};
  const document = state.document;
  const inventory = (kind: keyof typeof occupied, owners: readonly SheetCopyNamedOwner[]) => {
    for (const owner of owners) {
      budget.charge("maxExpressionSteps", 1);
      budget.charge("maxMaterializedCells", 1);
      const name = {id: owner.id, name: owner.name, ...(kind === "pivots" ? {sheetId: owner.sheetId} : {})};
      occupied[kind].push(name);
      if (Object.hasOwn(reservation.mapping[kind], owner.id)) {
        budget.charge("maxMaterializedCells", 1);
        copied[kind].push(name);
      }
    }
  };
  inventory("sheets", Object.values(document.sheets));
  inventory("tables", Object.values(document.tables));
  inventory("pivots", Object.values(document.pivotTables));
  inventory("objects", Object.values(document.sheetObjects));
  const definedNames: string[] = [];
  for (const name of Object.values(document.namedRanges)) {
    budget.charge("maxExpressionSteps", 1);
    budget.charge("maxMaterializedCells", 1);
    definedNames.push(name.name);
  }
  const names = prepareSheetCopyNames(copied, occupied, definedNames, budget,
    document.settings.workbookName ? [document.settings.workbookName] : []);
  const source = document.sheets[sheetId]!;
  budget.charge("maxMaterializedCells", copied.tables.length + 3);
  const bindings: SheetCopyBindingOwners = {
    source: {id: source.id, name: source.name},
    target: {id: reservation.mapping.sheets[sheetId]!, name: names.sheets[sheetId]!},
    tables: copied.tables.map(table => ({from: table.name, to: names.tables[table.id]!})),
    pivotIds: reservation.mapping.pivots,
  };
  validateSheetCopyBindingOwners(bindings, budget);
  return ownData({...reservation, names, bindings});
}
