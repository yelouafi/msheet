import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredName } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { copySheetFormulaBindings, validateSheetCopyBindingOwners, type SheetCopyBindingOwners } from "./sheet-copy-bindings";
import { rewriteSheetCopyFormula } from "./sheet-copy-formula";
import { prepareNameSheetCreation } from "./name-sheet-creation";

type Sheet = {readonly id: string; readonly name: string; readonly gridRows: number; readonly gridCols: number};
/** Clone one worksheet-scoped name. The copied sheet inherits its historical
 * caller coordinates; the original sheet gets fresh coverage for this new name. */
export function copySheetScopedName(name: Immutable<AuthoredName>, owners: SheetCopyBindingOwners,
  sheets: Readonly<Record<string, Sheet>>, budget: CalculationBudget) {
  validateSheetCopyBindingOwners(owners, budget);
  if (name.scope?.kind !== "worksheet" || name.scope.sheetId !== owners.source.id)
    throw new TypeError("Expected a copied worksheet-scoped name.");
  const source = sheets[owners.source.id];
  if (!source || source.name !== owners.source.name || Object.hasOwn(sheets, owners.target.id))
    throw new TypeError("Invalid copied name worksheet catalog.");
  budget.charge("maxMaterializedCells", 1);
  const scope = {kind: "worksheet" as const, sheetId: owners.target.id};
  const key = getNamedRangeStorageKey(name.name, scope);
  let copied: Immutable<AuthoredName> = ownData({...name, scope, sheetId: name.sheetId === owners.source.id ? owners.target.id : name.sheetId,
    ...(name.refersTo === undefined ? {} : {refersTo: rewriteSheetCopyFormula(name.refersTo,
      {sheets: [{from: owners.source.name, to: owners.target.name}], tables: owners.tables}, budget)}),
    ...(name.source && Object.hasOwn(owners.pivotIds, name.source.pivotTableId)
      ? {source: {...name.source, pivotTableId: owners.pivotIds[name.source.pivotTableId]!}} : {}),
    ...(name.formulaBindings ? {formulaBindings: name.formulaBindings.map(caller => {
      budget.charge("maxMaterializedCells", 1);
      return {callerSheetId: caller.callerSheetId === owners.source.id ? owners.target.id : caller.callerSheetId,
        bindings: copySheetFormulaBindings(caller.bindings, owners, budget)};
    })} : {}),
  });
  if (copied.formulaBindings) {
    const inherited: Record<string, Sheet> = Object.create(null);
    for (const sheet of Object.values(sheets)) {
      budget.charge("maxMaterializedCells", 1);
      if (sheet.id !== source.id) inherited[sheet.id] = sheet;
    }
    inherited[owners.target.id] = {...source, ...owners.target};
    copied = prepareNameSheetCreation({[key]: copied}, inherited, source, budget)[key]!;
  }
  return ownData({key, name: copied});
}
