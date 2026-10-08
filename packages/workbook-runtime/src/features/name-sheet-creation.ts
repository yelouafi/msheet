import { getNamedRangeScope } from "@msheet/core/named-ranges";
import type { AuthoredName } from "../model/workbook";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeDocumentNameBindings } from "./document-name-bindings";

type Sheet = {readonly id: string; readonly name: string; readonly gridRows: number; readonly gridCols: number};
/** A new sheet has no historical caller coordinates. Author its coverage from
 * the current definition; retain every existing sheet's programs unchanged. */
export function prepareNameSheetCreation(names: Readonly<Record<string, Immutable<AuthoredName>>>,
  sheets: Readonly<Record<string, Sheet>>, created: Sheet, budget: CalculationBudget) {
  if (!created.id || !created.name || Object.hasOwn(sheets, created.id)
    || ![created.gridRows, created.gridCols].every(size => Number.isSafeInteger(size) && size > 0 && size < Number.MAX_SAFE_INTEGER))
    throw new TypeError("Invalid new named-formula caller sheet.");
  let result: Record<string, Immutable<AuthoredName>> | undefined;
  for (const [key, name] of Object.entries(names)) {
    budget.charge("maxCellReads", 1);
    if (!name.formulaBindings) continue;
    decodeDocumentNameBindings(name.formulaBindings, name, sheets, budget);
    const scope = getNamedRangeScope(name);
    const referenceHost = scope.kind === "worksheet" ? sheets[scope.sheetId] : created;
    if (!referenceHost) throw new TypeError("Missing named-formula reference sheet.");
    const host = {id: created.id, name: created.name};
    budget.charge("maxMaterializedCells", name.formulaBindings.length + 3);
    budget.charge("maxExpressionSteps", name.refersTo!.length);
    const owner = {callerSheetId: created.id, bindings: [{
      range: {start: {row: 0, col: 0}, end: {row: created.gridRows - 1, col: created.gridCols - 1}},
      basis: {formula: name.refersTo!, anchor: name.baseCell ?? name.start, host, target: host,
        referenceHost: {id: referenceHost.id, name: referenceHost.name}}, transforms: [],
    }]};
    result ??= {...names};
    result[key] = ownData({...name, formulaBindings: [...name.formulaBindings, owner]});
  }
  return result ? ownData(result) : names;
}
