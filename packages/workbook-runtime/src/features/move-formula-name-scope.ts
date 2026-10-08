import {qualifyNamedRangeRefsInFormula, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {CURRENT_WORKBOOK_NAME_QUALIFIER, normalizeNamedRangeKey} from "@msheet/core/named-ranges";
import type {NamedRangeScope} from "@msheet/core/types";
import {ownData} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";

import type {MoveFormulaNameScope} from "../model/move-formula-name-scope";
export type {MoveFormulaNameScope} from "../model/move-formula-name-scope";

/** Capture once for the host transition. Scope is derived from the original name
 * catalog, before any named-range targets are rewritten by the move. */
export function createMoveFormulaNameScope(names: readonly {readonly name: string; readonly scope?: NamedRangeScope}[],
  sheets: readonly {readonly id: string; readonly name: string}[], sourceSheetId: string, targetSheetId: string,
  workbookName: string | null, budget: CalculationBudget): MoveFormulaNameScope {
  const sourceLocal = new Map<string, string>(), targetLocal = new Map<string, string>(), global = new Map<string, string>();
  let sourceSheetName: string | undefined, targetSheetName: string | undefined, collision = false;
  const qualifier = workbookName?.trim() || null;
  for (const sheet of sheets) {
    budget.charge("maxCellReads", 1); budget.charge("maxExpressionSteps", sheet.name.length);
    if (sheet.id === sourceSheetId) sourceSheetName = sheet.name;
    if (sheet.id === targetSheetId) targetSheetName = sheet.name;
    if (qualifier && normalizeNamedRangeKey(sheet.name) === normalizeNamedRangeKey(qualifier)) collision = true;
  }
  if (!sourceSheetName || !targetSheetName) throw new TypeError("Move name scope requires existing source and destination worksheets.");
  for (const named of names) {
    budget.charge("maxCellReads", 1); budget.charge("maxExpressionSteps", named.name.length);
    budget.charge("maxMaterializedCells", 1);
    const key = normalizeNamedRangeKey(named.name);
    if (named.scope?.kind !== "worksheet") global.set(key, named.name);
    else if (named.scope.sheetId === sourceSheetId) sourceLocal.set(key, named.name);
    else if (named.scope.sheetId === targetSheetId) targetLocal.set(key, named.name);
  }
  const changesHost = sourceSheetId !== targetSheetId;
  return ownData({sourceSheetId, targetSheetId, sourceSheetName, targetSheetName,
    sourceLocalNames: changesHost ? [...sourceLocal.values()] : [],
    unresolvedSourceNames: changesHost ? [...targetLocal].filter(([key]) => !sourceLocal.has(key) && !global.has(key)).map(([, name]) => name) : [],
    shadowedWorkbookNames: changesHost ? [...global].filter(([key]) => targetLocal.has(key) && !sourceLocal.has(key)).map(([, name]) => name) : [],
    workbookQualifier: collision ? null : qualifier});
}

/** Preserve lexical name binding when a formula changes host. LET/LAMBDA locals,
 * built-in calls, strings and already qualified references are syntax-owned. */
export function rewriteMovedFormulaNames(formula: string, scope: MoveFormulaNameScope, budget: CalculationBudget,
  registry: FormulaFunctionRegistryReadView) {
  const qualify = (names: readonly string[], qualifier: string) => {
    for (const name of names) {
      budget.charge("maxExpressionSteps", (formula.length + 1) * (name.length + qualifier.length * 2 + 64));
      formula = qualifyNamedRangeRefsInFormula(formula, [name], qualifier, {functionRegistry: registry});
    }
  };
  qualify(scope.sourceLocalNames, scope.sourceSheetName);
  qualify(scope.unresolvedSourceNames, scope.sourceSheetName);
  qualify(scope.shadowedWorkbookNames, scope.workbookQualifier ?? CURRENT_WORKBOOK_NAME_QUALIFIER);
  return formula;
}
