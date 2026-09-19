import {mapAutomaticRows} from "./automatic-row-heights";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { invalidateSheetRefsInFormula, invalidateTableColumnRefsInFormula, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { prepareSheetRemoval } from "./features/sheet-removal";
import { prepareSheetObjectRemoval } from "./features/sheet-object-removal";
import { preparePivotRemoval } from "./features/pivot-removal";
import { prepareFormulaRewrite } from "./features/sheet-references";
import { ownData, type Immutable } from "./internal/owned-data";
import type { Preparation } from "./internal/command-coordinator";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { removeCalculationSheet } from "./remove-calculation-sheet";
import {planCalculatedState} from "./prepare-calculated-state";
import {planPivotDefinitionCalculation, type PivotDefinitionCalculationPreparation} from "./prepare-pivot-definition-calculation";
import { prepareValidationSourceRemoval } from "./features/validation-source-removal";

/** Assemble deletion ownership, reference rewriting and required result refresh
 * in private state. A failure at any stage discards every preceding stage. */
export function prepareSheetDeletion(...args: Parameters<typeof planSheetDeletion>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planSheetDeletion(...args));
}

export function* planSheetDeletion(commandBase: Immutable<WorkbookState>, candidate: Immutable<WorkbookState>, sheetId: string,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<PivotDefinitionCalculationPreparation> {
  candidate = mapAutomaticRows(candidate, budget, row => row.sheetId === sheetId ? null : row);
  const document = candidate.document;
  const removed = prepareSheetRemoval({sheetId, sheets: document.sheets, order: document.sheetOrder, names: document.namedRanges,
    tables: Object.values(document.tables), pivotSources: Object.values(document.pivotSources), pivots: Object.values(document.pivotTables)});
  if (removed.status === "rejected") return removed;
  const objects = prepareSheetObjectRemoval({sheetId, objects: document.sheetObjects,
    removedTables: removed.removedTables, removedPivots: removed.removedPivots});
  const pivots = preparePivotRemoval(document.pivotTables, removed.removedPivots, objects.removedObjectIds);
  function omit<T>(items: Readonly<Record<string, T>>, ids: readonly string[]) {
    const excluded = new Set(ids);
    return Object.fromEntries(Object.entries(items).filter(([id]) => !excluded.has(id)));
  }
  const removedTableNames = removed.removedTables.map(id => document.tables[id].name);
  const rewritten = prepareFormulaRewrite({budget, bindingTransform: {kind: "deleteSheet", sheetId, sheetName: removed.sheetName, tableNames: removedTableNames}, sheets: omit(document.sheets, [sheetId]), names: removed.names,
    tables: omit(document.tables, removed.removedTables), programs: candidate.calculation.programs,
    rewrite: formula => {
      let next = invalidateSheetRefsInFormula(formula, removed.sheetName, {decimalSeparator: "."});
      for (const tableName of removedTableNames) next = invalidateTableColumnRefsInFormula(next, {tableName, columnNames: [], invalidateEntireTable: true});
      return next;
    }});
  const sheets = {...rewritten.sheets};
  for (const sheet of Object.values(sheets)) {
    const dataValidationRules = prepareValidationSourceRemoval(sheet.dataValidationRules, sheetId, budget);
    if (dataValidationRules !== sheet.dataValidationRules) sheets[sheet.id] = ownData({...sheet, dataValidationRules});
  }
  const calculated = (yield* planCalculatedState(ownData({...candidate, document: {...document,
    sheets, sheetOrder: removed.order, namedRanges: rewritten.names, tables: rewritten.tables,
    pivotTables: pivots.pivots, pivotSources: omit(document.pivotSources, removed.removedPivotSources), sheetObjects: objects.objects},
    calculation: removeCalculationSheet(candidate.calculation, sheetId, removed.removedPivots),
  }), rewritten.changes, registry, limits, now, budget));
  if (calculated.status !== "prepared" || !pivots.refreshPivotIds.length) return calculated;
  return yield* planPivotDefinitionCalculation(commandBase, ownData(calculated.state), pivots.refreshPivotIds, registry, limits, now, budget);
}
