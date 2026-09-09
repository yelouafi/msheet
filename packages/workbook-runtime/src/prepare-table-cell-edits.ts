import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookState} from "./model/workbook";
import {ownData, type Immutable} from "./internal/owned-data";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import type {PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import type {Preparation} from "./internal/command-coordinator";
import {prepareTableCellEditFormulas} from "./features/table-cell-edit-formulas";
import {planCalculatedState} from "./prepare-calculated-state";

export function* planTableCellEdits(state: Immutable<WorkbookState>, sheetId: string,
  coords: readonly {readonly row: number; readonly col: number}[], registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState>> {
  const sheet = state.document.sheets[sheetId];
  if (sheet.protection) return {status: "unchanged"};
  let cells = sheet.cells, changed = false;
  const tables = {...state.document.tables}, changes = [];
  for (const [id, table] of Object.entries(tables)) {
    budget.charge("maxCellReads", 1);
    if (table.sheetId !== sheetId) continue;
    const prepared = prepareTableCellEditFormulas(table, cells, coords, budget);
    if (prepared.table !== table) {budget.charge("maxMaterializedCells", 1); tables[id] = prepared.table; changed = true;}
    cells = prepared.cells;
    budget.charge("maxMaterializedCells", prepared.changes.length);
    changes.push(...prepared.changes);
  }
  if (!changed && !changes.length) return {status: "unchanged"};
  return yield* planCalculatedState(ownData({...state, document: {...state.document, tables,
    sheets: {...state.document.sheets, [sheetId]: {...sheet, cells}}}}), {[sheetId]: changes}, registry, limits, now, budget, true);
}
