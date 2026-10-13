import {PackedCellCodec} from "./internal/packed-cell-codec";
import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { WorkbookCommand } from "./commands";
import type { AuthoredCell, WorkbookState } from "./model/workbook";
import type { Preparation } from "./internal/command-coordinator";
import { CellEditor, readStoredCell } from "./internal/cell-store";
import { equalData } from "./internal/equal-data";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { prepareTableRowResize } from "./features/table-row-resize";
import { validateTableResizePlacement } from "./features/table-resize-placement";
import { prepareTableRowResizeCells } from "./features/table-row-resize-cells";
import { prepareReleasedTableCellReferences } from "./features/table-released-references";
import { prepareTableTotalCells } from "./features/table-totals";
import {planCalculatedState} from "./prepare-calculated-state";

/** Root composition: table metadata, row content, departing references and
 * totals settle privately. Only final writes are supplied to calculation. */
export function *planTableRowResizeCommand(state: Immutable<WorkbookState>, command: Immutable<Extract<WorkbookCommand, {kind: "table.resizeRows"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState>> {
  const reject = (message: string): Preparation<WorkbookState> => ({status: "rejected", code: "invalidTableResize", message});
  const document = state.document;
  if (typeof command.tableId !== "string" || !Object.hasOwn(document.tables, command.tableId)) return reject("The table does not exist.");
  if (command.newRowsPolicy !== "preserve" && command.newRowsPolicy !== "replace" || command.totalsContentPolicy !== "reject" && command.totalsContentPolicy !== "replace")
    return reject("Expected explicit new-row and totals content policies.");
  const table = document.tables[command.tableId], sheet = document.sheets[table.sheetId];
  if (!sheet) return reject("The table worksheet does not exist.");
  try {
    const plan = prepareTableRowResize(table, command.bodyRows, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
    if (plan.table === table) return {status: "unchanged"};
    validateTableResizePlacement(table, plan.table, command.totalsContentPolicy, {sheet, tables: Object.values(document.tables),
      calculated: state.calculation.cells[sheet.id] ?? null, generated: state.calculation.generated[sheet.id]}, budget);
    const body = prepareTableRowResizeCells(table, plan.table, sheet.cells, command.newRowsPolicy, budget);
    const references = prepareReleasedTableCellReferences(table, body.table, body.cells, budget);
    const totals = prepareTableTotalCells(body.table, references.cells, budget);
    const editor = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>());
    const seen = new Set<string>();
    for (const change of [...body.changes, ...references.changes, ...totals.changes]) {
      const key = `${change.row}:${change.col}`;
      if (seen.has(key)) continue;
      seen.add(key);
      budget.charge("maxCellReads", 1);
      const original = readStoredCell<AuthoredCell>(sheet.cells, change.row, change.col);
      const final = readStoredCell<AuthoredCell>(totals.cells, change.row, change.col);
      if (equalData(original, final)) continue;
      if (final.present) editor.set(change.row, change.col, final.value); else editor.delete(change.row, change.col);
    }
    const cells = editor.finish();
    const candidate = ownData({...state, document: {...document, tables: {...document.tables, [table.id]: body.table},
      sheets: {...document.sheets, [sheet.id]: {...sheet, cells: cells.cells}}}});
    return (yield* planCalculatedState(candidate, {[sheet.id]: cells.changes}, registry, limits, now, budget, true));
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return reject(error.message);
    throw error;
  }
}

export function prepareTableRowResizeCommand(...args: Parameters<typeof planTableRowResizeCommand>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planTableRowResizeCommand(...args));
}
