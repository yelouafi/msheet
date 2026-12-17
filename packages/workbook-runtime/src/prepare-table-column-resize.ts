import {clearManualRowsInBody} from "./features/filter-snapshot-rows";
import {PackedCellCodec} from "./internal/packed-cell-codec";
import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import { prepareChartTableColumnRemoval } from "./features/chart-table-columns";
import { invalidateTableColumnRefsInFormula, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";
import type { WorkbookCommand } from "./commands";
import type { AuthoredCell, WorkbookState } from "./model/workbook";
import type { Preparation } from "./internal/command-coordinator";
import { CellEditor, readStoredCell, type CellChange } from "./internal/cell-store";
import { equalData } from "./internal/equal-data";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { prepareTableColumnResize } from "./features/table-column-resize";
import { prepareTableColumnResizeCells } from "./features/table-column-resize-cells";
import { validateTableResizePlacement } from "./features/table-resize-placement";
import { prepareReleasedTableCellReferences } from "./features/table-released-references";
import { validatePivotFieldRemoval } from "./features/pivot-field-removal";
import { prepareFormulaRewrite } from "./features/sheet-references";
import {planCalculatedState} from "./prepare-calculated-state";

export function *planTableColumnResizeCommand(state: Immutable<WorkbookState>, command: Immutable<Extract<WorkbookCommand, {kind: "table.resizeColumns"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState>> {
  const reject = (message: string): Preparation<WorkbookState> => ({status: "rejected", code: "invalidTableResize", message});
  const document = state.document;
  if (typeof command.tableId !== "string" || !Object.hasOwn(document.tables, command.tableId)) return reject("The table does not exist.");
  if (command.totalsContentPolicy !== "reject" && command.totalsContentPolicy !== "replace") return reject("Expected an explicit totals content policy.");
  const table = document.tables[command.tableId], bounds = normalizeBounds(table.range);
  let sheet = document.sheets[table.sheetId];
  if (!sheet) return reject("The table worksheet does not exist.");
  if (!Number.isSafeInteger(command.columns) || command.columns < 1 || bounds.topLeft.col + command.columns > sheet.gridCols) return reject("Invalid table width.");
  try {
    const count = Math.max(0, command.columns - table.columns.length), nextId = state.identities.nextTableColumn;
    if (!Number.isSafeInteger(nextId) || nextId < 1 || !Number.isSafeInteger(nextId + count)) return reject("Table column identity space exhausted.");
    budget.charge("maxMaterializedCells", count);
    const additions = Array.from({length: count}, (_, index) => {
      budget.charge("maxCellReads", 1);
      const cell = table.hasHeaders ? readStoredCell<AuthoredCell>(sheet.cells, bounds.topLeft.row, bounds.bottomRight.col + index + 1) : undefined;
      return {id: `column-${nextId + index}`, name: cell?.present ? cell.value.content.kind === "formula" ? cell.value.content.formula
        : cell.value.content.source?.kind === "text" && typeof cell.value.content.value === "string" ? cell.value.content.value : cell.value.content.input : undefined};
    });
    const droppedBodies: {top: number; bottom: number}[] = [];
    const plan = prepareTableColumnResize(table, command.columns, additions, {rows: sheet.gridRows, cols: sheet.gridCols}, budget, droppedBodies);
    for (const body of droppedBodies) sheet = clearManualRowsInBody(sheet, body, budget);
    if (plan.table === table) return {status: "unchanged"};
    validateTableResizePlacement(table, plan.table, command.totalsContentPolicy, {sheet, tables: Object.values(document.tables),
      calculated: state.calculation.cells[sheet.id] ?? null, generated: state.calculation.generated[sheet.id]}, budget);
    const removed = new Set(plan.removedColumns.map(column => column.id));
    if (removed.size) {
      const sources = new Set<string>();
      for (const source of Object.values(document.pivotSources)) {
        budget.charge("maxCellReads", 1);
        if (source.kind === "table" && source.tableId === table.id) sources.add(source.id);
      }
      for (const pivot of Object.values(document.pivotTables)) {
        budget.charge("maxCellReads", 1);
        if (sources.has(pivot.sourceId)) validatePivotFieldRemoval(removed, pivot.definition, budget);
      }
      for (const object of Object.values(document.sheetObjects)) {
        budget.charge("maxCellReads", 1);
        if (object.kind === "slicer" && sources.has(object.slicer.sourceId) && removed.has(object.slicer.fieldId))
          return reject("A slicer still uses a removed table column.");
      }
    }
    const sheetObjects = prepareChartTableColumnRemoval(document.sheetObjects, table.id, removed, budget);
    const contents = prepareTableColumnResizeCells(table, plan.table, sheet.cells, budget);
    const released = prepareReleasedTableCellReferences(table, plan.table, contents.cells, budget);
    const removedNames = plan.removedColumns.map(column => column.name);
    const rewritten = prepareFormulaRewrite({sheets: {...document.sheets, [sheet.id]: {...sheet, cells: released.cells}},
      tables: {...document.tables, [table.id]: plan.table}, names: document.namedRanges, programs: state.calculation.programs, budget,
      bindingTransform: {kind: "invalidateTableColumns", tables: [{sheetId: table.sheetId, tableName: table.name,
        range: table.range, columnNames: removedNames, entireTable: false}]},
      rewrite: (formula, owner) => invalidateTableColumnRefsInFormula(formula, {tableName: table.name,
        columnNames: removedNames, includeImplicit: owner.tableId === table.id
          || (owner.sheetId === sheet.id && owner.cell !== undefined && isCoordInBounds(bounds, owner.cell))})});
    // Reconcile participant edits against original and final authored cells.
    const changes: Record<string, readonly CellChange<AuthoredCell>[]> = {...rewritten.changes};
    const editor = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>()), seen = new Set<string>();
    for (const change of [...contents.changes, ...released.changes, ...(changes[sheet.id] ?? [])]) {
      const key = `${change.row}:${change.col}`;
      if (seen.has(key)) continue;
      seen.add(key); budget.charge("maxCellReads", 1);
      const before = readStoredCell<AuthoredCell>(sheet.cells, change.row, change.col);
      const after = readStoredCell<AuthoredCell>(rewritten.sheets[sheet.id].cells, change.row, change.col);
      if (equalData(before, after)) continue;
      if (after.present) editor.set(change.row, change.col, after.value); else editor.delete(change.row, change.col);
    }
    const final = editor.finish(); changes[sheet.id] = final.changes;
    return (yield* planCalculatedState(ownData({...state, identities: {...state.identities, nextTableColumn: nextId + count},
      document: {...document, sheets: {...rewritten.sheets, [sheet.id]: {...rewritten.sheets[sheet.id], cells: final.cells}},
        tables: rewritten.tables, namedRanges: rewritten.names, sheetObjects}}), changes, registry, limits, budget, true));
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return reject(error.message);
    throw error;
  }
}

export function prepareTableColumnResizeCommand(...args: Parameters<typeof planTableColumnResizeCommand>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planTableColumnResizeCommand(...args));
}
