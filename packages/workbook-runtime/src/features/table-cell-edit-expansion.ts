import {normalizeBounds} from "@msheet/core/bounds";
import {getSpreadsheetTableTotalRowIndex} from "@msheet/core/tables";
import type {WorkbookCommand} from "../commands";
import type {AuthoredCell, AuthoredSheet, AuthoredTable, CalculatedCell} from "../model/workbook";
import type {GeneratedSheet} from "../model/generated-sheet";
import {readStoredCell, type CellStore} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import {validateTableResizePlacement} from "./table-resize-placement";

/** Growth is inferred against the original table footprints for the entire edit.
 * Only contiguous populated row/column targets extend those footprints. */
export function prepareTableCellEditExpansions(sheet: Immutable<AuthoredSheet>, tables: readonly Immutable<AuthoredTable>[],
  calculated: CellStore<CalculatedCell>, generated: Immutable<GeneratedSheet> | undefined,
  coords: readonly {readonly row: number; readonly col: number}[], budget: CalculationBudget): WorkbookCommand[] {
  if (sheet.protection) return [];
  const plans = new Map<string, {table: Immutable<AuthoredTable>; rows: Set<number>; cols: Set<number>}>();
  for (const coord of coords) {
    budget.charge("maxCellReads", 1);
    const edited = readStoredCell<AuthoredCell>(sheet.cells, coord.row, coord.col);
    if (!edited.present || edited.value.content.kind === "literal" && edited.value.content.input === "") continue;
    for (const table of tables) {
      budget.charge("maxCellReads", 1);
      if (table.sheetId !== sheet.id) continue;
      const bounds = normalizeBounds(table.range), totalRow = getSpreadsheetTableTotalRowIndex(table);
      const row = totalRow === null && coord.row > bounds.bottomRight.row && coord.col >= bounds.topLeft.col && coord.col <= bounds.bottomRight.col;
      const col = coord.col > bounds.bottomRight.col && coord.row >= bounds.topLeft.row && coord.row <= bounds.bottomRight.row - (totalRow === null ? 0 : 1);
      if (!row && !col) continue;
      let plan = plans.get(table.id);
      if (!plan) {budget.charge("maxMaterializedCells", 1); plans.set(table.id, plan = {table, rows: new Set(), cols: new Set()});}
      const indexes = row ? plan.rows : plan.cols, index = row ? coord.row : coord.col;
      if (!indexes.has(index)) {budget.charge("maxMaterializedCells", 1); indexes.add(index);}
      break;
    }
  }
  budget.charge("maxMaterializedCells", tables.length);
  const owners = [...tables], commands: WorkbookCommand[] = [];
  for (const {table, rows, cols} of plans.values()) {
    const bounds = normalizeBounds(table.range), end = {...bounds.bottomRight};
    while (rows.has(end.row + 1)) {budget.charge("maxCellReads", 1); end.row++;}
    while (cols.has(end.col + 1)) {budget.charge("maxCellReads", 1); end.col++;}
    if (end.row === bounds.bottomRight.row && end.col === bounds.bottomRight.col) continue;
    const projected = {...table, range: {start: bounds.topLeft, end}};
    try {validateTableResizePlacement(table, projected, "reject", {sheet, tables: owners, calculated, generated}, budget);}
    catch (error) {if (error instanceof TypeError) continue; throw error;}
    if (end.row !== bounds.bottomRight.row) {
      budget.charge("maxMaterializedCells", 1);
      commands.push({kind: "table.resizeRows", tableId: table.id,
        bodyRows: end.row - bounds.topLeft.row + 1 - (table.hasHeaders ? 1 : 0), newRowsPolicy: "replace", totalsContentPolicy: "reject"});
    }
    if (end.col !== bounds.bottomRight.col) {
      budget.charge("maxMaterializedCells", 1);
      commands.push({kind: "table.resizeColumns", tableId: table.id, columns: end.col - bounds.topLeft.col + 1, totalsContentPolicy: "reject"});
    }
    const index = owners.findIndex(owner => {budget.charge("maxCellReads", 1); return owner.id === table.id;});
    owners[index] = projected;
  }
  return commands;
}
