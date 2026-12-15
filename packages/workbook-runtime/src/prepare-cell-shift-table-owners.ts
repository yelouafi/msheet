import {filterBody} from "./features/filter-snapshot-rows";
import type { AuthoredTable } from "./model/workbook";
import type { CellShift } from "./internal/cell-shift";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import { prepareCellShiftTable } from "./features/cell-shift-table";
import { projectCellShiftOwner } from "./features/cell-shift-sheet-geometry";

/** Reserve identities against all current table owners. Returning a plan does
 * not consume a workbook counter; publication belongs to the outer command. */
export function prepareCellShiftTableOwners(current: Readonly<Record<string, Immutable<AuthoredTable>>>, sheetId: string,
  shift: CellShift, nextTableColumn: number, budget: CalculationBudget) {
  if (!Number.isSafeInteger(nextTableColumn) || nextTableColumn < 1) throw new TypeError("Invalid column identity counter.");
  const used = new Set<string>();
  for (const table of Object.values(current)) for (const column of table.columns) {
    budget.charge("maxCellReads", 1); used.add(column.id);
  }
  const tables: Record<string, Immutable<AuthoredTable>> = Object.create(null);
  const projections: Record<string, ReturnType<typeof prepareCellShiftTable>> = Object.create(null);
  const droppedBodies: {top: number; bottom: number}[] = [];
  const removed: {readonly table: Immutable<AuthoredTable>; readonly columns: readonly Immutable<AuthoredTable["columns"][number]>[]; readonly entireTable: boolean}[] = [];
  for (const [id, table] of Object.entries(current)) {
    budget.charge("maxCellReads", 1);
    if (table.sheetId !== sheetId) {tables[id] = table; continue;}
    // Fail before reserving IDs for a partial lane or fixed-grid overflow.
    projectCellShiftOwner(table.range, shift);
    const additions = shift.axis === "col" && shift.kind === "insert" && shift.affects(table.range)
      && shift.index > table.range.start.col && shift.index <= table.range.end.col ? shift.count : 0;
    if (!Number.isSafeInteger(nextTableColumn + additions)) throw new TypeError("Table column identity space exhausted.");
    budget.charge("maxMaterializedCells", additions);
    const columns = Array.from({length: additions}, () => {
      const id = `column-${nextTableColumn++}`;
      if (used.has(id)) throw new TypeError("Reserved table column identity already exists.");
      used.add(id); return {id};
    });
    const projection = prepareCellShiftTable(table, shift, columns, budget, droppedBodies);
    if (!projection.table && table.filter) droppedBodies.push(filterBody(table));
    budget.charge("maxMaterializedCells", 1);
    projections[id] = projection;
    if (projection.table) tables[id] = projection.table;
    if (!projection.table || projection.removedColumns.length) {
      budget.charge("maxMaterializedCells", 1);
      removed.push({table, columns: projection.removedColumns, entireTable: !projection.table});
    }
  }
  return ownData({tables, projections, removed, nextTableColumn, droppedBodies});
}
