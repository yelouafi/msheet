import {filterBody} from "./filter-snapshot-rows";
import { normalizeBounds } from "@msheet/core/bounds";
import { createSpreadsheetTableColumnNames } from "@msheet/core/tables";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Right-edge geometry and column ownership only. The root reserves fresh IDs
 * for additions; this feature never allocates identities or reads workbook
 * state. Removed definitions are returned for reference/dependent preparation.
 * Cell contents, headers, placements and publication are separate participants. */
export function prepareTableColumnResize(table: Immutable<SpreadsheetTable>, width: number,
  additions: readonly {readonly id: string; readonly name?: string}[],
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget, droppedBodies?: {top: number; bottom: number}[]) {
  const bounds = normalizeBounds(table.range);
  const right = bounds.topLeft.col + width - 1;
  if (!Number.isSafeInteger(width) || width < 1 || !Number.isSafeInteger(right)
    || ![bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row].every(value => Number.isSafeInteger(value) && value >= 0)
    || bounds.bottomRight.row >= grid.rows || right >= grid.cols)
    throw new TypeError("Column resizing must retain a nonempty table inside the worksheet.");
  const oldWidth = bounds.bottomRight.col - bounds.topLeft.col + 1;
  if (table.columns.length !== oldWidth || additions.length !== Math.max(0, width - oldWidth))
    throw new TypeError("Column definitions and additions must match table geometry.");
  const ids = new Set<string>();
  for (const [index, column] of table.columns.entries()) {
    budget.charge("maxCellReads", 1);
    if (column.index !== index || typeof column.id !== "string" || !column.id || ids.has(column.id)
      || typeof column.name !== "string" || !column.name.trim()) throw new TypeError("Invalid existing table column ownership.");
    ids.add(column.id);
  }
  for (const column of additions) {
    budget.charge("maxCellReads", 1);
    if (typeof column.id !== "string" || !column.id || ids.has(column.id)
      || column.name !== undefined && typeof column.name !== "string") throw new TypeError("New columns require distinct reserved identities and valid names.");
    ids.add(column.id);
  }
  budget.charge("maxMaterializedCells", width);
  const retained = table.columns.slice(0, width);
  const names = createSpreadsheetTableColumnNames(width, [...retained.map(column => column.name), ...additions.map(column => column.name)]);
  if (retained.some((column, index) => column.name !== names[index])) throw new TypeError("Existing table column names must be canonical and unique.");
  const columns = [...retained, ...additions.map((column, index) => ownData({id: column.id, index: oldWidth + index, name: names[oldWidth + index]}))];
  let filter = table.filter;
  if (filter) {
    const criteria = Object.fromEntries(Object.entries(filter.criteria).filter(([key]) => {
      budget.charge("maxCellReads", 1);
      const col = Number(key);
      if (!Number.isSafeInteger(col) || String(col) !== key || col < bounds.topLeft.col || col > bounds.bottomRight.col)
        throw new TypeError("Invalid table filter column.");
      return col <= right;
    }));
    const sort = filter.sort;
    if (sort && (!Number.isSafeInteger(sort.col) || sort.col < bounds.topLeft.col || sort.col > bounds.bottomRight.col))
      throw new TypeError("Invalid table sort column.");
    const removedCriterion = Object.keys(criteria).length < Object.keys(filter.criteria).length;
    const nextFilter = {...filter, criteria, ...(removedCriterion ? {hiddenRows: {}} : {})};
    if (sort && sort.col > right) delete nextFilter.sort;
    const removedFilter = Object.keys(criteria).length === 0 && !nextFilter.sort;
    if (removedCriterion || removedFilter) droppedBodies?.push(filterBody(table));
    if (removedFilter) filter = undefined;
    else if (!equalData(filter, nextFilter)) filter = ownData(nextFilter);
  }
  const {filter: _previousFilter, ...withoutFilter} = table;
  const next = width === oldWidth && filter === table.filter ? table : ownData({...withoutFilter,
    range: {start: bounds.topLeft, end: {row: bounds.bottomRight.row, col: right}}, columns,
    ...(filter ? {filter} : {})});
  return ownData({table: next, addedColumns: columns.slice(oldWidth), removedColumns: table.columns.slice(width)});
}
