import {prepareFilterSnapshotRows} from "./filter-snapshot-rows";
import { normalizeBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableDataBodyBounds, getSpreadsheetTableTotalRowIndex } from "@msheet/core/tables";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Row-count geometry only. Columns retain stable IDs and the same formula
 * basis. Worksheet cells are not shifted or cleared by metadata preparation. */
export function prepareTableRowResize(table: Immutable<SpreadsheetTable>, bodyRows: number,
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  if (!Number.isSafeInteger(bodyRows) || bodyRows < 0) throw new TypeError("Expected a nonnegative table body row count.");
  const bounds = normalizeBounds(table.range);
  const height = bodyRows + (table.hasHeaders ? 1 : 0) + (table.showTotals ? 1 : 0);
  const bottom = bounds.topLeft.row + height - 1;
  if (!Number.isSafeInteger(height) || height < 1 || !Number.isSafeInteger(bottom)
    || ![bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.col].every(value => Number.isSafeInteger(value) && value >= 0)
    || bottom >= grid.rows || bounds.bottomRight.col >= grid.cols)
    throw new TypeError("Resizing must retain a nonempty table range inside the worksheet.");
  const nextRange = {start: bounds.topLeft, end: {row: bottom, col: bounds.bottomRight.col}};
  const nextBody = getSpreadsheetTableDataBodyBounds({...table, range: nextRange});
  const columns = table.columns.map(column => {
    budget.charge("maxCellReads", 1);
    const overrides = column.calculatedFormulaOverrides;
    if (!overrides) return column;
    const kept: Record<number, true> = {};
    for (const [key, flag] of Object.entries(overrides)) {
      budget.charge("maxCellReads", 1);
      const row = Number(key);
      if (!Number.isSafeInteger(row) || row < 0 || String(row) !== key || flag !== true) throw new TypeError("Invalid calculated-column override.");
      if (nextBody && row >= nextBody.topLeft.row && row <= nextBody.bottomRight.row) {
        budget.charge("maxMaterializedCells", 1);
        kept[row] = true;
      }
    }
    if (equalData(kept, overrides)) return column;
    const {calculatedFormulaOverrides: _removed, ...rest} = column;
    return ownData({...rest, ...(Object.keys(kept).length ? {calculatedFormulaOverrides: kept} : {})});
  });
  let filter = table.filter;
  if (filter) {
    const hiddenRows = prepareFilterSnapshotRows(filter.hiddenRows, {top: nextBody?.topLeft.row ?? 0, bottom: nextBody?.bottomRight.row ?? -1}, budget);
    if (hiddenRows !== filter.hiddenRows) filter = {...filter, hiddenRows};
  }
  const next: Immutable<SpreadsheetTable> = filter === table.filter && equalData(nextRange, table.range) && columns.every((column, index) => column === table.columns[index])
    ? table : ownData({...table, range: nextRange, columns, ...(filter ? {filter} : {})});
  return ownData({table: next, previousBody: getSpreadsheetTableDataBodyBounds(table), nextBody,
    previousTotalRow: getSpreadsheetTableTotalRowIndex(table), nextTotalRow: getSpreadsheetTableTotalRowIndex(next)});
}
