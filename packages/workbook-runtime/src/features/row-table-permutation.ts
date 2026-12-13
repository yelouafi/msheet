import { doBoundsIntersect, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import type {SpreadsheetTable} from "@msheet/core/types";
import type {AuthoredTable} from "../model/workbook";
import { prepareRowDestinations } from "../internal/row-permutation";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** A sort may permute a subset of table data rows, but must keep each record
 * intact and cannot exchange data rows with headers, totals or outside rows. */
export function validateTableRowPermutation(table: Immutable<SpreadsheetTable>, bounds: Immutable<RectBounds>) {
  if (!doBoundsIntersect(normalizeBounds(table.range), bounds)) return false;
  const body = getSpreadsheetTableDataBodyBounds(table);
  if (!body || bounds.topLeft.row < body.topLeft.row || bounds.bottomRight.row > body.bottomRight.row
    || bounds.topLeft.col > body.topLeft.col || bounds.bottomRight.col < body.bottomRight.col)
    throw new TypeError("Sorting a table requires complete records within its data body.");
  return true;
}

/** Override flags belong to the same row bundle as authored formula inputs.
 * Table identities, geometry, column definitions and unrelated tables are shared. */
export function prepareRowTablePermutation(current: Readonly<Record<string, Immutable<AuthoredTable>>>, sheetId: string,
  bounds: Immutable<RectBounds>, sourceRows: readonly number[], budget: CalculationBudget) {
  const destinations = prepareRowDestinations(bounds, sourceRows, budget);
  let changed = false;
  const entries = Object.entries(current).map(([id, table]) => {
    budget.charge("maxCellReads", 1);
    if (table.sheetId !== sheetId || !validateTableRowPermutation(table, bounds)) return [id, table] as const;
    const columns = table.columns.map(column => {
      budget.charge("maxCellReads", 1);
      const original = column.calculatedFormulaOverrides;
      if (!original) return column;
      const overrides: Record<number, true> = {};
      for (const [key, value] of Object.entries(original)) {
        budget.charge("maxCellReads", 1);
        const row = Number(key);
        if (!Number.isSafeInteger(row) || row < 0 || String(row) !== key || value !== true) throw new TypeError("Invalid calculated-column override.");
        budget.charge("maxMaterializedCells", 1);
        overrides[destinations.get(row) ?? row] = true;
      }
      return equalData(original, overrides) ? column : ownData({...column, calculatedFormulaOverrides: overrides});
    });
    if (columns.every((column, index) => column === table.columns[index])) return [id, table] as const;
    changed = true;
    return [id, ownData({...table, columns})] as const;
  });
  return changed ? ownData(Object.fromEntries(entries)) : current;
}
