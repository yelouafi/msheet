import {MAX_COLS} from "@msheet/core/cell-address";
import {ownData} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import type {CalculationBudget} from "../model/calculation-limits";

type Columns = {readonly cols: number; readonly widths: Readonly<Record<number, number>>};
/** Dedicated width-paste participant. Missing source overrides reset destination
 * columns to their default; ordinary rich paste does not invoke this helper. */
export function copyColumnWidths(source: Columns, destination: Columns, first: number, last: number, start: number, budget: CalculationBudget) {
  const validIndex = (n: number) => Number.isSafeInteger(n) && n >= 0 && n < MAX_COLS;
  if (![source.cols, destination.cols].every(n => Number.isInteger(n) && n > 0 && n <= MAX_COLS) || ![first, last, start].every(validIndex)
    || first > last || last >= source.cols) throw new TypeError("Invalid width-copy source columns.");
  const end = start + last - first;
  if (!validIndex(end) || end >= destination.cols) throw new TypeError("Width-copy destination must fit inside the worksheet.");
  const next: Record<number, number> = {};
  const visit = (columns: Columns, copying: boolean) => {
    for (const key in columns.widths) if (Object.hasOwn(columns.widths, key)) {
      budget.charge("maxCellReads", 1);
      const index = Number(key), width = columns.widths[index];
      if (!validIndex(index) || String(index) !== key || index >= columns.cols || !Number.isFinite(width) || width < 30 || width > Number.MAX_SAFE_INTEGER)
        throw new TypeError("Invalid column width override.");
      if (copying ? index >= first && index <= last : index < start || index > end) {
        budget.charge("maxMaterializedCells", 1);
        next[copying ? start + index - first : index] = width;
      }
    }
  };
  visit(destination, false);
  visit(source, true);
  return equalData(next, destination.widths) ? destination.widths : ownData(next);
}
