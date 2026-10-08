import type { CellCoord, CellRange, ConditionalFormatPivotScope } from "@msheet/core/types";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";

/** Derive coverage from semantic measure coordinates, never labels or values.
 * The caller supplies the current retained/refreshed layout and its placement. */
export function preparePivotConditionalFormatCoverage(scope: Immutable<ConditionalFormatPivotScope>,
  sheetId: string, owner: {
    readonly id: string; readonly sheetId: string; readonly anchor: Immutable<CellCoord>;
    readonly measureIds: readonly string[];
    readonly cells: readonly {readonly offset: Immutable<CellCoord>; readonly coordinates?: {readonly measureId?: string}}[];
  } | undefined, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  if (!owner || owner.id !== scope.pivotTableId || owner.sheetId !== sheetId)
    throw new TypeError("Conditional-format Pivot does not belong to this worksheet.");
  budget.charge("maxDependencyEdges", owner.measureIds.length);
  if (!owner.measureIds.includes(scope.measureId)) throw new TypeError("Conditional-format Pivot measure does not exist.");
  const columns = new Map<number, Set<number>>();
  for (const cell of owner.cells) {
    budget.charge("maxCellReads", 1);
    if (cell.coordinates?.measureId !== scope.measureId) continue;
    const row = owner.anchor.row + cell.offset.row, col = owner.anchor.col + cell.offset.col;
    if (![owner.anchor.row, owner.anchor.col, cell.offset.row, cell.offset.col, row, col].every(value => Number.isSafeInteger(value) && value >= 0)
      || row >= grid.rows || col >= grid.cols) throw new TypeError("Conditional-format Pivot coverage is outside the worksheet.");
    budget.charge("maxMaterializedCells", 1);
    let rows = columns.get(col);
    if (!rows) {rows = new Set(); columns.set(col, rows);}
    rows.add(row);
  }
  const compare = (a: number, b: number) => {budget.charge("maxDependencyEdges", 1); return a - b;};
  const ranges: CellRange[] = [];
  for (const col of [...columns.keys()].sort(compare)) {
    const rows = [...columns.get(col)!].sort(compare);
    let start = rows[0], end = start;
    const emit = () => {
      budget.charge("maxMaterializedCells", 1);
      ranges.push({start: {row: start, col}, end: {row: end, col}});
    };
    for (const row of rows.slice(1)) {
      if (row === end + 1) end = row;
      else {emit(); start = row; end = row;}
    }
    emit();
  }
  return ownData(ranges);
}
