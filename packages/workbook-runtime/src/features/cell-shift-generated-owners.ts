import type { CellShift } from "../internal/cell-shift";
import { storedCells, type CellStore } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredPivot } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Spill cells cannot participate in local shifts. Reports may move as complete
 * rectangles, but insertion/deletion inside generated output cannot edit it. */
export function prepareCellShiftGeneratedOwners(input: {
  readonly spills: CellStore<{readonly height: number; readonly width: number}>;
  readonly pivots: Readonly<Record<string, Immutable<AuthoredPivot>>>;
  readonly results: Readonly<Record<string, {readonly layout: {readonly height: number; readonly width: number}}>>;
}, sheetId: string,
  shift: CellShift, budget: CalculationBudget) {
  for (const [row, col, spill] of storedCells<{readonly height: number; readonly width: number}>(input.spills)) {
    budget.charge("maxCellReads", 1);
    if (shift.affects({start: {row, col}, end: {row: row + spill.height - 1, col: col + spill.width - 1}}))
      throw new TypeError("Cell shift intersects a formula spill.");
  }
  let pivotTables: Record<string, Immutable<AuthoredPivot>> | undefined;
  for (const [id, pivot] of Object.entries(input.pivots)) {
    budget.charge("maxCellReads", 1);
    if (pivot.sheetId !== sheetId) continue;
    const layout = input.results[id]?.layout;
    if (!layout) throw new TypeError("Missing retained cell shift Pivot result.");
    const range = {start: pivot.anchor, end: {row: pivot.anchor.row + Math.max(1, layout.height) - 1,
      col: pivot.anchor.col + Math.max(1, layout.width) - 1}};
    if (!shift.affects(range)) continue;
    if (shift.laneRelation(range) === "partial") throw new TypeError("Cell shift would split Pivot output.");
    const first = range.start[shift.axis], last = range.end[shift.axis];
    if (shift.kind === "insert" ? shift.index > first && shift.index <= last
      : shift.index <= last && shift.index + shift.count > first)
      throw new TypeError("Cell shift cannot edit inside Pivot output.");
    const anchor = shift.mapCoordinate(range.start), end = shift.mapCoordinate(range.end);
    if (!anchor || !end) throw new TypeError("Cell insertion would discard Pivot output.");
    if (anchor.row === pivot.anchor.row && anchor.col === pivot.anchor.col) continue;
    if (!pivotTables) {
      budget.charge("maxMaterializedCells", Object.keys(input.pivots).length);
      pivotTables = {...input.pivots};
    }
    budget.charge("maxMaterializedCells", 1);
    pivotTables[id] = ownData({...pivot, anchor});
  }
  return pivotTables ? ownData(pivotTables) : input.pivots;
}
