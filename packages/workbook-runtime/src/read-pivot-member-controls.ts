import type {CellRange} from "@msheet/core/types";
import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState, CalculatedPivot} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";

type Layout = Immutable<CalculatedPivot["layout"]>;
type Entry = {readonly row: number; readonly col: number; readonly axis: "row" | "column"; readonly memberId: string; readonly label: string; readonly expanded: boolean};
const indexes = new WeakMap<Layout, ReadonlyMap<number, readonly Entry[]>>();
function memberRows(layout: Layout, budget: CalculationBudget) {
  const cached = indexes.get(layout); if (cached) return cached;
  const rows = new Map<number, Entry[]>();
  for (const cell of layout.cells) {
    budget.charge("maxCellReads", 1);
    if (!cell.hasChildren || !cell.memberId || !cell.memberExpansionAxis) continue;
    budget.charge("maxMaterializedCells", 1);
    const row = rows.get(cell.offset.row) ?? []; rows.set(cell.offset.row, row);
    row.push({row: cell.offset.row, col: cell.offset.col, axis: cell.memberExpansionAxis,
      memberId: cell.memberId, label: typeof cell.value === "string" ? cell.value : "", expanded: cell.isCollapsed !== true});
  }
  // Publish only a complete index. Retained layouts share this weakly held
  // index across viewport reads and unrelated workbook revisions.
  indexes.set(layout, rows); return rows;
}
/** Semantic controls from retained results; neither source capture nor refresh. */
export function readPivotMemberControls(state: Immutable<WorkbookState>, sheetId: string, range: Immutable<CellRange>, budget: CalculationBudget) {
  const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
  const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
  const result: (Entry & {readonly pivotId: string})[] = [];
  for (const report of Object.values(state.document.pivotTables)) {
    budget.charge("maxCellReads", 1);
    const layout = state.calculation.pivots[report.id]?.layout;
    if (report.sheetId !== sheetId || !layout || report.anchor.row > bottom || report.anchor.col > right
      || report.anchor.row + layout.height <= top || report.anchor.col + layout.width <= left) continue;
    const rows = memberRows(layout, budget);
    for (let row = Math.max(top, report.anchor.row); row <= Math.min(bottom, report.anchor.row + layout.height - 1); row++) {
      budget.charge("maxCellReads", 1);
      for (const entry of rows.get(row - report.anchor.row) ?? []) {
        budget.charge("maxCellReads", 1);
        const col = report.anchor.col + entry.col; if (col < left || col > right) continue;
        budget.charge("maxMaterializedCells", 1);
        result.push({...entry, pivotId: report.id, row, col});
      }
    }
  }
  return ownData(result);
}
