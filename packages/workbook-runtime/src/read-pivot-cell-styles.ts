import type { CellRange } from "@msheet/core/types";
import { normalizePivotStyleOptions, type PivotStyleOptions, type PivotTabularCellRole } from "@msheet/pivot";
import { ownData, type Immutable } from "./internal/owned-data";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";

export interface WorkbookPivotCellStyle extends PivotStyleOptions {
  readonly bodyRowIndex: number;
  readonly dataColumnIndex: number;
  readonly role: PivotTabularCellRole;
}

/** Sparse presentation metadata from retained generated report cells. */
export function readPivotCellStyles(state: Immutable<WorkbookState>, sheetId: string, range: Immutable<CellRange>, budget: CalculationBudget) {
  const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
  const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
  const entries: {row: number; col: number; pivotTableStyle: WorkbookPivotCellStyle}[] = [];
  for (const owner of Object.values(state.document.pivotTables)) {
    budget.charge("maxCellReads", 1);
    const layout = state.calculation.pivots[owner.id]?.layout;
    if (owner.sheetId !== sheetId || !layout || owner.anchor.row > bottom || owner.anchor.col > right
      || owner.anchor.row + layout.height <= top || owner.anchor.col + layout.width <= left) continue;
    const style = normalizePivotStyleOptions(owner.definition.style);
    for (const cell of layout.cells) {
      budget.charge("maxCellReads", 1);
      const row = owner.anchor.row + cell.offset.row, col = owner.anchor.col + cell.offset.col;
      if (row < top || row > bottom || col < left || col > right) continue;
      budget.charge("maxMaterializedCells", 1);
      entries.push({row, col, pivotTableStyle: {...style, role: cell.role,
        bodyRowIndex: cell.offset.row - layout.headerRowCount, dataColumnIndex: cell.offset.col - layout.rowHeaderColumnCount}});
    }
  }
  return ownData(entries);
}
