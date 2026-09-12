import type {CellRange} from "@msheet/core/types";
import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState, CalculatedPivot} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
type Layout = Immutable<CalculatedPivot["layout"]>;
type Header = {readonly row: number; readonly col: number; readonly axis: "row" | "column"; readonly fieldId: string; readonly label: string};
const indexes = new WeakMap<Layout, readonly Header[]>();
function headers(layout: Layout, budget: CalculationBudget) {
  const cached = indexes.get(layout); if (cached) return cached;
  const result: Header[] = [];
  for (const cell of layout.cells) {
    budget.charge("maxCellReads", 1);
    if (!cell.fieldId || cell.role !== "rowFieldHeader" && cell.role !== "columnFieldHeader") continue;
    budget.charge("maxMaterializedCells", 1);
    result.push({row: cell.offset.row, col: cell.offset.col, axis: cell.role === "rowFieldHeader" ? "row" : "column",
      fieldId: cell.fieldId, label: typeof cell.value === "string" ? cell.value : ""});
  }
  indexes.set(layout, result); return result;
}
/** Retained axis-header identities only; viewport placement belongs to renderer. */
export function readPivotFieldHeaders(state: Immutable<WorkbookState>, sheetId: string, range: Immutable<CellRange>, budget: CalculationBudget) {
  const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
  const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
  const result: (Header & {readonly pivotId: string; readonly fieldIds: readonly string[]})[] = [];
  for (const report of Object.values(state.document.pivotTables)) {
    budget.charge("maxCellReads", 1);
    const retained = Object.hasOwn(state.calculation.pivots, report.id) ? state.calculation.pivots[report.id] : undefined;
    const layout = retained?.layout;
    if (report.sheetId !== sheetId || !retained || !layout || report.anchor.row > bottom || report.anchor.col > right
      || report.anchor.row + layout.height <= top || report.anchor.col + layout.width <= left) continue;
    for (const header of headers(layout, budget)) {
      budget.charge("maxCellReads", 1);
      const row = report.anchor.row + header.row, col = report.anchor.col + header.col;
      if (row < top || row > bottom || col < left || col > right) continue;
      const fieldIds = header.axis === "row" && retained.definition.reportLayout === "compact" ? retained.definition.rowFieldIds : [header.fieldId];
      budget.charge("maxMaterializedCells", 1 + fieldIds.length);
      result.push({...header, row, col, pivotId: report.id, fieldIds});
    }
  }
  return ownData(result);
}
