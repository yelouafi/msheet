import {coalesceSelectionRanges} from "@msheet/core/selection";
import type {SelectionRange} from "@msheet/core/types";
import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState, CalculatedPivot} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
export type WorkbookPivotSelectionTarget = "report" | "labels" | "values";
type Layout = Immutable<CalculatedPivot["layout"]>;
const cache = new WeakMap<Layout, Partial<Record<WorkbookPivotSelectionTarget, readonly Immutable<SelectionRange>[]>>>();
const valueRoles = new Set(["value", "rowSubtotal", "columnSubtotal", "subtotal", "rowGrandTotal", "columnGrandTotal", "grandTotal"]);
/** Retained role-based regions include totals and exclude compact-layout gaps. */
export function readPivotSelectionRanges(state: Immutable<WorkbookState>, pivotId: string, target: WorkbookPivotSelectionTarget, budget: CalculationBudget) {
  if (!["report", "labels", "values"].includes(target)) throw new RangeError("Unknown PivotTable selection target.");
  budget.charge("maxCellReads", 1);
  const report = Object.hasOwn(state.document.pivotTables, pivotId) ? state.document.pivotTables[pivotId] : null;
  const layout = report ? state.calculation.pivots[pivotId]?.layout : null;
  if (!report || !layout?.width || !layout.height) return ownData([]);
  let local = cache.get(layout)?.[target];
  if (!local) {
    const cells: SelectionRange[] = [];
    if (target === "report") cells.push({start: {row: 0, col: 0}, end: {row: layout.height - 1, col: layout.width - 1}});
    else for (const cell of layout.cells) {
      budget.charge("maxCellReads", 1);
      const value = valueRoles.has(cell.role);
      if (target === "values" ? !value : cell.role === "blank" || value) continue;
      budget.charge("maxMaterializedCells", 1); cells.push({start: {...cell.offset}, end: {...cell.offset}});
    }
    local = ownData(coalesceSelectionRanges(cells, {charge: units => budget.charge("maxCellReads", units)}));
    // Failed or partial reads never populate the retained-layout cache.
    cache.set(layout, {...cache.get(layout), [target]: local});
  }
  budget.charge("maxMaterializedCells", local.length);
  return ownData(local.map(range => ({start: {row: report.anchor.row + range.start.row, col: report.anchor.col + range.start.col},
    end: {row: report.anchor.row + range.end.row, col: report.anchor.col + range.end.col}})));
}
