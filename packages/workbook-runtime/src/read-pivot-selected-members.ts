import type {CellRange} from "@msheet/core/types";
import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState, CalculatedPivot} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
type Layout = Immutable<CalculatedPivot["layout"]>;
const indexes = new WeakMap<Layout, ReadonlyMap<string, Layout["cells"][number]>>();
/** Every selected cell must represent a member of the same field and axis.
 * Values come from retained member identities, never from formatted labels. */
export function readPivotSelectedMembers(state: Immutable<WorkbookState>, pivotId: string, ranges: readonly Immutable<CellRange>[], budget: CalculationBudget) {
  budget.charge("maxCellReads", 1);
  const report = Object.hasOwn(state.document.pivotTables, pivotId) ? state.document.pivotTables[pivotId] : null;
  const retained = report && Object.hasOwn(state.calculation.pivots, pivotId) ? state.calculation.pivots[pivotId] : null;
  if (!report || !retained || !ranges.length) return null;
  const layout = retained.layout;
  let index = indexes.get(layout);
  if (!index) {
    const next = new Map<string, Layout["cells"][number]>();
    for (const cell of layout.cells) {
      budget.charge("maxCellReads", 1);
      if ((cell.role !== "rowMember" && cell.role !== "columnMember") || !cell.fieldId || !cell.memberId) continue;
      budget.charge("maxMaterializedCells", 1);
      next.set(`${cell.offset.row}:${cell.offset.col}`, cell);
    }
    indexes.set(layout, next); index = next;
  }
  const ids = new Set<string>(); let fieldId: string | undefined, axis: "row" | "column" | undefined;
  for (const range of ranges) {
    budget.charge("maxCellReads", 1);
    const top = Math.min(range.start.row, range.end.row) - report.anchor.row, bottom = Math.max(range.start.row, range.end.row) - report.anchor.row;
    const left = Math.min(range.start.col, range.end.col) - report.anchor.col, right = Math.max(range.start.col, range.end.col) - report.anchor.col;
    if (top < 0 || left < 0 || bottom >= layout.height || right >= layout.width) return null;
    for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) {
      budget.charge("maxCellReads", 1);
      const cell = index.get(`${row}:${col}`), nextAxis = cell?.role === "rowMember" ? "row" : cell?.role === "columnMember" ? "column" : null;
      if (!nextAxis || !cell?.fieldId || !cell.memberId || fieldId && fieldId !== cell.fieldId || axis && axis !== nextAxis) return null;
      fieldId = cell.fieldId; axis = nextAxis;
      if (!ids.has(cell.memberId)) {budget.charge("maxMaterializedCells", 1); ids.add(cell.memberId);}
    }
  }
  if (!fieldId || !axis) return null;
  type Node = Immutable<CalculatedPivot["result"]["rowTree"][number]>;
  const members: {id: string; value: Node["value"]}[] = [];
  const visit = (nodes: readonly Node[]) => {for (const node of nodes) {
    budget.charge("maxCellReads", 1);
    if (node.fieldId === fieldId && ids.has(node.id)) {budget.charge("maxMaterializedCells", 1); members.push({id: node.id, value: node.value});}
    visit(node.children);
  }};
  visit(axis === "row" ? retained.result.rowTree : retained.result.columnTree);
  return members.length === ids.size ? ownData({fieldId, axis, members}) : null;
}
