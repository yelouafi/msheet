import type {MergeRegion} from "@msheet/core/types";
import type {CalculationBudget} from "../model/calculation-limits";

/** Coordinate-compressed row sweep. Inclusive starts precede ends at the same
 * row, so sharing a cell is overlap but adjacent rectangles remain legal.
 * Each event updates O(log n) index nodes; no worksheet cells are enumerated. */
export function validateDocumentMergeOverlap(ranges: readonly MergeRegion[], budget: CalculationBudget) {
  budget.charge("maxMaterializedCells", ranges.length * 4);
  const columns = [...new Set(ranges.flatMap(range => [range.start.col, range.end.col]))];
  columns.sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a - b;});
  const indexes = new Map(columns.map((col, index) => [col, index]));
  const events = ranges.flatMap(range => {
    const start = indexes.get(range.start.col)!, end = indexes.get(range.end.col)!;
    return [{row: range.start.row, start, end, delta: 1}, {row: range.end.row, start, end, delta: -1}];
  });
  events.sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a.row - b.row || b.delta - a.delta;});
  budget.charge("maxMaterializedCells", columns.length * 8);
  const maximum = new Float64Array(columns.length * 4), lazy = new Float64Array(columns.length * 4);
  function add(node: number, left: number, right: number, start: number, end: number, delta: number): void {
    budget.charge("maxCellReads", 1);
    if (start <= left && right <= end) {maximum[node] += delta; lazy[node] += delta; return;}
    const middle = Math.floor((left + right) / 2);
    if (start <= middle) add(node * 2, left, middle, start, end, delta);
    if (end > middle) add(node * 2 + 1, middle + 1, right, start, end, delta);
    maximum[node] = lazy[node] + Math.max(maximum[node * 2], maximum[node * 2 + 1]);
  }
  for (const event of events) {
    add(1, 0, columns.length - 1, event.start, event.end, event.delta);
    if (maximum[1] > 1) throw new TypeError("Document merge rectangles overlap.");
  }
}
