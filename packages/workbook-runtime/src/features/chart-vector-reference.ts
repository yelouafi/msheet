import type {ChartReferencePoint} from "./chart-reference-vectors";
import type {ChartRangeReference} from "../model/chart";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";

/** Preserve every raw sample, including blanks and hidden cells, in source order. */
export function chartVectorReference(points: readonly Immutable<ChartReferencePoint>[], budget: CalculationBudget): Immutable<ChartRangeReference> {
  const areas: {start: {row: number; col: number}; end: {row: number; col: number}}[] = [];
  let sheetId: string | undefined;
  for (const point of points) {
    budget.charge("maxCellReads", 1);
    if (point.sheetId === null || point.row === null || point.col === null || sheetId !== undefined && sheetId !== point.sheetId)
      throw new TypeError("A chart role requires worksheet references on one sheet.");
    sheetId = point.sheetId;
    const previous = areas.at(-1);
    if (previous && previous.start.col === previous.end.col && point.col === previous.end.col && point.row === previous.end.row + 1)
      previous.end.row = point.row;
    else if (previous && previous.start.row === previous.end.row && point.row === previous.end.row && point.col === previous.end.col + 1)
      previous.end.col = point.col;
    else {budget.charge("maxMaterializedCells", 1); areas.push({start: {row: point.row, col: point.col}, end: {row: point.row, col: point.col}});}
  }
  if (sheetId === undefined || !areas.length) throw new TypeError("A chart role requires source samples.");
  return ownData(areas.length === 1 ? {sheetId, range: areas[0]} : {sheetId, areas});
}
