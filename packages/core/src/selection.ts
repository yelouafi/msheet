import { iterateBounds, normalizeBounds, type RectBounds } from "./bounds";
import type { CellCoord, SelectionRange, SelectionState } from "./types";

export function normalizeRange(range: SelectionRange): RectBounds {
  return normalizeBounds(range);
}

export function isCellInRange(range: SelectionRange, row: number, col: number): boolean {
  const { topLeft, bottomRight } = normalizeRange(range);
  return row >= topLeft.row && row <= bottomRight.row && col >= topLeft.col && col <= bottomRight.col;
}

export function isCellSelected(selection: SelectionState, row: number, col: number): boolean {
  return selection.ranges.some((range) => isCellInRange(range, row, col));
}

export function* iterateRange(range: SelectionRange): Generator<CellCoord> {
  yield* iterateBounds(normalizeRange(range));
}

export function* iterateSelection(selection: SelectionState): Generator<CellCoord> {
  for (const range of selection.ranges) {
    yield* iterateRange(range);
  }
}

export function getSelectionBounds(selection: SelectionState): RectBounds {
  let minRow = Infinity;
  let minCol = Infinity;
  let maxRow = -Infinity;
  let maxCol = -Infinity;
  for (const range of selection.ranges) {
    const { topLeft, bottomRight } = normalizeRange(range);
    minRow = Math.min(minRow, topLeft.row);
    minCol = Math.min(minCol, topLeft.col);
    maxRow = Math.max(maxRow, bottomRight.row);
    maxCol = Math.max(maxCol, bottomRight.col);
  }
  return {
    topLeft: { row: minRow, col: minCol },
    bottomRight: { row: maxRow, col: maxCol },
  };
}

export function createSelection(coord: CellCoord): SelectionState {
  return {
    activeCell: coord,
    ranges: [{ start: coord, end: coord }],
  };
}
