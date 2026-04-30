import type { CellCoord, SelectionRange, SelectionState } from "@msheet/core/types";

export function normalizeRange(range: SelectionRange): { topLeft: CellCoord; bottomRight: CellCoord } {
  return {
    topLeft: {
      row: Math.min(range.start.row, range.end.row),
      col: Math.min(range.start.col, range.end.col),
    },
    bottomRight: {
      row: Math.max(range.start.row, range.end.row),
      col: Math.max(range.start.col, range.end.col),
    },
  };
}

export function isCellInRange(range: SelectionRange, row: number, col: number): boolean {
  const { topLeft, bottomRight } = normalizeRange(range);
  return row >= topLeft.row && row <= bottomRight.row && col >= topLeft.col && col <= bottomRight.col;
}

export function isCellSelected(selection: SelectionState, row: number, col: number): boolean {
  return selection.ranges.some((range) => isCellInRange(range, row, col));
}

export function* iterateRange(range: SelectionRange): Generator<CellCoord> {
  const { topLeft, bottomRight } = normalizeRange(range);
  for (let r = topLeft.row; r <= bottomRight.row; r++) {
    for (let c = topLeft.col; c <= bottomRight.col; c++) {
      yield { row: r, col: c };
    }
  }
}

export function* iterateSelection(selection: SelectionState): Generator<CellCoord> {
  for (const range of selection.ranges) {
    yield* iterateRange(range);
  }
}

export function getSelectionBounds(selection: SelectionState): { topLeft: CellCoord; bottomRight: CellCoord } {
  let minRow = Infinity, minCol = Infinity, maxRow = -Infinity, maxCol = -Infinity;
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
