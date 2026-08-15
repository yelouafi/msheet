import type { CellCoord, MergeRegion, SelectionRange } from "./types";

export interface RectBounds {
  topLeft: CellCoord;
  bottomRight: CellCoord;
}

export type BoundsLike = SelectionRange | MergeRegion | RectBounds;

export function normalizeBounds(range: BoundsLike): RectBounds {
  const start = "start" in range ? range.start : range.topLeft;
  const end = "end" in range ? range.end : range.bottomRight;
  return {
    topLeft: {
      row: Math.min(start.row, end.row),
      col: Math.min(start.col, end.col),
    },
    bottomRight: {
      row: Math.max(start.row, end.row),
      col: Math.max(start.col, end.col),
    },
  };
}

export function boundsToRegion(bounds: RectBounds): MergeRegion {
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
  };
}

export function cellBounds(coord: CellCoord): RectBounds {
  return {
    topLeft: { ...coord },
    bottomRight: { ...coord },
  };
}

export function isSingleCellBounds(bounds: RectBounds): boolean {
  return (
    bounds.topLeft.row === bounds.bottomRight.row &&
    bounds.topLeft.col === bounds.bottomRight.col
  );
}

export function areBoundsEqual(a: RectBounds, b: RectBounds): boolean {
  return (
    a.topLeft.row === b.topLeft.row &&
    a.topLeft.col === b.topLeft.col &&
    a.bottomRight.row === b.bottomRight.row &&
    a.bottomRight.col === b.bottomRight.col
  );
}

export function isCoordInBounds(bounds: RectBounds, coord: CellCoord): boolean {
  return (
    coord.row >= bounds.topLeft.row &&
    coord.row <= bounds.bottomRight.row &&
    coord.col >= bounds.topLeft.col &&
    coord.col <= bounds.bottomRight.col
  );
}

export function doBoundsIntersect(a: RectBounds, b: RectBounds): boolean {
  return !(
    a.bottomRight.row < b.topLeft.row ||
    a.topLeft.row > b.bottomRight.row ||
    a.bottomRight.col < b.topLeft.col ||
    a.topLeft.col > b.bottomRight.col
  );
}

export function isBoundsContained(container: RectBounds, target: RectBounds): boolean {
  return (
    target.topLeft.row >= container.topLeft.row &&
    target.bottomRight.row <= container.bottomRight.row &&
    target.topLeft.col >= container.topLeft.col &&
    target.bottomRight.col <= container.bottomRight.col
  );
}

export function unionBounds(a: RectBounds, b: RectBounds): RectBounds {
  return {
    topLeft: {
      row: Math.min(a.topLeft.row, b.topLeft.row),
      col: Math.min(a.topLeft.col, b.topLeft.col),
    },
    bottomRight: {
      row: Math.max(a.bottomRight.row, b.bottomRight.row),
      col: Math.max(a.bottomRight.col, b.bottomRight.col),
    },
  };
}

export function* iterateBounds(bounds: RectBounds): Generator<CellCoord> {
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row++) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col++) {
      yield { row, col };
    }
  }
}
