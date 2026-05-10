import type { RectBounds } from "@msheet/core/bounds";
import type { CellCoord } from "@msheet/core/types";

export function isCoordInBounds(coord: CellCoord, bounds: RectBounds): boolean {
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}
