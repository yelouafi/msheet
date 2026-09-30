import type {SheetObjectAnchor} from "@msheet/core/types";
import type {GridLayoutMetrics, LayoutRect} from "@msheet/grid-layout";

export function createGridSheetObjectAnchorFromSheetRect(
  layout: GridLayoutMetrics | undefined,
  sheetRect: LayoutRect,
): SheetObjectAnchor {
  const cell = layout
    ? {
        col: findNearestAnchorBoundaryIndex(layout.columnBoundaries, sheetRect.left),
        row: findNearestAnchorBoundaryIndex(layout.rowBoundaries, sheetRect.top),
      }
    : { row: 0, col: 0 };
  const left = layout?.columnBoundaries[cell.col] ?? 0;
  const top = layout?.rowBoundaries[cell.row] ?? 0;

  return {
    cell,
    offsetX: Math.round(sheetRect.left - left),
    offsetY: Math.round(sheetRect.top - top),
    width: Math.max(24, Math.round(sheetRect.width)),
    height: Math.max(24, Math.round(sheetRect.height)),
  };
}

function findNearestAnchorBoundaryIndex(boundaries: readonly number[], offset: number): number {
  const count = boundaries.length - 1;
  if (count <= 0) return 0;
  const lastCellIndex = Math.max(0, count - 1);

  let nearestIndex = 0;
  let nearestDistance = Number.POSITIVE_INFINITY;
  for (let index = 0; index <= lastCellIndex; index += 1) {
    const boundary = boundaries[index] ?? 0;
    const distance = Math.abs(offset - boundary);
    if (distance < nearestDistance) {
      nearestDistance = distance;
      nearestIndex = index;
    }
  }

  return nearestIndex;
}
