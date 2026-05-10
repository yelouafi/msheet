import type { RectBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableVisibleBounds } from "@msheet/core/tables";
import type {
  CellCoord,
  SpreadsheetTable,
} from "@msheet/core/types";
import type { CanvasTableRegion } from "./sheet-canvas-types";

export function getCanvasTableRegions(
  tables: readonly SpreadsheetTable[],
  activeCell: CellCoord,
): CanvasTableRegion[] {
  return tables.flatMap((table) => {
    const bounds = getSpreadsheetTableVisibleBounds(table);
    if (!bounds) return [];
    return {
      active: isCoordInBounds(activeCell, bounds),
      bounds,
      id: table.id,
      name: table.name,
      showTotals: !!table.showTotals,
    };
  });
}

function isCoordInBounds(coord: CellCoord, bounds: RectBounds): boolean {
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}
