import { getSpreadsheetTableVisibleBounds } from "@msheet/core/tables";
import type {
  CellCoord,
  SpreadsheetTable,
} from "@msheet/core/types";
import type { CanvasTableRegion } from "./sheet-canvas-types";
import { isCoordInBounds } from "./sheet-canvas-table-utils";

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
