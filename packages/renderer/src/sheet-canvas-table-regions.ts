import { getSpreadsheetTableVisibleBounds } from "@msheet/core/tables";
import type {
  CellCoord,
  SpreadsheetTable,
} from "@msheet/core/types";
import type { GridReadTable } from "./grid-read-types";
import type { CanvasTableRegion } from "./sheet-canvas-types";
import { isCoordInBounds } from "./sheet-canvas-table-utils";

export function getCanvasTableRegions(
  tables: readonly GridReadTable[],
  activeCell: CellCoord,
): CanvasTableRegion[] {
  return tables.flatMap((table) => {
    const bounds = getSpreadsheetTableVisibleBounds(table as SpreadsheetTable);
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
