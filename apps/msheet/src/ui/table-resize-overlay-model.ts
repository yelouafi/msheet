import {
  getBoundsLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import {
  normalizeBounds,
  type CellCoord,
  type RectBounds,
  type SpreadsheetTable,
} from "./spreadsheet-ui-session";

export interface TableResizePreview {
  tableId: string;
  bounds: RectBounds;
}

export function getTableBounds(table: SpreadsheetTable): RectBounds {
  return normalizeBounds(table.range);
}

export function getTableResizeBounds(
  table: SpreadsheetTable,
  target: CellCoord,
): RectBounds {
  const bounds = getTableBounds(table);
  return {
    topLeft: { ...bounds.topLeft },
    bottomRight: {
      row: Math.max(bounds.topLeft.row, target.row),
      col: Math.max(bounds.topLeft.col, target.col),
    },
  };
}

export function findActiveTable(
  tables: readonly SpreadsheetTable[],
  activeSheetId: string,
  activeCell: CellCoord,
): SpreadsheetTable | null {
  return tables.find((table) =>
    table.sheetId === activeSheetId
    && isCoordInBounds(activeCell, getTableBounds(table))
  ) ?? null;
}

export function getTableResizeLayoutRect(
  layout: GridLayoutMetrics,
  bounds: RectBounds,
): LayoutRect | null {
  return getBoundsLayoutRect(layout, bounds);
}

function isCoordInBounds(coord: CellCoord, bounds: RectBounds): boolean {
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}
