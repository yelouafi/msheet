import {
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import {
  getSpreadsheetTableVisibleBounds,
  isSpreadsheetTableHeaderRowVisible,
} from "@msheet/core/tables";
import type { SpreadsheetTable } from "@msheet/core/types";
import type { GridReadTable } from "./grid-read-types";
import {
  getCellAtSheetPoint,
  type GridLayoutMetrics,
} from "@msheet/grid-layout";
import type { SheetPoint } from "./transaction";

const TABLE_SELECTION_EDGE_SIZE = 6;

export type TableSelectionHitKind = "column" | "row" | "table";

export interface TableSelectionHit {
  kind: TableSelectionHitKind;
  tableId: string;
  bounds: RectBounds;
  includeHeaders: boolean;
}

export interface TableSelectionHitInput {
  activeSheetId: string;
  clickCount?: number;
  layout: GridLayoutMetrics;
  point: SheetPoint;
  tables: readonly GridReadTable[];
}

function isPointInsideRect(
  point: SheetPoint,
  rect: { left: number; right: number; top: number; bottom: number },
): boolean {
  return point.x >= rect.left
    && point.x < rect.right
    && point.y >= rect.top
    && point.y < rect.bottom;
}

function getTableRect(
  layout: GridLayoutMetrics,
  bounds: RectBounds,
): { left: number; right: number; top: number; bottom: number } | null {
  const left = layout.columnBoundaries[bounds.topLeft.col];
  const right = layout.columnBoundaries[bounds.bottomRight.col + 1];
  const top = layout.rowBoundaries[bounds.topLeft.row];
  const bottom = layout.rowBoundaries[bounds.bottomRight.row + 1];
  if (left === undefined || right === undefined || top === undefined || bottom === undefined) {
    return null;
  }
  if (right <= left || bottom <= top) return null;
  return { left, right, top, bottom };
}

function getTableDataBounds(table: GridReadTable, tableBounds: RectBounds): RectBounds | null {
  const topRow = table.hasHeaders ? tableBounds.topLeft.row + 1 : tableBounds.topLeft.row;
  const bottomRow = table.showTotals ? tableBounds.bottomRight.row - 1 : tableBounds.bottomRight.row;
  if (topRow > bottomRow) return null;

  return {
    topLeft: {
      row: topRow,
      col: tableBounds.topLeft.col,
    },
    bottomRight: {
      row: bottomRow,
      col: tableBounds.bottomRight.col,
    },
  };
}

function getTableColumnBounds(
  table: GridReadTable,
  tableBounds: RectBounds,
  columnIndex: number,
  includeHeaders: boolean,
): RectBounds | null {
  const col = tableBounds.topLeft.col + columnIndex;
  if (col < tableBounds.topLeft.col || col > tableBounds.bottomRight.col) return null;

  if (includeHeaders) {
    const topRow = isSpreadsheetTableHeaderRowVisible(table as SpreadsheetTable)
      ? tableBounds.topLeft.row
      : table.hasHeaders
        ? tableBounds.topLeft.row + 1
        : tableBounds.topLeft.row;
    if (topRow > tableBounds.bottomRight.row) return null;

    return {
      topLeft: { row: topRow, col },
      bottomRight: { row: tableBounds.bottomRight.row, col },
    };
  }

  const dataBounds = getTableDataBounds(table, tableBounds);
  if (!dataBounds) return null;
  return {
    topLeft: { row: dataBounds.topLeft.row, col },
    bottomRight: { row: dataBounds.bottomRight.row, col },
  };
}

function getTableRowBounds(tableBounds: RectBounds, row: number): RectBounds | null {
  if (row < tableBounds.topLeft.row || row > tableBounds.bottomRight.row) return null;
  return {
    topLeft: { row, col: tableBounds.topLeft.col },
    bottomRight: { row, col: tableBounds.bottomRight.col },
  };
}

export function getTableSelectionHit({
  activeSheetId,
  clickCount = 1,
  layout,
  point,
  tables,
}: TableSelectionHitInput): TableSelectionHit | null {
  const includeHeaders = clickCount >= 2;

  for (const table of tables) {
    if (table.sheetId !== activeSheetId) continue;

    const tableBounds = normalizeBounds(table.range);
    const visibleBounds = getSpreadsheetTableVisibleBounds(table as SpreadsheetTable);
    if (!visibleBounds) continue;

    const tableRect = getTableRect(layout, visibleBounds);
    if (!tableRect || !isPointInsideRect(point, tableRect)) continue;

    const coord = getCellAtSheetPoint(layout, point.x, point.y);
    if (!coord) continue;

    const onTopEdge = point.y >= tableRect.top && point.y < tableRect.top + TABLE_SELECTION_EDGE_SIZE;
    const onLeftEdge = point.x >= tableRect.left && point.x < tableRect.left + TABLE_SELECTION_EDGE_SIZE;

    if (onTopEdge && onLeftEdge) {
      const bounds = includeHeaders
        ? visibleBounds
        : getTableDataBounds(table, tableBounds) ?? visibleBounds;
      return {
        kind: "table",
        tableId: table.id,
        bounds,
        includeHeaders,
      };
    }

    if (onTopEdge) {
      const columnIndex = coord.col - tableBounds.topLeft.col;
      const bounds = getTableColumnBounds(table, tableBounds, columnIndex, includeHeaders);
      if (bounds) {
        return {
          kind: "column",
          tableId: table.id,
          bounds,
          includeHeaders,
        };
      }
    }

    if (onLeftEdge) {
      const bounds = getTableRowBounds(visibleBounds, coord.row);
      if (bounds) {
        return {
          kind: "row",
          tableId: table.id,
          bounds,
          includeHeaders: true,
        };
      }
    }
  }

  return null;
}
