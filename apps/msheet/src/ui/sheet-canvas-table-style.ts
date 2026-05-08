import {
  getSpreadsheetTableVisibleBounds,
  normalizeBounds,
  normalizeSpreadsheetTableStyleOptions,
} from "./spreadsheet-ui-session";
import type {
  CellCoord,
  RectBounds,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";

export const TABLE_HEADER_FILL = "#1f5f7a";
export const TABLE_HEADER_TEXT = "#fff";
export const TABLE_BANDED_ROW_FILL = "#eef7fb";
export const TABLE_BANDED_COLUMN_FILL = "#f7fbfd";
export const TABLE_EMPHASIZED_COLUMN_FILL = "#e5f2f7";
export const TABLE_TOTAL_ROW_FILL = "#f3f6f8";
export const TABLE_TOTAL_ROW_SEPARATOR = "#4472c4";
export const TABLE_BORDER = "#6aa3bd";
export const TABLE_ACTIVE_BORDER = "#107c41";

export interface CanvasTableCellStyle {
  backgroundColor: string | null;
  bold?: boolean;
  hidden?: boolean;
  textColor?: string;
}

export interface CanvasTableRegion {
  id: string;
  name: string;
  bounds: RectBounds;
  active: boolean;
  showTotals: boolean;
}

export function getCanvasTableRegions(
  tables: readonly SpreadsheetTable[],
  activeCell: CellCoord,
): CanvasTableRegion[] {
  return tables.flatMap((table) => {
    const bounds = getSpreadsheetTableVisibleBounds(table);
    if (!bounds) return [];
    return {
      id: table.id,
      name: table.name,
      bounds,
      active: isCoordInBounds(activeCell, bounds),
      showTotals: !!table.showTotals,
    };
  });
}

export function getCanvasTableCellStyle(
  tables: readonly SpreadsheetTable[],
  coord: CellCoord,
): CanvasTableCellStyle | null {
  for (const table of tables) {
    const bounds = normalizeBounds(table.range);
    if (!isCoordInBounds(coord, bounds)) continue;

    const style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
    if (table.hasHeaders && !style.showHeaderRow && coord.row === bounds.topLeft.row) {
      return {
        backgroundColor: null,
        hidden: true,
      };
    }

    const visibleBounds = getSpreadsheetTableVisibleBounds(table);
    if (!visibleBounds || !isCoordInBounds(coord, visibleBounds)) continue;

    const columnIndex = coord.col - bounds.topLeft.col;
    const isFirstColumn = columnIndex === 0;
    const isLastColumn = coord.col === bounds.bottomRight.col;
    const emphasizeColumn =
      (style.firstColumn && isFirstColumn)
      || (style.lastColumn && isLastColumn);
    const isHeader = table.hasHeaders && style.showHeaderRow && coord.row === bounds.topLeft.row;
    if (isHeader) {
      return {
        backgroundColor: TABLE_HEADER_FILL,
        bold: true,
        textColor: TABLE_HEADER_TEXT,
      };
    }

    if (table.showTotals && coord.row === bounds.bottomRight.row) {
      return {
        backgroundColor: TABLE_TOTAL_ROW_FILL,
        bold: emphasizeColumn || isFirstColumn,
      };
    }

    const bodyStartRow = table.hasHeaders ? bounds.topLeft.row + 1 : bounds.topLeft.row;
    const bandIndex = coord.row - bodyStartRow;
    const bandedRowFill = style.bandedRows && bandIndex >= 0 && bandIndex % 2 === 0;
    const bandedColumnFill = style.bandedColumns && columnIndex % 2 === 0;
    return {
      backgroundColor: emphasizeColumn
        ? TABLE_EMPHASIZED_COLUMN_FILL
        : bandedRowFill
          ? TABLE_BANDED_ROW_FILL
          : bandedColumnFill
            ? TABLE_BANDED_COLUMN_FILL
            : null,
      bold: emphasizeColumn,
    };
  }

  return null;
}

function isCoordInBounds(coord: CellCoord, bounds: RectBounds): boolean {
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}
