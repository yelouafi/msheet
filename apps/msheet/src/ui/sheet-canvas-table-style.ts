import {
  getSpreadsheetTableVisibleBounds,
  normalizeBounds,
  normalizeSpreadsheetTableStyleOptions,
} from "./spreadsheet-ui-session";
import {
  TABLE_BANDED_COLUMN_FILL,
  TABLE_BANDED_ROW_FILL,
  TABLE_EMPHASIZED_COLUMN_FILL,
  TABLE_HEADER_FILL,
  TABLE_HEADER_TEXT,
  TABLE_TOTAL_ROW_FILL,
  type CanvasTableCellStyle,
  type CanvasTableRegion,
} from "@msheet/renderer";
import type {
  CellCoord,
  RectBounds,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";

export {
  TABLE_ACTIVE_BORDER,
  TABLE_BANDED_COLUMN_FILL,
  TABLE_BANDED_ROW_FILL,
  TABLE_BORDER,
  TABLE_EMPHASIZED_COLUMN_FILL,
  TABLE_HEADER_FILL,
  TABLE_HEADER_TEXT,
  TABLE_TOTAL_ROW_FILL,
  TABLE_TOTAL_ROW_SEPARATOR,
  type CanvasTableCellStyle,
  type CanvasTableRegion,
} from "@msheet/renderer";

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
