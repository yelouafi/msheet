import { normalizeBounds, isCoordInBounds } from "./bounds";
import { getSpreadsheetTableVisibleBounds, normalizeSpreadsheetTableStyleOptions } from "./tables";
import type { CellCoord, CellFormat, SpreadsheetTable } from "./types";
import { mergeCellFormats } from "./cell-format";
import { normalizeDocumentColor } from "./document-colors";

export const TABLE_HEADER_FILL = "#1f5f7a";
export const TABLE_HEADER_TEXT = "#fff";
export const TABLE_BANDED_ROW_FILL = "#eef7fb";
export const TABLE_BANDED_COLUMN_FILL = "#f7fbfd";
export const TABLE_EMPHASIZED_COLUMN_FILL = "#e5f2f7";
export const TABLE_TOTAL_ROW_FILL = "#f3f6f8";
export const TABLE_TOTAL_ROW_SEPARATOR = "#4472c4";

export interface SpreadsheetTableCellStyle {
  backgroundColor: string | null;
  bold?: boolean;
  hidden?: boolean;
  textColor?: string;
}

/** Explicit format layers for the replacement read path. Table colors are
 * defaults beneath authored colors; table emphasis overrides authored bold.
 * Conditional rules are evaluated separately and compose last, including false
 * values. Hidden table content remains a visibility fact, not a cell format. */
export function resolveSpreadsheetTableCellFormat(authored: Readonly<CellFormat> | undefined,
  table: Readonly<SpreadsheetTableCellStyle> | null, conditional?: Readonly<CellFormat>) {
  const base = {...authored};
  if (table?.backgroundColor && authored?.bgColor === undefined) base.bgColor = normalizeDocumentColor(table.backgroundColor);
  if (table?.textColor && authored?.textColor === undefined) base.textColor = normalizeDocumentColor(table.textColor);
  if (table?.bold) base.bold = true;
  return {format: mergeCellFormats(base, conditional), hidden: table?.hidden === true};
}

/** Shared table format defaults; no canvas, layout, viewport or mutable state. */
export function getSpreadsheetTableCellStyle(
  tables: readonly Pick<SpreadsheetTable, "range" | "hasHeaders" | "showTotals" | "style">[],
  coord: CellCoord,
): SpreadsheetTableCellStyle | null {
  for (const table of tables) {
    const bounds = normalizeBounds(table.range);
    if (!isCoordInBounds(bounds, coord)) continue;

    const style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
    if (table.hasHeaders && !style.showHeaderRow && coord.row === bounds.topLeft.row) {
      return {
        backgroundColor: null,
        hidden: true,
      };
    }

    const visibleBounds = getSpreadsheetTableVisibleBounds(table);
    if (!visibleBounds || !isCoordInBounds(visibleBounds, coord)) continue;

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
