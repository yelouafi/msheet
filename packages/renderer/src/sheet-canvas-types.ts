import type { RectBounds } from "@msheet/core/bounds";
import type { CellFormatDataBar, CellFormatIconSet, CellWrapStyle } from "@msheet/core/types";
import type { LayoutRect } from "@msheet/grid-layout";
import type { SpreadsheetCheckboxReadModel } from "@msheet/session";

export const SHEET_CELL_PADDING_X = 4;
export const SHEET_CELL_PADDING_Y = 2;
export const SHEET_CELL_INDENT_WIDTH = 12;

export const TABLE_HEADER_FILL = "#1f5f7a";
export const TABLE_HEADER_TEXT = "#fff";
export const TABLE_BANDED_ROW_FILL = "#eef7fb";
export const TABLE_BANDED_COLUMN_FILL = "#f7fbfd";
export const TABLE_EMPHASIZED_COLUMN_FILL = "#e5f2f7";
export const TABLE_TOTAL_ROW_FILL = "#f3f6f8";
export const TABLE_TOTAL_ROW_SEPARATOR = "#4472c4";
export const TABLE_BORDER = "#6aa3bd";
export const TABLE_ACTIVE_BORDER = "#107c41";

export type CanvasCellVerticalAlign = "top" | "middle" | "bottom";
export type CanvasCellWrapStyle = CellWrapStyle;

export interface CanvasCellTextClipRect {
  left: number;
  width: number;
}

export interface CanvasCell {
  backgroundColor: string | null;
  backgroundPaintLayer: "under-grid" | "over-grid";
  bounds: RectBounds;
  checkbox?: SpreadsheetCheckboxReadModel;
  dataBar?: CellFormatDataBar;
  iconSet?: CellFormatIconSet;
  displayValue: string;
  font: string;
  fontSize: number;
  indentLevel?: number;
  lineHeight: number;
  rect: LayoutRect;
  selectionBackgroundColor?: string;
  selectionBackgroundBlocked?: boolean;
  strikethrough: boolean;
  textAlign: "center" | "left" | "right";
  textClipRect: CanvasCellTextClipRect;
  textColor: string;
  underline: boolean;
  verticalAlign: CanvasCellVerticalAlign;
  wrapStyle: CanvasCellWrapStyle;
}

export interface CanvasTableCellStyle {
  backgroundColor: string | null;
  bold?: boolean;
  hidden?: boolean;
  textColor?: string;
}

export interface CanvasTableRegion {
  active: boolean;
  bounds: RectBounds;
  id: string;
  name: string;
  showTotals: boolean;
}

export function getCanvasCellVerticalInsets(
  cellHeight: number,
  contentHeight: number,
  verticalAlign: CanvasCellVerticalAlign,
) {
  let top = SHEET_CELL_PADDING_Y;
  if (verticalAlign === "middle") {
    top = Math.max(SHEET_CELL_PADDING_Y, (cellHeight - contentHeight) / 2);
  } else if (verticalAlign === "bottom") {
    top = Math.max(SHEET_CELL_PADDING_Y, cellHeight - contentHeight - SHEET_CELL_PADDING_Y);
  }

  return {
    top,
    bottom: Math.max(0, cellHeight - contentHeight - top),
  };
}
