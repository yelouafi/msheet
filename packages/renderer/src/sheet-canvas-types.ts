import type {CellTextIndentSide} from "./cell-text-line-layout";
import type {resolveCanvasCellTextRun} from "./sheet-canvas-cell-style";
import type { RectBounds } from "@msheet/core/bounds";
import type { CellFormatDataBar, CellFormatIconSet, CellWrapStyle } from "@msheet/core/types";
import type { LayoutRect } from "@msheet/grid-layout";
import type { FormattedCellDisplay, WorkbookCheckboxReadModel } from "@msheet/session";

export type CanvasCheckboxReadModel = WorkbookCheckboxReadModel;

export const SHEET_CELL_PADDING_X = 4;
export const SHEET_CELL_PADDING_Y = 2;
export const SHEET_CELL_INDENT_WIDTH = 12;

export { TABLE_HEADER_FILL, TABLE_HEADER_TEXT, TABLE_BANDED_ROW_FILL, TABLE_BANDED_COLUMN_FILL, TABLE_EMPHASIZED_COLUMN_FILL, TABLE_TOTAL_ROW_FILL } from "@msheet/core/table-cell-style";
export { TABLE_TOTAL_ROW_SEPARATOR } from "@msheet/core/table-cell-style";
export const TABLE_BORDER = "#6aa3bd";
/** The chrome accent: --color-accent (Tailwind blue-600) in apps/msheet/src/index.css (docs/ui-shell.md: one accent color). */
export const TABLE_ACTIVE_BORDER = "#155dfc";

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
  checkbox?: CanvasCheckboxReadModel;
  dataBar?: CellFormatDataBar;
  iconSet?: CellFormatIconSet;
  hasNote?: boolean;
  displayValue: string;
  textRuns?: readonly ReturnType<typeof resolveCanvasCellTextRun>[];
  fill?: FormattedCellDisplay["fill"];
  isNumeric?: boolean;
  font: string;
  fontSize: number;
  indentLevel?: number;
  indentSide?: CellTextIndentSide;
  lineHeight: number;
  rect: LayoutRect;
  selectionBackgroundColor?: string;
  strikethrough: boolean;
  textAlign: "center" | "left" | "right";
  textClipRect: CanvasCellTextClipRect;
  /** Run layout leaves the cell background and controls in their own rectangle. */
  textLayoutRect?: LayoutRect;
  centerAcrossRun?: CanvasCellTextClipRect;
  textColor: string;
  underline: boolean;
  verticalAlign: CanvasCellVerticalAlign;
  wrapStyle: CanvasCellWrapStyle;
}

export type { SpreadsheetTableCellStyle as CanvasTableCellStyle } from "@msheet/core/table-cell-style";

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
