import type { CellData } from "../engine/core/types";

export const CELL_TEXT_SIZE = 13;
export const CELL_LINE_HEIGHT = 20;
export const CELL_PADDING_X = 4;
export const CELL_PADDING_Y = 2;
export const CELL_EDITOR_BORDER_WIDTH = 2;
export const CELL_FONT_FAMILY =
  'ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif';

export function getCellTextAlign(cell: CellData | undefined): "left" | "center" | "right" {
  if (cell?.format?.align) return cell.format.align;
  return typeof cell?.value === "number" ? "right" : "left";
}

export function getCellFontStyle(cell: CellData | undefined): "normal" | "italic" {
  return cell?.format?.italic ? "italic" : "normal";
}

export function getCellFontWeight(cell: CellData | undefined): 400 | 700 {
  return cell?.format?.bold ? 700 : 400;
}

export function getCanvasCellFont(cell: CellData | undefined): string {
  const style = getCellFontStyle(cell);
  const weight = getCellFontWeight(cell);
  return `${style === "italic" ? "italic " : ""}${weight} ${CELL_TEXT_SIZE}px ${CELL_FONT_FAMILY}`;
}

export function getEditorTextInsets(borderWidth: number = CELL_EDITOR_BORDER_WIDTH) {
  return {
    x: Math.max(0, CELL_PADDING_X - borderWidth),
    y: Math.max(0, CELL_PADDING_Y - borderWidth),
  };
}

export function getEditorVerticalInsets(
  cellHeight: number,
  contentHeight: number,
  borderWidth: number = CELL_EDITOR_BORDER_WIDTH,
) {
  const topInset = Math.max(CELL_PADDING_Y, (cellHeight - contentHeight) / 2);
  const top = Math.max(0, topInset - borderWidth);
  const bottom = Math.max(0, cellHeight - contentHeight - top - (borderWidth * 2));

  return { top, bottom };
}
