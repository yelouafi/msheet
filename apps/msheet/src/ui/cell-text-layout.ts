import type { CellData, CellWrapStyle } from "@msheet/engine/core/types";
import {
  DEFAULT_CELL_FONT_SIZE,
  normalizeCellFontSize,
} from "@msheet/engine/cell-format";
import { isNumericValue } from "@msheet/engine/numeric";
import { DISPLAY_FORMAT_PLAIN_TEXT } from "@msheet/engine/display-format";

export const CELL_TEXT_SIZE = DEFAULT_CELL_FONT_SIZE;
export const CELL_LINE_HEIGHT = 20;
export const CELL_PADDING_X = 4;
export const CELL_PADDING_Y = 2;
export const CELL_EDITOR_BORDER_WIDTH = 2;
export const CELL_FONT_FAMILY =
  'ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif';

export type CellVerticalAlign = "top" | "middle" | "bottom";
export type CellTextDecorationLine =
  | "none"
  | "underline"
  | "line-through"
  | "underline line-through";

export interface CellTextDecorations {
  underline: boolean;
  strikethrough: boolean;
}

export function getCellTextAlign(cell: CellData | undefined): "left" | "center" | "right" {
  if (cell?.format?.align) return cell.format.align;
  if (cell?.format?.displayFormat === DISPLAY_FORMAT_PLAIN_TEXT) return "left";
  return isNumericValue(cell?.value) ? "right" : "left";
}

export function getCellWrapStyle(cell: CellData | undefined): CellWrapStyle {
  return cell?.format?.wrapStyle ?? "overflow";
}

export function getCellWhiteSpace(wrapStyle: CellWrapStyle): "pre" | "pre-wrap" {
  return wrapStyle === "wrap" ? "pre-wrap" : "pre";
}

export function getCellOverflowWrap(wrapStyle: CellWrapStyle): "normal" | "break-word" {
  return wrapStyle === "wrap" ? "break-word" : "normal";
}

export function getCellVerticalAlign(cell: CellData | undefined): CellVerticalAlign {
  return cell?.format?.verticalAlign ?? "middle";
}

export function getCellFontFamily(cell: CellData | undefined): string {
  return cell?.format?.fontFamily ?? CELL_FONT_FAMILY;
}

export function getCellTextSize(cell: CellData | undefined): number {
  return normalizeCellFontSize(cell?.format?.fontSize) ?? CELL_TEXT_SIZE;
}

export function getCellLineHeightForSize(fontSize: number): number {
  return Math.max(fontSize, Math.round((fontSize * CELL_LINE_HEIGHT) / CELL_TEXT_SIZE));
}

export function getCellLineHeight(cell: CellData | undefined): number {
  return getCellLineHeightForSize(getCellTextSize(cell));
}

export function getCellFontStyle(cell: CellData | undefined): "normal" | "italic" {
  return cell?.format?.italic ? "italic" : "normal";
}

export function getCellFontWeight(cell: CellData | undefined): 400 | 700 {
  return cell?.format?.bold ? 700 : 400;
}

export function getCellTextDecorations(cell: CellData | undefined): CellTextDecorations {
  return {
    underline: !!cell?.format?.underline,
    strikethrough: !!cell?.format?.strikethrough,
  };
}

export function getCellTextDecorationLine(cell: CellData | undefined): CellTextDecorationLine {
  const { underline, strikethrough } = getCellTextDecorations(cell);
  if (underline && strikethrough) return "underline line-through";
  if (underline) return "underline";
  if (strikethrough) return "line-through";
  return "none";
}

export function getCanvasCellFont(cell: CellData | undefined): string {
  const style = getCellFontStyle(cell);
  const weight = getCellFontWeight(cell);
  return `${style === "italic" ? "italic " : ""}${weight} ${getCellTextSize(cell)}px ${getCellFontFamily(cell)}`;
}

export function getEditorTextInsets(borderWidth: number = CELL_EDITOR_BORDER_WIDTH) {
  return {
    x: Math.max(0, CELL_PADDING_X - borderWidth),
    y: Math.max(0, CELL_PADDING_Y - borderWidth),
  };
}

export function getCellVerticalInsets(
  cellHeight: number,
  contentHeight: number,
  verticalAlign: CellVerticalAlign,
) {
  let top = CELL_PADDING_Y;
  if (verticalAlign === "middle") {
    top = Math.max(CELL_PADDING_Y, (cellHeight - contentHeight) / 2);
  } else if (verticalAlign === "bottom") {
    top = Math.max(CELL_PADDING_Y, cellHeight - contentHeight - CELL_PADDING_Y);
  }

  return {
    top,
    bottom: Math.max(0, cellHeight - contentHeight - top),
  };
}

export function getEditorVerticalInsets(
  cellHeight: number,
  contentHeight: number,
  verticalAlign: CellVerticalAlign,
  borderWidth: number = CELL_EDITOR_BORDER_WIDTH,
) {
  const outerInsets = getCellVerticalInsets(cellHeight, contentHeight, verticalAlign);
  const top = Math.max(0, outerInsets.top - borderWidth);
  const bottom = Math.max(0, outerInsets.bottom - borderWidth);

  return { top, bottom };
}
