import {
  DEFAULT_CELL_FONT_SIZE,
  normalizeCellIndent,
  normalizeCellFontSize,
} from "@msheet/core/cell-format";
import type { CellWrapStyle } from "@msheet/core/types";
import type { GridReadCell } from "./grid-read-types";

export const CANVAS_CELL_TEXT_SIZE = DEFAULT_CELL_FONT_SIZE;
export const CANVAS_CELL_LINE_HEIGHT = 20;
export const CANVAS_CELL_FONT_FAMILY =
  'ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif';

export type CanvasCellTextDecorationLine =
  | "none"
  | "underline"
  | "line-through"
  | "underline line-through";

export interface CanvasCellTextDecorations {
  underline: boolean;
  strikethrough: boolean;
}

export function getCanvasCellWrapStyle(cell: GridReadCell | undefined): CellWrapStyle {
  return cell?.format?.wrapStyle ?? "overflow";
}

export function getCanvasCellIndentLevel(cell: GridReadCell | undefined): number {
  return normalizeCellIndent(cell?.format?.indent) ?? 0;
}

export function getCanvasCellVerticalAlign(
  cell: GridReadCell | undefined,
): "top" | "middle" | "bottom" {
  return cell?.format?.verticalAlign ?? "middle";
}

export function getCanvasCellFontFamily(cell: GridReadCell | undefined): string {
  return cell?.format?.fontFamily ?? CANVAS_CELL_FONT_FAMILY;
}

export function getCanvasCellTextSize(cell: GridReadCell | undefined): number {
  return normalizeCellFontSize(cell?.format?.fontSize) ?? CANVAS_CELL_TEXT_SIZE;
}

export function getCanvasCellLineHeightForSize(fontSize: number): number {
  return Math.max(
    fontSize,
    Math.round((fontSize * CANVAS_CELL_LINE_HEIGHT) / CANVAS_CELL_TEXT_SIZE),
  );
}

export function getCanvasCellLineHeight(cell: GridReadCell | undefined): number {
  return getCanvasCellLineHeightForSize(getCanvasCellTextSize(cell));
}

export function getCanvasCellFontStyle(cell: GridReadCell | undefined): "normal" | "italic" {
  return cell?.format?.italic ? "italic" : "normal";
}

export function getCanvasCellFontWeight(cell: GridReadCell | undefined): 400 | 700 {
  return cell?.format?.bold ? 700 : 400;
}

export function getCanvasCellTextDecorations(
  cell: GridReadCell | undefined,
): CanvasCellTextDecorations {
  return {
    underline: !!cell?.format?.underline || !!cell?.hyperlink,
    strikethrough: !!cell?.format?.strikethrough,
  };
}

export function getCanvasCellTextDecorationLine(
  cell: GridReadCell | undefined,
): CanvasCellTextDecorationLine {
  const { underline, strikethrough } = getCanvasCellTextDecorations(cell);
  if (underline && strikethrough) return "underline line-through";
  if (underline) return "underline";
  if (strikethrough) return "line-through";
  return "none";
}

export function getCanvasCellFont(
  cell: GridReadCell | undefined,
  forceBold: boolean = false,
  scale: number = 1,
): string {
  const style = getCanvasCellFontStyle(cell);
  const weight = forceBold ? 700 : getCanvasCellFontWeight(cell);
  return `${style === "italic" ? "italic " : ""}${weight} ${getCanvasCellTextSize(cell) * scale}px ${
    getCanvasCellFontFamily(cell)
  }`;
}
