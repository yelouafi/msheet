import {
  DEFAULT_CELL_FONT_SIZE,
  normalizeCellIndent,
  normalizeCellFontSize,
} from "@msheet/core/cell-format";
import type { CellFormat, CellWrapStyle } from "@msheet/core/types";
import type { Immutable } from "@msheet/core/owned-data";

export interface CanvasCellPaintData {
  readonly input: string;
  readonly value: unknown;
  readonly format?: Immutable<CellFormat>;
  readonly hyperlink?: unknown;
  readonly note?: unknown;
  readonly formulaHyperlinkTarget?: string;
}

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

export function getCanvasCellWrapStyle(cell: CanvasCellPaintData | undefined): CellWrapStyle {
  return cell?.format?.wrapStyle ?? "overflow";
}

export function getCanvasCellIndentLevel(cell: CanvasCellPaintData | undefined): number {
  return normalizeCellIndent(cell?.format?.indent) ?? 0;
}

export function getCanvasCellVerticalAlign(
  cell: CanvasCellPaintData | undefined,
): "top" | "middle" | "bottom" {
  return cell?.format?.verticalAlign ?? "middle";
}

export function getCanvasCellFontFamily(cell: CanvasCellPaintData | undefined): string {
  return cell?.format?.fontFamily ?? CANVAS_CELL_FONT_FAMILY;
}

export function getCanvasCellTextSize(cell: CanvasCellPaintData | undefined): number {
  return normalizeCellFontSize(cell?.format?.fontSize) ?? CANVAS_CELL_TEXT_SIZE;
}

export function getCanvasCellLineHeightForSize(fontSize: number): number {
  return Math.max(
    fontSize,
    Math.round((fontSize * CANVAS_CELL_LINE_HEIGHT) / CANVAS_CELL_TEXT_SIZE),
  );
}

export function getCanvasCellLineHeight(cell: CanvasCellPaintData | undefined): number {
  return getCanvasCellLineHeightForSize(getCanvasCellTextSize(cell));
}

export function getCanvasCellFontStyle(cell: CanvasCellPaintData | undefined): "normal" | "italic" {
  return cell?.format?.italic ? "italic" : "normal";
}

export function getCanvasCellFontWeight(cell: CanvasCellPaintData | undefined): 400 | 700 {
  return cell?.format?.bold ? 700 : 400;
}

export function getCanvasCellTextDecorations(
  cell: CanvasCellPaintData | undefined,
): CanvasCellTextDecorations {
  return {
    underline: cell?.format?.underline ?? (!!cell?.hyperlink || cell?.formulaHyperlinkTarget!==undefined),
    strikethrough: !!cell?.format?.strikethrough,
  };
}

export function getCanvasCellTextDecorationLine(
  cell: CanvasCellPaintData | undefined,
): CanvasCellTextDecorationLine {
  const { underline, strikethrough } = getCanvasCellTextDecorations(cell);
  if (underline && strikethrough) return "underline line-through";
  if (underline) return "underline";
  if (strikethrough) return "line-through";
  return "none";
}

export function getCanvasCellFont(
  cell: CanvasCellPaintData | undefined,
  forceBold: boolean = false,
  scale: number = 1,
): string {
  const style = getCanvasCellFontStyle(cell);
  const weight = forceBold ? 700 : getCanvasCellFontWeight(cell);
  return `${style === "italic" ? "italic " : ""}${weight} ${getCanvasCellTextSize(cell) * scale}px ${
    getCanvasCellFontFamily(cell)
  }`;
}
