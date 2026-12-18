import type {ResolvedCellTextRun} from "@msheet/session";
import {CANVAS_CELL_FONT_FAMILY} from "./cell-text-font";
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
export {CANVAS_CELL_FONT_FAMILY} from "./cell-text-font";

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
  fontSize: number = getCanvasCellTextSize(cell) * scale,
): string {
  const style = getCanvasCellFontStyle(cell);
  const weight = forceBold ? 700 : getCanvasCellFontWeight(cell);
  return `${style === "italic" ? "italic " : ""}${weight} ${fontSize}px ${
    getCanvasCellFontFamily(cell)
  }`;
}

// Nominal sizes contribute line height even when the glyph is reduced.
const SCRIPT_SIZE_RATIO = 2 / 3;
const SUPERSCRIPT_RAISE_RATIO = 1 / 3;
const SUBSCRIPT_RAISE_RATIO = -1 / 6;

/** The only run/base merge. Presence, including false, beats every cell source. */
export function resolveCanvasCellTextRun(cell: CanvasCellPaintData | undefined, run: ResolvedCellTextRun,
  textColor: string, forceBold: boolean, scale: number) {
  const override = run.font ?? {};
  const merged = {...cell, input: cell?.input ?? "", value: cell?.value,
    format: {...cell?.format, ...override}};
  const nominalSize = getCanvasCellTextSize(merged);
  const fontSize = nominalSize * (override.vertAlign ? SCRIPT_SIZE_RATIO : 1) * scale;
  const baselineShift = nominalSize * (override.vertAlign === "superscript" ? SUPERSCRIPT_RAISE_RATIO
    : override.vertAlign === "subscript" ? SUBSCRIPT_RAISE_RATIO : 0) * scale;
  const fontFamily = getCanvasCellFontFamily(merged), fontStyle = getCanvasCellFontStyle(merged);
  const fontWeight = forceBold && override.bold === undefined ? 700 : getCanvasCellFontWeight(merged);
  return {text: run.text, fontFamily, fontStyle, fontWeight, nominalSize: nominalSize * scale,
    font: `${fontStyle === "italic" ? "italic " : ""}${fontWeight} ${fontSize}px ${fontFamily}`,
    fontSize, lineHeight: getCanvasCellLineHeightForSize(nominalSize) * scale,
    textColor: override.textColor ?? textColor, baselineShift, ...getCanvasCellTextDecorations(merged)};
}

/** Plain input controls use the cell font, independent of rich display runs. */
export function getCanvasCellInputFontStyle(cell: CanvasCellPaintData | undefined, scale = 1) {
  return {fontFamily: getCanvasCellFontFamily(cell), fontSize: `${getCanvasCellTextSize(cell) * scale}px`,
    fontStyle: getCanvasCellFontStyle(cell), fontWeight: `${getCanvasCellFontWeight(cell)}`};
}

/** Shared segment projection; attribute precedence stays in the run resolver. */
export function resolveCanvasCellTextSegments(cell: CanvasCellPaintData | undefined, runs: readonly ResolvedCellTextRun[],
  textColor: string, forceBold: boolean, scale: number) {
  return runs.map(run => resolveCanvasCellTextRun(cell, run, textColor, forceBold, scale));
}
