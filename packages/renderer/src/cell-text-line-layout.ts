import type {CellFormat} from "@msheet/core/types";
import {normalizeCellIndent} from "@msheet/core/cell-format";
import {SHEET_CELL_INDENT_WIDTH} from "./sheet-canvas-types";

/** Unit-free placement shared by canvas and print. */
type TextAlign = "left" | "center" | "right";
export type CellTextIndentSide = "left" | "right" | null;
/** Indent follows authored left/right alignment; General text retains its left
 * indent, while General numbers and centred text have no indent. Resolve before
 * numeric paint fallback, and share this rule across paint, print and sizing. */
export function getCellTextIndentSide(textAlign: TextAlign, authoredAlign: CellFormat["align"]): CellTextIndentSide {
  return authoredAlign === "left" || authoredAlign === undefined && textAlign === "left" ? "left"
    : authoredAlign === "right" ? "right" : null;
}
export function getCellTextIndentWidth(side: CellTextIndentSide, level: number | undefined): number {
  return side !== null ? (normalizeCellIndent(level) ?? 0) * SHEET_CELL_INDENT_WIDTH : 0;
}
export interface PaintedTextSpan {left: number; right: number}
export function getCellTextLineLayout(input: {
  align: TextAlign; wrapStyle: string; left: number; width: number; paddingX: number;
  indent: number; iconSlot: number; clipLeft: number; clipRight: number;
  canOverflowLeft: boolean; isNumeric?: boolean; lineWidth: number;
}) {
  const {align, wrapStyle, left, width, paddingX, indent, iconSlot, clipLeft, clipRight, canOverflowLeft, lineWidth} = input;
  const maxTextWidth = Math.max(0, width - paddingX * 2 - indent - iconSlot);
  const paintAlign = wrapStyle === "overflow" && align === "right" && lineWidth > maxTextWidth && !canOverflowLeft && input.isNumeric ? "left" : align;
  const anchorX = paintAlign === "center" ? left + iconSlot + (width - iconSlot) / 2
    : paintAlign === "right" ? left + width - paddingX - indent
    // Numeric fallback already exceeds the indented box: do not shift it right.
    : left + paddingX + (align === "left" ? indent : 0) + iconSlot;
  const unclippedLeft = paintAlign === "center" ? anchorX - lineWidth / 2 : paintAlign === "right" ? anchorX - lineWidth : anchorX;
  return {paintAlign, anchorX, unclippedLeft, left: Math.max(clipLeft, unclippedLeft), right: Math.min(clipRight, unclippedLeft + lineWidth)};
}

/** Per-row painted spans to boundary indices; strict edges preserve untouched lines. */
export function getHiddenGridBoundaries(boundaries: readonly number[], rowSpans: ReadonlyMap<number, readonly PaintedTextSpan[]>) {
  const hidden = new Map<number, Set<number>>();
  for (const [row, spans] of rowSpans) {
    const indices = new Set<number>();
    for (const span of spans) {
      let low = 0, high = boundaries.length;
      while (low < high) {
        const middle = (low + high) >>> 1;
        if (boundaries[middle]! <= span.left) low = middle + 1;
        else high = middle;
      }
      for (let index = low; index < boundaries.length && boundaries[index]! < span.right; index++) indices.add(index);
    }
    if (indices.size > 0) hidden.set(row, indices);
  }
  return hidden;
}
