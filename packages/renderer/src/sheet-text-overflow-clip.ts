import type {RectBounds} from "@msheet/core/bounds";
import {blocksTextOverflow} from "./text-overflow";

export interface SheetTextClipRect {left: number; width: number}
export interface SheetTextOverflowCell {
  hasCheckbox?: boolean;
  isRunFollower?: boolean;
  hidden?: boolean;
  dataBar?: unknown;
  iconSet?: unknown;
  hasContent: boolean;
  isMerged: boolean;
}
export interface SheetTextOverflowClipRectInput {
  bounds: RectBounds;
  columnBoundaries: readonly number[];
  rect: SheetTextClipRect;
  resolveCell(row: number, col: number): SheetTextOverflowCell;
  textAlign: "left" | "center" | "right";
  wrapStyle: string;
  scanColumns?: {start: number; end: number};
}

/** Unit-free overflow scanning; canvas and print supply their own sheet units. */
export function getSheetTextOverflowClipRect({
  bounds,
  columnBoundaries,
  rect,
  resolveCell,
  textAlign,
  wrapStyle,
  scanColumns,
}: SheetTextOverflowClipRectInput): SheetTextClipRect {
  if (wrapStyle !== "overflow") {
    return {
      left: rect.left,
      width: rect.width,
    };
  }

  const totalCols = Math.max(0, columnBoundaries.length - 1);
  // Cover everything paintable in the pane and at least one positive-width
  // neighbor: left expansion also controls right-aligned overflow painting.
  let colEnd = Math.min(totalCols - 1, Math.max(scanColumns?.end ?? totalCols - 1, bounds.bottomRight.col + 1));
  let colStart = Math.max(0, Math.min(scanColumns?.start ?? 0, bounds.topLeft.col - 1));
  let clipLeft = rect.left;
  let clipRight = rect.left + rect.width;

  const isBlocked = (col: number): boolean => {
    if (col < 0 || col >= totalCols) return true;

    const neighbor = resolveCell(bounds.topLeft.row, col);
    return blocksTextOverflow({
      ...neighbor,
      hasDataBar: Boolean(neighbor.dataBar),
      hasIconSet: Boolean(neighbor.iconSet),
    });
  };

  if (textAlign !== "right") {
    // Equal boundaries mean the bound still only spans zero-width neighbors.
    while (colEnd < totalCols - 1
      && columnBoundaries[colEnd + 1] === columnBoundaries[bounds.bottomRight.col + 1]) colEnd++;
    for (let col = bounds.bottomRight.col + 1; col <= colEnd; col++) {
      if (isBlocked(col)) break;
      clipRight = columnBoundaries[col + 1] ?? clipRight;
    }
  }

  if (textAlign !== "left") {
    while (colStart > 0
      && columnBoundaries[colStart] === columnBoundaries[bounds.topLeft.col]) colStart--;
    for (let col = bounds.topLeft.col - 1; col >= colStart; col--) {
      if (isBlocked(col)) break;
      clipLeft = columnBoundaries[col] ?? clipLeft;
    }
  }

  return {
    left: clipLeft,
    width: Math.max(rect.width, clipRight - clipLeft),
  };
}

