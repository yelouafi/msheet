import type { SelectionRange, SelectionState } from "@msheet/core/types";
import type { BorderSide } from "@msheet/core/borders";
import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import {
  expandLayoutRect,
  getBoundsLayoutRect,
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "./grid-layout";

export const SELECTION_EDGE_TOP = 1;
export const SELECTION_EDGE_BOTTOM = 2;
export const SELECTION_EDGE_LEFT = 4;
export const SELECTION_EDGE_RIGHT = 8;
export const SELECTION_IN_RANGE = 16;

export function getRangeBounds(range: SelectionRange | RectBounds): RectBounds {
  return normalizeBounds(range);
}

export function getSelectionPrimaryRange(selection: SelectionState): SelectionRange | null {
  return selection.ranges[selection.ranges.length - 1] ?? null;
}

export function getSelectionPrimaryRangeBounds(selection: SelectionState): RectBounds | null {
  const range = getSelectionPrimaryRange(selection);
  return range ? getRangeBounds(range) : null;
}

export function getRangeLayoutRect(
  layout: GridLayoutMetrics,
  range: SelectionRange | RectBounds,
): LayoutRect | null {
  return getBoundsLayoutRect(layout, getRangeBounds(range));
}

export function getRangeFrameLayoutRect(
  layout: GridLayoutMetrics,
  range: SelectionRange | RectBounds,
  strokeWidth: number,
): LayoutRect | null {
  const rect = getRangeLayoutRect(layout, range);
  return rect ? expandLayoutRect(rect, strokeWidth / 2) : null;
}

export function getRangeSideLayoutRect(
  layout: GridLayoutMetrics,
  range: SelectionRange | RectBounds,
  side: BorderSide,
  strokeWidth: number,
): LayoutRect | null {
  return getBoundsSideLayoutRect(layout, getRangeBounds(range), side, strokeWidth);
}

export function getSelectionRangeLayoutRects(
  layout: GridLayoutMetrics,
  selection: SelectionState,
): LayoutRect[] {
  return selection.ranges
    .map((range) => getRangeLayoutRect(layout, range))
    .filter((rect): rect is LayoutRect => rect !== null);
}

export function getSelectionFrameLayoutRects(
  layout: GridLayoutMetrics,
  selection: SelectionState,
  strokeWidth: number,
): LayoutRect[] {
  return selection.ranges
    .map((range) => getRangeFrameLayoutRect(layout, range, strokeWidth))
    .filter((rect): rect is LayoutRect => rect !== null);
}

export function isBoundsInRange(
  bounds: RectBounds,
  range: SelectionRange | RectBounds,
): boolean {
  const target = getRangeBounds(bounds);
  const container = getRangeBounds(range);

  return (
    target.topLeft.row >= container.topLeft.row &&
    target.bottomRight.row <= container.bottomRight.row &&
    target.topLeft.col >= container.topLeft.col &&
    target.bottomRight.col <= container.bottomRight.col
  );
}

export function isBoundsInSelection(
  bounds: RectBounds,
  selection: SelectionState,
): boolean {
  return selection.ranges.some((range) => isBoundsInRange(bounds, range));
}

export function getRangeEdgeMask(
  bounds: RectBounds,
  range: SelectionRange | RectBounds,
): number {
  const target = getRangeBounds(bounds);
  const container = getRangeBounds(range);

  if (!isBoundsInRange(target, container)) return 0;

  let edge = SELECTION_IN_RANGE;
  if (target.topLeft.row === container.topLeft.row) edge |= SELECTION_EDGE_TOP;
  if (target.bottomRight.row === container.bottomRight.row) edge |= SELECTION_EDGE_BOTTOM;
  if (target.topLeft.col === container.topLeft.col) edge |= SELECTION_EDGE_LEFT;
  if (target.bottomRight.col === container.bottomRight.col) edge |= SELECTION_EDGE_RIGHT;
  return edge;
}

export function getSelectionEdgeMask(
  bounds: RectBounds,
  selection: SelectionState,
): number {
  const range = getSelectionPrimaryRange(selection);
  return range ? getRangeEdgeMask(bounds, range) : 0;
}
