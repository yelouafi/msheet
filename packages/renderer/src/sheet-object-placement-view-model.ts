import type { SheetObject } from "@msheet/core/types";
import {
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import { createGridSheetObjectAnchorFromSheetRect } from "./sheet-object-anchor";

const PLACEMENT_GAP = 16;

function cascadeBelowCollisions(
  proposed: LayoutRect,
  occupied: readonly LayoutRect[],
): LayoutRect {
  const result = { ...proposed };
  for (let attempt = 0; attempt <= occupied.length; attempt += 1) {
    const collisions = occupied.filter((rect) => rectanglesIntersect(result, rect));
    if (collisions.length === 0) return result;
    result.top = Math.max(...collisions.map((rect) => rect.top + rect.height))
      + PLACEMENT_GAP;
  }
  return result;
}

function placeWithinLayout(
  proposed: LayoutRect,
  occupied: readonly LayoutRect[],
  layout: Pick<GridLayoutMetrics, "height" | "width">,
): LayoutRect {
  const bounded = fitRectWithinLayout(proposed, layout);
  const cascaded = cascadeBelowCollisions(bounded, occupied);
  if (isRectWithinLayout(cascaded, layout)) return cascaded;

  const maxLeft = Math.max(0, layout.width - bounded.width);
  const maxTop = Math.max(0, layout.height - bounded.height);
  const leftCandidates = uniqueBoundedOffsets([
    bounded.left,
    0,
    maxLeft,
    ...occupied.flatMap((rect) => [
      rect.left + rect.width + PLACEMENT_GAP,
      rect.left - bounded.width - PLACEMENT_GAP,
    ]),
  ], maxLeft);
  const topCandidates = uniqueBoundedOffsets([
    bounded.top,
    0,
    maxTop,
    ...occupied.flatMap((rect) => [
      rect.top + rect.height + PLACEMENT_GAP,
      rect.top - bounded.height - PLACEMENT_GAP,
    ]),
  ], maxTop);
  const candidates = leftCandidates.flatMap((left) => (
    topCandidates.map((top): LayoutRect => ({
      ...bounded,
      left,
      top,
    }))
  ));
  const available = candidates
    .filter((candidate) => occupied.every((rect) => (
      !rectanglesIntersect(candidate, rect)
    )))
    .sort((left, right) => (
      placementDistance(left, bounded) - placementDistance(right, bounded)
      || left.top - right.top
      || left.left - right.left
    ));
  return available[0] ?? fitRectWithinLayout(cascaded, layout);
}

function fitRectWithinLayout(
  rect: LayoutRect,
  layout: Pick<GridLayoutMetrics, "height" | "width">,
): LayoutRect {
  const width = Math.min(Math.max(0, rect.width), layout.width);
  const height = Math.min(Math.max(0, rect.height), layout.height);
  return {
    height,
    left: clampOffset(rect.left, Math.max(0, layout.width - width)),
    top: clampOffset(rect.top, Math.max(0, layout.height - height)),
    width,
  };
}

function isRectWithinLayout(
  rect: LayoutRect,
  layout: Pick<GridLayoutMetrics, "height" | "width">,
): boolean {
  return rect.left >= 0
    && rect.top >= 0
    && rect.left + rect.width <= layout.width
    && rect.top + rect.height <= layout.height;
}

function uniqueBoundedOffsets(
  offsets: readonly number[],
  max: number,
): number[] {
  return [...new Set(offsets.map((offset) => clampOffset(offset, max)))];
}

function clampOffset(offset: number, max: number): number {
  if (!Number.isFinite(offset)) return 0;
  return Math.max(0, Math.min(max, offset));
}

function placementDistance(left: LayoutRect, right: LayoutRect): number {
  return Math.abs(left.left - right.left) + Math.abs(left.top - right.top);
}

function rectanglesIntersect(left: LayoutRect, right: LayoutRect): boolean {
  return left.left < right.left + right.width
    && left.left + left.width > right.left
    && left.top < right.top + right.height
    && left.top + left.height > right.top;
}

/** Placement for replacement commands consumes only durable object anchors. */
export function createGridSuggestedObjectAnchor(layout: GridLayoutMetrics, objects: readonly {readonly anchor: SheetObject["anchor"]}[],
  preferredCell: {readonly row: number; readonly col: number}, size: {readonly width: number; readonly height: number}) {
  const cell = getCellLayoutRect(layout, preferredCell);
  if (!cell) return null;
  const occupied = objects.flatMap(object => {
    const anchor = getCellLayoutRect(layout, object.anchor.cell);
    return anchor ? [{left: anchor.left + object.anchor.offsetX, top: anchor.top + object.anchor.offsetY,
      width: object.anchor.width, height: object.anchor.height}] : [];
  });
  return createGridSheetObjectAnchorFromSheetRect(layout, placeWithinLayout({left: cell.left + PLACEMENT_GAP, top: cell.top + 12, ...size}, occupied, layout));
}
