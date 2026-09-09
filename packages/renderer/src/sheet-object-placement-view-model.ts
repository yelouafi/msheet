import type { SheetObject } from "@msheet/core/types";
import type { SpreadsheetSheetObjectCommand } from "@msheet/session";
import {
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import { createGridSheetObjectAnchorFromSheetRect } from "./sheet-object-overlay-view-model";

const PLACEMENT_GAP = 16;

const PLACEMENT_SIZE = {
  pivotChart: { height: 340, width: 520 },
  slicer: { height: 280, width: 220 },
  timeline: { height: 190, width: 420 },
} as const;

type PivotObjectCreateCommand = Extract<
  SpreadsheetSheetObjectCommand,
  { kind: "createPivotChart" | "createPivotSlicer" | "createPivotTimeline" }
>;

/** Adds renderer-owned dimensions and a collision-free anchor to insert commands. */
export function withGridSuggestedSheetObjectPlacement(
  command: SpreadsheetSheetObjectCommand,
  layout: GridLayoutMetrics,
  objects: readonly SheetObject[],
): SpreadsheetSheetObjectCommand {
  if (!isPivotObjectCreateCommand(command)) return command;
  if (command.anchor?.width !== undefined && command.anchor.height !== undefined) {
    return command;
  }

  const preferredCell = command.preferredCell ?? command.anchor?.cell;
  if (!preferredCell) return command;
  const cell = {
    row: clampCellIndex(preferredCell.row, layout.rowBoundaries.length - 1),
    col: clampCellIndex(preferredCell.col, layout.columnBoundaries.length - 1),
  };
  const cellRect = getCellLayoutRect(layout, cell);
  if (!cellRect) return command;
  const size = command.kind === "createPivotChart"
    ? PLACEMENT_SIZE.pivotChart
    : command.kind === "createPivotTimeline"
      ? PLACEMENT_SIZE.timeline
      : PLACEMENT_SIZE.slicer;
  const occupied = objects.flatMap((object): LayoutRect[] => {
    const anchorCellRect = getCellLayoutRect(layout, object.anchor.cell);
    return anchorCellRect
      ? [{
          height: object.anchor.height,
          left: anchorCellRect.left + object.anchor.offsetX,
          top: anchorCellRect.top + object.anchor.offsetY,
          width: object.anchor.width,
        }]
      : [];
  });
  const proposed: LayoutRect = {
    height: command.anchor?.height ?? size.height,
    left: cellRect.left + (command.anchor?.offsetX ?? PLACEMENT_GAP),
    top: cellRect.top + (command.anchor?.offsetY ?? 0),
    width: command.anchor?.width ?? size.width,
  };
  const sheetRect = placeWithinLayout(proposed, occupied, layout);
  return {
    ...command,
    anchor: createGridSheetObjectAnchorFromSheetRect(layout, sheetRect),
  };
}

function isPivotObjectCreateCommand(
  command: SpreadsheetSheetObjectCommand,
): command is PivotObjectCreateCommand {
  return command.kind === "createPivotChart"
    || command.kind === "createPivotSlicer"
    || command.kind === "createPivotTimeline";
}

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

function clampCellIndex(index: number, boundaryCount: number): number {
  return Math.min(
    Math.max(0, boundaryCount - 1),
    Math.max(0, Math.trunc(index)),
  );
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
