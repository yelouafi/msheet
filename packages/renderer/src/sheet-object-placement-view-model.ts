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
  const sheetRect = cascadeBelowCollisions(proposed, occupied);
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
