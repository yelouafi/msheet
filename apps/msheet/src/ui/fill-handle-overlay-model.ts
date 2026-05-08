import {
  normalizeBounds,
  type CellCoord,
  type RectBounds,
  type SelectionState,
} from "./spreadsheet-ui-session";
import {
  getBoundsLayoutRect,
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import {
  coverGridSeamStrokeRect,
  rectToStyle,
  snapThinStrokeRect,
} from "./layout/sheet-layout";

export const FILL_HANDLE_SIZE = 6;
export const SELECTION_BORDER_WIDTH = 2;
export const SPILL_OUTLINE_WIDTH = 1;
export const PREVIEW_BORDER_WIDTH = 2;

export type OutlineSide = "top" | "right" | "bottom" | "left";
export type OutlineAxis = "horizontal" | "vertical";

export const OUTLINE_SIDE_ENTRIES = [
  ["top", "horizontal"],
  ["right", "vertical"],
  ["bottom", "horizontal"],
  ["left", "vertical"],
] as const satisfies readonly (readonly [OutlineSide, OutlineAxis])[];

type FillHandleOutlineSides = Record<OutlineSide, LayoutRect | null>;

export interface FillHandleOutlineFrame {
  rect: LayoutRect;
  sides: FillHandleOutlineSides;
}

interface SpillAnchorLike {
  coord: CellCoord;
  state: {
    height: number;
    width: number;
  };
}

export function getCoveredOutlineSideStyle(
  sideRect: LayoutRect,
  frameRect: LayoutRect,
  axis: OutlineAxis,
) {
  const snapped = snapThinStrokeRect(sideRect, axis);
  const covered = coverGridSeamStrokeRect(snapped, axis);

  return rectToStyle({
    left: covered.left - frameRect.left,
    top: covered.top - frameRect.top,
    width: covered.width,
    height: covered.height,
  });
}

export function getDashedOutlineSideStyle(
  sideRect: LayoutRect,
  frameRect: LayoutRect,
  axis: OutlineAxis,
) {
  const snappedSideRect = snapThinStrokeRect(coverGridSeamStrokeRect(sideRect, axis), axis);

  return {
    ...rectToStyle({
      left: snappedSideRect.left - frameRect.left,
      top: snappedSideRect.top - frameRect.top,
      width: snappedSideRect.width,
      height: snappedSideRect.height,
    }),
    backgroundImage: axis === "horizontal"
      ? "repeating-linear-gradient(90deg, #2563eb 0 6px, transparent 6px 10px)"
      : "repeating-linear-gradient(180deg, #2563eb 0 6px, transparent 6px 10px)",
    backgroundRepeat: "repeat",
  } as const;
}

export function getOutlineFrame(
  layout: GridLayoutMetrics,
  bounds: RectBounds,
  borderWidth = SELECTION_BORDER_WIDTH,
): FillHandleOutlineFrame | null {
  const rect = getBoundsLayoutRect(layout, bounds);
  if (!rect) return null;

  return {
    rect,
    sides: {
      top: getBoundsSideLayoutRect(layout, bounds, "top", borderWidth),
      right: getBoundsSideLayoutRect(layout, bounds, "right", borderWidth),
      bottom: getBoundsSideLayoutRect(layout, bounds, "bottom", borderWidth),
      left: getBoundsSideLayoutRect(layout, bounds, "left", borderWidth),
    },
  };
}

export function getSelectionOutlineFrames(
  layout: GridLayoutMetrics,
  selection: SelectionState,
): FillHandleOutlineFrame[] {
  return selection.ranges
    .map((range) => getOutlineFrame(layout, normalizeBounds(range)))
    .filter((frame): frame is FillHandleOutlineFrame => frame !== null);
}

export function isSingleCellSelection(selection: SelectionState): boolean {
  if (selection.ranges.length !== 1) return false;
  const bounds = normalizeBounds(selection.ranges[0]);
  return (
    bounds.topLeft.row === selection.activeCell.row &&
    bounds.topLeft.col === selection.activeCell.col &&
    bounds.bottomRight.row === selection.activeCell.row &&
    bounds.bottomRight.col === selection.activeCell.col
  );
}

export function getSpillOutlineFrame(
  layout: GridLayoutMetrics,
  selection: SelectionState,
  spillAnchor: SpillAnchorLike | null,
): FillHandleOutlineFrame | null {
  if (
    !isSingleCellSelection(selection) ||
    !spillAnchor ||
    (spillAnchor.state.width <= 1 && spillAnchor.state.height <= 1)
  ) {
    return null;
  }

  return getOutlineFrame(
    layout,
    {
      topLeft: { ...spillAnchor.coord },
      bottomRight: {
        row: spillAnchor.coord.row + spillAnchor.state.height - 1,
        col: spillAnchor.coord.col + spillAnchor.state.width - 1,
      },
    },
    SPILL_OUTLINE_WIDTH,
  );
}
