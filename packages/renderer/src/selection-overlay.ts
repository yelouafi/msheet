import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import type { CellCoord, SelectionState } from "@msheet/core/types";
import {
  getBoundsLayoutRect,
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import type {
  OverlayCanvasCommand,
  OverlayLineStyle,
} from "./overlay-canvas";
import type {
  OverlayPanePlacement,
  PlacedOverlayCanvasCommand,
} from "./overlay-commands";
import {
  coverGridSeamStrokeRect,
  snapThinStrokeRect,
  type StrokeAxis,
} from "./stroke";
import {
  getSheetOverlayRenderGeometry,
  type GridRenderTransaction,
} from "./transaction";

export const FILL_HANDLE_SIZE = 6;
export const SELECTION_BORDER_WIDTH = 2;
export const SPILL_OUTLINE_WIDTH = 1;
export const PREVIEW_BORDER_WIDTH = 2;

export type SelectionOutlineSide = "top" | "right" | "bottom" | "left";
export type SelectionOutlineAxis = Extract<StrokeAxis, "horizontal" | "vertical">;

export const SELECTION_OUTLINE_SIDE_ENTRIES = [
  ["top", "horizontal"],
  ["right", "vertical"],
  ["bottom", "horizontal"],
  ["left", "vertical"],
] as const satisfies readonly (readonly [SelectionOutlineSide, SelectionOutlineAxis])[];

export type SelectionOutlineSides = Record<SelectionOutlineSide, LayoutRect | null>;

export interface SelectionOutlineFrame {
  rect: LayoutRect;
  sides: SelectionOutlineSides;
}

export interface SelectionOverlayFrame extends SelectionOutlineFrame, OverlayPanePlacement {
  clipBounds?: LayoutRect | null;
}

export interface SelectionOverlaySpillAnchor {
  coord: CellCoord;
  state: {
    height: number;
    width: number;
  };
}

export interface SelectionOverlayModelInput {
  clipOverlays?: boolean;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  selection: SelectionState;
}

export interface SelectionOverlayCommandInput extends SelectionOverlayModelInput {
  autofillEnabled?: boolean;
  previewBounds?: RectBounds | null;
  spillAnchor?: SelectionOverlaySpillAnchor | null;
}

export interface SelectionOverlayHitModel {
  canAutofill: boolean;
  fillHandleRect: LayoutRect | null;
  frames: SelectionOverlayFrame[];
  primaryFrame: SelectionOverlayFrame | null;
}

export function createSelectionOverlayCommands({
  layout,
  previewBounds = null,
  autofillEnabled = true,
  renderTransaction,
  clipOverlays = shouldClipSelectionOverlay(renderTransaction),
  selection,
  spillAnchor = null,
}: SelectionOverlayCommandInput): PlacedOverlayCanvasCommand[] {
  const hitModel = createSelectionOverlayHitModel({
    clipOverlays,
    layout,
    renderTransaction,
    selection,
  });
  const previewFrame = autofillEnabled && hitModel.canAutofill && previewBounds
    ? adjustNullableSelectionFrame(
        getSelectionOutlineFrame(layout, previewBounds, PREVIEW_BORDER_WIDTH),
        renderTransaction,
      )
    : null;
  const spillFrame = adjustNullableSelectionFrame(
    getSpillSelectionOutlineFrame(layout, selection, spillAnchor),
    renderTransaction,
  );
  const commands: PlacedOverlayCanvasCommand[] = [];

  if (previewFrame) {
    commands.push({
      ...previewFrame,
      command: {
        color: "rgba(26, 115, 232, 0.06)",
        kind: "fillRect",
        rect: previewFrame.rect,
      },
    });
    commands.push(...getSelectionOutlineSideCommands(previewFrame, "#2563eb", "dashed"));
  }

  commands.push(...hitModel.frames.flatMap((frame) =>
    getSelectionOutlineSideCommands(frame, "#2563eb", "solid", frame.clipBounds)
  ));

  if (spillFrame) {
    commands.push(...getSelectionOutlineSideCommands(spillFrame, "#10b981", "solid"));
  }

  if (autofillEnabled && hitModel.canAutofill && hitModel.fillHandleRect && hitModel.primaryFrame) {
    commands.push({
      ...hitModel.primaryFrame,
      command: {
        color: "#ffffff",
        kind: "fillRect",
        rect: expandLayoutRect(hitModel.fillHandleRect, 1),
      },
    });
    commands.push({
      ...hitModel.primaryFrame,
      command: {
        color: "#1a73e8",
        kind: "fillRect",
        rect: hitModel.fillHandleRect,
      },
    });
  }

  return commands;
}

export function createSelectionOverlayHitModel({
  layout,
  renderTransaction,
  clipOverlays = shouldClipSelectionOverlay(renderTransaction),
  selection,
}: SelectionOverlayModelInput): SelectionOverlayHitModel {
  const frames = getSelectionOutlineFrames(layout, selection).flatMap((frame) => {
    const adjustedFrame = adjustSelectionFrame(frame, renderTransaction);
    if (!adjustedFrame) return [];
    return [{
      ...adjustedFrame,
      clipBounds: clipOverlays ? adjustedFrame.clipBounds : null,
    }];
  });
  const canAutofill = selection.ranges.length === 1;
  const primaryFrame = frames[frames.length - 1] ?? null;
  const fillHandleRect = primaryFrame ? getFillHandleRect(primaryFrame.rect) : null;
  const visibleFillHandleRect =
    fillHandleRect && isLayoutRectVisibleWithinClipBounds(fillHandleRect, primaryFrame?.clipBounds)
      ? fillHandleRect
      : null;

  return {
    canAutofill,
    fillHandleRect: visibleFillHandleRect,
    frames,
    primaryFrame,
  };
}

export function shouldClipSelectionOverlay(
  renderTransaction: GridRenderTransaction,
): boolean {
  if (renderTransaction.splitPane?.enabled) return false;
  return renderTransaction.viewport.scrollLeft > 0
    || renderTransaction.viewport.scrollTop > 0
    || renderTransaction.freeze.width > 0
    || renderTransaction.freeze.height > 0;
}

export function getSelectionOutlineFrame(
  layout: GridLayoutMetrics,
  bounds: RectBounds,
  borderWidth = SELECTION_BORDER_WIDTH,
): SelectionOutlineFrame | null {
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
): SelectionOutlineFrame[] {
  return selection.ranges
    .map((range) => getSelectionOutlineFrame(layout, normalizeBounds(range)))
    .filter((frame): frame is SelectionOutlineFrame => frame !== null);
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

export function getSpillSelectionOutlineFrame(
  layout: GridLayoutMetrics,
  selection: SelectionState,
  spillAnchor: SelectionOverlaySpillAnchor | null,
): SelectionOutlineFrame | null {
  if (
    !isSingleCellSelection(selection) ||
    !spillAnchor ||
    (spillAnchor.state.width <= 1 && spillAnchor.state.height <= 1)
  ) {
    return null;
  }

  return getSelectionOutlineFrame(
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

function getSelectionOutlineSideCommands(
  frame: SelectionOverlayFrame,
  color: string,
  lineStyle: Extract<OverlayLineStyle, "dashed" | "solid">,
  clipBounds?: LayoutRect | null,
): PlacedOverlayCanvasCommand[] {
  return SELECTION_OUTLINE_SIDE_ENTRIES.flatMap(([side, axis]) => {
    const sideRect = frame.sides[side];
    if (!sideRect) return [];
    const rect = getVisibleOutlineSideRect(sideRect, axis, clipBounds);
    if (!rect) return [];

    return {
      stickyLeftOffset: frame.stickyLeftOffset,
      stickyTopOffset: frame.stickyTopOffset,
      stickyX: frame.stickyX,
      stickyY: frame.stickyY,
      command: {
        axis,
        color,
        kind: "line",
        lineStyle,
        rect,
        width: axis === "horizontal" ? rect.height : rect.width,
      } satisfies OverlayCanvasCommand,
    };
  });
}

function getVisibleOutlineSideRect(
  sideRect: LayoutRect,
  axis: SelectionOutlineAxis,
  clipBounds: LayoutRect | null | undefined,
): LayoutRect | null {
  const snapped = snapThinStrokeRect(sideRect, axis);
  const covered = coverGridSeamStrokeRect(snapped, axis);
  return clipBounds ? clipLayoutRect(covered, clipBounds) : covered;
}

function adjustNullableSelectionFrame(
  frame: SelectionOutlineFrame | null,
  renderTransaction: GridRenderTransaction,
): SelectionOverlayFrame | null {
  return frame ? adjustSelectionFrame(frame, renderTransaction) : null;
}

function adjustSelectionFrame(
  frame: SelectionOutlineFrame,
  renderTransaction: GridRenderTransaction,
): SelectionOverlayFrame | null {
  const geometry = getSheetOverlayRenderGeometry(renderTransaction, frame.rect);
  if (!geometry) return null;

  return {
    clipBounds: geometry.clipBounds,
    rect: geometry.rect,
    sides: {
      top: adjustNullableRect(frame.sides.top, renderTransaction, frame.rect),
      right: adjustNullableRect(frame.sides.right, renderTransaction, frame.rect),
      bottom: adjustNullableRect(frame.sides.bottom, renderTransaction, frame.rect),
      left: adjustNullableRect(frame.sides.left, renderTransaction, frame.rect),
    },
    stickyLeftOffset: geometry.stickyLeftOffset,
    stickyTopOffset: geometry.stickyTopOffset,
    stickyX: geometry.stickyX,
    stickyY: geometry.stickyY,
  };
}

function adjustNullableRect(
  rect: LayoutRect | null,
  renderTransaction: GridRenderTransaction,
  anchorRect: LayoutRect,
): LayoutRect | null {
  if (!rect) return null;
  return getSheetOverlayRenderGeometry(renderTransaction, rect, { anchorRect })?.rect ?? null;
}

function getFillHandleRect(frameRect: LayoutRect): LayoutRect {
  return {
    left: frameRect.left + frameRect.width - FILL_HANDLE_SIZE / 2,
    top: frameRect.top + frameRect.height - FILL_HANDLE_SIZE / 2,
    width: FILL_HANDLE_SIZE,
    height: FILL_HANDLE_SIZE,
  };
}

function isLayoutRectVisibleWithinClipBounds(
  rect: LayoutRect,
  clipBounds: LayoutRect | null | undefined,
): boolean {
  if (!clipBounds) return true;
  return (
    rect.left + rect.width > clipBounds.left &&
    rect.left < clipBounds.left + clipBounds.width &&
    rect.top + rect.height > clipBounds.top &&
    rect.top < clipBounds.top + clipBounds.height
  );
}

function clipLayoutRect(
  rect: LayoutRect,
  clipBounds: LayoutRect,
): LayoutRect | null {
  const left = Math.max(rect.left, clipBounds.left);
  const top = Math.max(rect.top, clipBounds.top);
  const right = Math.min(rect.left + rect.width, clipBounds.left + clipBounds.width);
  const bottom = Math.min(rect.top + rect.height, clipBounds.top + clipBounds.height);

  if (right <= left || bottom <= top) return null;

  return {
    left,
    top,
    width: right - left,
    height: bottom - top,
  };
}

function expandLayoutRect(rect: LayoutRect, amount: number): LayoutRect {
  return {
    left: rect.left - amount,
    top: rect.top - amount,
    width: rect.width + amount * 2,
    height: rect.height + amount * 2,
  };
}
