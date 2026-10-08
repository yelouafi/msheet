import type { RectBounds } from "@msheet/core/bounds";
import type { CellCoord } from "@msheet/core/types";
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
import {
  coverGridSeamStrokeRect,
  snapThinStrokeRect,
  type StrokeAxis,
} from "./stroke";
import {
  getSheetOverlayRenderGeometry,
  type GridRenderTransaction,
  type SheetOverlayRenderGeometry,
} from "./transaction";

export interface OverlayPanePlacement {
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX?: boolean;
  stickyY?: boolean;
}

export interface OverlayPaneLocalPositionInput {
  left: number;
  placement: OverlayPanePlacement;
  top: number;
}

export interface OverlayPaneStickyAxes {
  stickyX: boolean;
  stickyY: boolean;
}

export interface PlacedOverlayCanvasCommand extends OverlayPanePlacement {
  command: OverlayCanvasCommand;
}

export interface ClipboardOverlaySource {
  bounds: RectBounds;
  ranges?: readonly RectBounds[];
  showLabel?: boolean;
  sourceSheetId: string;
}

export interface ClipboardOverlayCommandInput {
  activeSheetId: string;
  clipboard: ClipboardOverlaySource | null;
  clipboardMode: "copy" | "cut" | null;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  showClipboardOverlay: boolean;
}

export interface ReferenceHighlight {
  cells: CellCoord[];
  color: string;
  lineStyle?: Extract<OverlayLineStyle, "dashed" | "solid">;
  sheet?: string;
  suppressSelectionOverlay?: boolean;
}

export interface ReferenceHighlightCommandInput {
  activeSheetName: string | undefined;
  editingSheetName: string | undefined;
  formulaRefs: readonly ReferenceHighlight[];
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
}

export interface BoundsFrameCommandInput {
  bounds: RectBounds | null;
  color: string;
  layout: GridLayoutMetrics;
  lineStyle: Extract<OverlayLineStyle, "dashed" | "solid">;
  renderTransaction: GridRenderTransaction;
  width: number;
}

export interface BoundsCornerHandleModelInput {
  bounds: RectBounds | null;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  size: number;
}

export interface BoundsCornerHandleModel extends OverlayPanePlacement {
  rect: LayoutRect;
}

export interface BoundsCornerHandleCommandInput extends BoundsCornerHandleModelInput {
  borderColor: string;
  borderWidth?: number;
  fillColor: string;
}

export interface SheetOverlayButtonModelInput {
  anchorRect: LayoutRect | null;
  buttonAlignment?: "start" | "end";
  buttonHeight: number;
  buttonInset?: number;
  buttonMinTopInset?: number;
  buttonOutsideOffset?: number;
  buttonRightInset?: number;
  buttonStartInset?: number;
  buttonWidth: number;
  renderTransaction: GridRenderTransaction;
}

export interface SheetOverlayButtonModel extends OverlayPanePlacement {
  buttonRect: LayoutRect;
}

export function getOverlayPaneStickyAxes(
  placement: OverlayPanePlacement,
): OverlayPaneStickyAxes {
  return {
    stickyX: placement.stickyX === true,
    stickyY: placement.stickyY === true,
  };
}

export function getOverlayPaneLocalPosition({
  left,
  placement,
  top,
}: OverlayPaneLocalPositionInput): { left: number; top: number } {
  const { stickyX, stickyY } = getOverlayPaneStickyAxes(placement);

  return {
    left: stickyX ? left - (placement.stickyLeftOffset ?? 0) : left,
    top: stickyY ? top - (placement.stickyTopOffset ?? 0) : top,
  };
}

export function getOverlayPaneLocalRect(
  rect: LayoutRect,
  placement: OverlayPanePlacement,
): LayoutRect {
  return {
    ...rect,
    ...getOverlayPaneLocalPosition({
      left: rect.left,
      placement,
      top: rect.top,
    }),
  };
}

const CLIPBOARD_BORDER_WIDTH = 2;
const FREEZE_PANE_DIVIDER_COLOR = "rgba(148, 163, 184, 0.7)";
const REF_HIGHLIGHT_WIDTH = 2;

export function createClipboardOverlayCommands({
  activeSheetId,
  clipboard,
  clipboardMode,
  layout,
  renderTransaction,
  showClipboardOverlay,
}: ClipboardOverlayCommandInput): PlacedOverlayCanvasCommand[] {
  if (!clipboard || !clipboardMode || !showClipboardOverlay) return [];
  if (clipboard.sourceSheetId !== activeSheetId) return [];
  if (clipboard.ranges) return clipboard.ranges.flatMap(bounds => createClipboardOverlayCommands({
    activeSheetId, clipboard: {bounds, sourceSheetId: clipboard.sourceSheetId,
      showLabel: clipboard.ranges!.length === 1 && clipboard.showLabel !== false}, clipboardMode,
    layout, renderTransaction, showClipboardOverlay,
  }));

  const rect = getBoundsLayoutRect(layout, clipboard.bounds);
  if (!rect || rect.width <= 0 || rect.height <= 0) return [];

  // A range crossing a freeze boundary belongs to several canvas panes. Each
  // pane clips the same outer edges; clipping must not introduce internal edges.
  if (renderTransaction.freeze.width > 0 || renderTransaction.freeze.height > 0) {
    const color = clipboardMode === "cut" ? "#d97706" : "#111827";
    const fill = clipboardMode === "cut" ? "rgba(245, 158, 11, 0.12)" : "rgba(26, 115, 232, 0.04)";
    return renderTransaction.cellPanes.flatMap(pane => {
      const dx = pane.frozenColumns ? renderTransaction.viewport.scrollLeft : 0;
      const dy = pane.frozenRows ? renderTransaction.viewport.scrollTop : 0;
      const placement = {stickyX: pane.frozenColumns, stickyY: pane.frozenRows,
        stickyLeftOffset: pane.frozenColumns ? dx : undefined, stickyTopOffset: pane.frozenRows ? dy : undefined};
      const commands: PlacedOverlayCanvasCommand[] = [{...placement,
        command: {kind: "fillRect", color: fill, rect: {...rect, left: rect.left + dx, top: rect.top + dy}}}];
      for (const [side, axis] of boundsSideEntries) {
        const edge = getBoundsSideLayoutRect(layout, clipboard.bounds, side, CLIPBOARD_BORDER_WIDTH);
        if (!edge) continue;
        commands.push({...placement, command: {kind: "line", axis, color, lineStyle: "dashed", width: CLIPBOARD_BORDER_WIDTH,
          rect: coverGridSeamStrokeRect(snapThinStrokeRect({...edge, left: edge.left + dx, top: edge.top + dy}, axis), axis)}});
      }
      return commands;
    });
  }

  const geometry = getSheetOverlayRenderGeometry(renderTransaction, rect);
  if (!geometry) return [];

  const primary = clipboardMode === "cut" ? "#d97706" : "#111827";
  const fill = clipboardMode === "cut" ? "rgba(245, 158, 11, 0.12)" : "rgba(26, 115, 232, 0.04)";
  const label = clipboardMode === "cut" ? "CUT" : "COPY";
  const labelRect = clipboard.showLabel === false ? null : getClippedOverlayLabelRect(geometry.rect, geometry.clipBounds, label.length);
  const placement = getPanePlacement(geometry);
  const commands: PlacedOverlayCanvasCommand[] = [
    {
      ...placement,
      command: {
        color: fill,
        kind: "fillRect",
        rect: geometry.rect,
      },
    },
  ];

  commands.push(
    ...createBoundsFrameCommands({
      bounds: clipboard.bounds,
      color: primary,
      layout,
      lineStyle: "dashed",
      renderTransaction,
      width: CLIPBOARD_BORDER_WIDTH,
    }),
  );

  if (labelRect) {
    commands.push({
      ...placement,
      command: {
        color: primary,
        kind: "fillRect",
        rect: labelRect,
      },
    });
    commands.push({
      ...placement,
      command: {
        color: "#ffffff",
        font: "700 10px sans-serif",
        kind: "text",
        rect: labelRect,
        text: label,
      },
    });
  }

  return commands;
}

export function createReferenceHighlightOverlayCommands({
  activeSheetName,
  editingSheetName,
  formulaRefs,
  layout,
  renderTransaction,
}: ReferenceHighlightCommandInput): PlacedOverlayCanvasCommand[] {
  return formulaRefs.flatMap((ref) => {
    const refSheetName = ref.sheet ?? editingSheetName;
    if (refSheetName !== activeSheetName) return [];

    const bounds = buildReferenceBounds(ref.cells);
    if (!bounds) return [];

    if (renderTransaction.freeze.width > 0 || renderTransaction.freeze.height > 0) {
      return renderTransaction.cellPanes.flatMap(pane => {
        const dx = pane.frozenColumns ? renderTransaction.viewport.scrollLeft : 0;
        const dy = pane.frozenRows ? renderTransaction.viewport.scrollTop : 0;
        return boundsSideEntries.flatMap(([side, axis]): PlacedOverlayCanvasCommand[] => {
          const edge = getBoundsSideLayoutRect(layout, bounds, side, REF_HIGHLIGHT_WIDTH);
          if (!edge) return [];
          return [{stickyX: pane.frozenColumns, stickyY: pane.frozenRows,
            stickyLeftOffset: pane.frozenColumns ? dx : undefined, stickyTopOffset: pane.frozenRows ? dy : undefined,
            command: {kind: "line", axis, color: ref.color, lineStyle: ref.lineStyle ?? "dashed", width: REF_HIGHLIGHT_WIDTH,
              rect: coverGridSeamStrokeRect(snapThinStrokeRect({...edge, left: edge.left + dx, top: edge.top + dy}, axis), axis)}}];
        });
      });
    }

    return createBoundsFrameCommands({
      bounds,
      color: ref.color,
      layout,
      lineStyle: ref.lineStyle ?? "dashed",
      renderTransaction,
      width: REF_HIGHLIGHT_WIDTH,
    });
  });
}

export function createBoundsFrameCommands({
  bounds,
  color,
  layout,
  lineStyle,
  renderTransaction,
  width,
}: BoundsFrameCommandInput): PlacedOverlayCanvasCommand[] {
  if (!bounds) return [];

  const anchorRect = getBoundsLayoutRect(layout, bounds);
  if (!anchorRect || anchorRect.width <= 0 || anchorRect.height <= 0) return [];

  const placementGeometry = getSheetOverlayRenderGeometry(renderTransaction, anchorRect);
  if (!placementGeometry) return [];
  const placement = getPanePlacement(placementGeometry);

  return boundsSideEntries.flatMap(([side, axis]) => {
    const sideRect = getBoundsSideLayoutRect(layout, bounds, side, width);
    if (!sideRect) return [];

    const rect = getSheetOverlayRenderGeometry(renderTransaction, sideRect, { anchorRect })?.rect ?? null;
    if (!rect) return [];

    return {
      ...placement,
      command: {
        axis,
        color,
        kind: "line",
        lineStyle,
        rect: coverGridSeamStrokeRect(snapThinStrokeRect(rect, axis), axis),
        width,
      },
    };
  });
}

export function createBoundsCornerHandleModel({
  bounds,
  layout,
  renderTransaction,
  size,
}: BoundsCornerHandleModelInput): BoundsCornerHandleModel | null {
  if (!bounds || size <= 0) return null;

  const anchorRect = getBoundsLayoutRect(layout, bounds);
  if (!anchorRect || anchorRect.width <= 0 || anchorRect.height <= 0) return null;

  const geometry = getSheetOverlayRenderGeometry(renderTransaction, anchorRect);
  if (!geometry) return null;

  return {
    ...getPanePlacement(geometry),
    rect: {
      left: geometry.rect.left + geometry.rect.width - (size / 2),
      top: geometry.rect.top + geometry.rect.height - (size / 2),
      width: size,
      height: size,
    },
  };
}

export function createBoundsCornerHandleCommands({
  borderColor,
  borderWidth = 1,
  fillColor,
  ...input
}: BoundsCornerHandleCommandInput): PlacedOverlayCanvasCommand[] {
  const handle = createBoundsCornerHandleModel(input);
  if (!handle) return [];

  const commands: PlacedOverlayCanvasCommand[] = [
    {
      ...handle,
      command: {
        color: borderColor,
        kind: "fillRect",
        rect: handle.rect,
      },
    },
  ];

  const innerRect = insetRect(handle.rect, Math.max(0, borderWidth));
  if (innerRect.width > 0 && innerRect.height > 0) {
    commands.push({
      ...handle,
      command: {
        color: fillColor,
        kind: "fillRect",
        rect: innerRect,
      },
    });
  }

  return commands;
}

export function createSheetOverlayButtonModel({
  anchorRect,
  buttonAlignment = "end",
  buttonHeight,
  buttonInset = 2,
  buttonMinTopInset = 2,
  buttonOutsideOffset,
  buttonRightInset = 4,
  buttonStartInset = 2,
  buttonWidth,
  renderTransaction,
}: SheetOverlayButtonModelInput): SheetOverlayButtonModel | null {
  if (
    !anchorRect
    || anchorRect.width <= 0
    || anchorRect.height <= 0
    || buttonWidth <= 0
    || buttonHeight <= 0
  ) {
    return null;
  }

  const geometry = getSheetOverlayRenderGeometry(renderTransaction, anchorRect);
  if (!geometry) return null;

  const normalizedStartInset = Math.max(0, buttonStartInset);
  const normalizedRightInset = Math.max(0, buttonRightInset);
  const normalizedTopInset = Math.max(0, buttonMinTopInset);
  const normalizedButtonInset = Math.max(0, buttonInset);
  const preferredButtonLeft = buttonOutsideOffset === undefined
    ? buttonAlignment === "start"
      ? geometry.rect.left + normalizedStartInset
      : Math.max(
          geometry.rect.left + normalizedStartInset,
          geometry.rect.left
            + geometry.rect.width
            - buttonWidth
            - normalizedRightInset,
        )
    : geometry.rect.left + geometry.rect.width + buttonOutsideOffset;
  const clipRight = geometry.clipBounds.left + geometry.clipBounds.width;

  return {
    ...getPanePlacement(geometry),
    buttonRect: {
      height: buttonHeight,
      left: buttonOutsideOffset === undefined
        ? preferredButtonLeft
        : clampLayoutValue(
            preferredButtonLeft,
            geometry.clipBounds.left + normalizedButtonInset,
            clipRight - buttonWidth - normalizedButtonInset,
          ),
      top: geometry.rect.top + Math.max(
        normalizedTopInset,
        Math.round((geometry.rect.height - buttonHeight) / 2),
      ),
      width: buttonWidth,
    },
  };
}

export function createFreezePaneDividerCommands(
  renderTransaction: GridRenderTransaction,
): OverlayCanvasCommand[] {
  const { freeze, sheetSurfaceRect } = renderTransaction;
  const commands: OverlayCanvasCommand[] = [];

  if (freeze.width > 0) {
    commands.push({
      color: FREEZE_PANE_DIVIDER_COLOR,
      kind: "fillRect",
      rect: {
        left: freeze.width - 1,
        top: 0,
        width: 1,
        height: sheetSurfaceRect.height,
      },
    });
  }

  if (freeze.height > 0) {
    commands.push({
      color: FREEZE_PANE_DIVIDER_COLOR,
      kind: "fillRect",
      rect: {
        left: 0,
        top: freeze.height - 1,
        width: sheetSurfaceRect.width,
        height: 1,
      },
    });
  }

  return commands;
}

function insetRect(rect: LayoutRect, amount: number): LayoutRect {
  return {
    left: rect.left + amount,
    top: rect.top + amount,
    width: rect.width - (amount * 2),
    height: rect.height - (amount * 2),
  };
}

function clampLayoutValue(value: number, min: number, max: number): number {
  if (max < min) return min;
  return Math.max(min, Math.min(value, max));
}

function getPanePlacement(geometry: SheetOverlayRenderGeometry): OverlayPanePlacement {
  return {
    stickyLeftOffset: geometry.stickyLeftOffset,
    stickyTopOffset: geometry.stickyTopOffset,
    stickyX: geometry.stickyX,
    stickyY: geometry.stickyY,
  };
}

function buildReferenceBounds(cells: readonly CellCoord[]): RectBounds | null {
  if (cells.length === 0) return null;

  let minRow = Infinity;
  let maxRow = -Infinity;
  let minCol = Infinity;
  let maxCol = -Infinity;

  for (const cell of cells) {
    minRow = Math.min(minRow, cell.row);
    maxRow = Math.max(maxRow, cell.row);
    minCol = Math.min(minCol, cell.col);
    maxCol = Math.max(maxCol, cell.col);
  }

  return {
    topLeft: { row: minRow, col: minCol },
    bottomRight: { row: maxRow, col: maxCol },
  };
}

function getClippedOverlayLabelRect(
  rect: LayoutRect,
  clipBounds: LayoutRect,
  labelLength: number,
): LayoutRect | null {
  const width = labelLength === 3 ? 30 : 38;
  const height = 16;
  const left = Math.min(Math.max(rect.left, clipBounds.left + 2), clipBounds.left + clipBounds.width - width - 2);
  const preferredTop = rect.top - height - 4;
  const top = preferredTop < clipBounds.top
    ? Math.min(rect.top + 2, clipBounds.top + clipBounds.height - height - 2)
    : preferredTop;

  if (left + width <= clipBounds.left || top + height <= clipBounds.top) return null;
  if (left >= clipBounds.left + clipBounds.width || top >= clipBounds.top + clipBounds.height) return null;

  return {
    left,
    top,
    width,
    height,
  };
}

const boundsSideEntries = [
  ["top", "horizontal"],
  ["right", "vertical"],
  ["bottom", "horizontal"],
  ["left", "vertical"],
] as const satisfies readonly (readonly ["top" | "right" | "bottom" | "left", StrokeAxis])[];
