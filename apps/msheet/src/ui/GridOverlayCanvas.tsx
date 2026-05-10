import { memo, useLayoutEffect, useMemo, useRef } from "react";
import {
  coverGridSeamStrokeRect,
  paintOverlayCanvas,
  snapThinStrokeRect,
  type OverlayCanvasCommand,
} from "@msheet/renderer";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { GridStickyPane, getStickyPanePositionStyle } from "./GridStickyPane";
import {
  FILL_HANDLE_SIZE,
  OUTLINE_SIDE_ENTRIES,
  PREVIEW_BORDER_WIDTH,
  getOutlineFrame,
  getSelectionOutlineFrames,
  getSpillOutlineFrame,
  type FillHandleOutlineFrame,
  type OutlineAxis,
} from "./fill-handle-overlay-model";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type {
  CellRenderPane,
  GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import { getSheetOverlayRenderGeometry } from "./spreadsheet-ui-renderer";
import type { AutofillPlan, CellCoord, RectBounds } from "./spreadsheet-ui-session";
import {
  getBoundsLayoutRect,
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
  type GridWindow,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import { useBorderOverlayModel } from "./use-border-overlay-model";
import { useClipboardOverlayStoreBridge } from "./use-clipboard-overlay-store-bridge";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import { useRefHighlightOverlayStoreBridge } from "./use-ref-highlight-overlay-store-bridge";
import {
  getTableResizeFrameBounds,
  getTableResizeLayoutRect,
  type TableResizePreview,
} from "./table-resize-overlay-model";
import { useTableResizeOverlayStoreBridge } from "./use-table-resize-overlay-store-bridge";

const CLIPBOARD_BORDER_WIDTH = 2;
const REF_HIGHLIGHT_WIDTH = 2;
const TABLE_RESIZE_PREVIEW_WIDTH = 2;
const TABLE_RESIZE_PREVIEW_COLOR = "#107c41";

interface GridOverlayCanvasProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  preview: AutofillPlan | null;
  renderTransaction: GridRenderTransaction;
  tableResizePreview: TableResizePreview | null;
  viewport: GridViewportState;
}

interface OverlayPaneConfig {
  key: string;
  height: number;
  screenLeft: number;
  screenTop: number;
  scrollLeft: number;
  scrollTop: number;
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX: boolean;
  stickyY: boolean;
  visibleWindow: GridWindow;
  width: number;
}

interface PanePlacedOverlay {
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX?: boolean;
  stickyY?: boolean;
}

export const GridOverlayCanvas = memo(function GridOverlayCanvas({
  freeze,
  layout,
  preview,
  renderTransaction,
  tableResizePreview,
  viewport,
}: GridOverlayCanvasProps) {
  const borderLines = useBorderOverlayModel(layout, renderTransaction);
  const clipboardModel = useClipboardOverlayStoreBridge();
  const fillModel = useFillHandleOverlayStoreBridge();
  const refHighlightModel = useRefHighlightOverlayStoreBridge();
  const tableResizeModel = useTableResizeOverlayStoreBridge();
  const panes = useMemo(
    () => renderTransaction.cellPanes.map((pane) => getOverlayPane(pane, viewport)),
    [renderTransaction, viewport.scrollLeft, viewport.scrollTop],
  );
  const referenceCommands = useMemo(
    () => getReferenceHighlightVisualCommands({
      layout,
      model: refHighlightModel,
      renderTransaction,
    }),
    [layout, refHighlightModel, renderTransaction],
  );
  const clipboardCommands = useMemo(
    () => getClipboardVisualCommands({
      layout,
      model: clipboardModel,
      renderTransaction,
    }),
    [clipboardModel, layout, renderTransaction],
  );
  const tableResizeCommands = useMemo(
    () => getTableResizePreviewVisualCommands({
      layout,
      model: tableResizeModel,
      preview: tableResizePreview,
      renderTransaction,
    }),
    [layout, renderTransaction, tableResizeModel, tableResizePreview],
  );
  const visualCommands = useMemo(
    () => fillModel.editingCell
      ? []
      : getSelectionVisualCommands({
          fillModel,
          freeze,
          layout,
          preview,
          renderTransaction,
          viewport,
        }),
    [fillModel, freeze, layout, preview, renderTransaction, viewport],
  );

  return (
    <>
      {panes.map((pane) => (
        <OverlayCanvasPane
          key={`refs:${pane.key}`}
          pane={pane}
          commands={toPaneCommands(referenceCommands, pane)}
          testId="reference-overlay-canvas"
          zIndex={5}
        />
      ))}
      {panes.map((pane) => (
        <OverlayCanvasPane
          key={`clipboard:${pane.key}`}
          pane={pane}
          commands={toPaneCommands(clipboardCommands, pane)}
          testId="clipboard-overlay-canvas"
          zIndex={7}
        />
      ))}
      {panes.map((pane) => (
        <OverlayCanvasPane
          key={`borders:${pane.key}`}
          pane={pane}
          commands={borderLines.flatMap((line) => {
            if (!isItemInPane(line, pane)) return [];
            return {
              axis: line.axis,
              color: line.color,
              kind: "line",
              lineStyle: line.lineStyle,
              rect: getPaneLocalRect(line.rect, line, pane),
              width: line.width,
            } satisfies OverlayCanvasCommand;
          })}
          testId="border-overlay-canvas"
          zIndex={10}
        />
      ))}
      {panes.map((pane) => (
        <OverlayCanvasPane
          key={`visuals:${pane.key}`}
          pane={pane}
          commands={toPaneCommands(visualCommands, pane)}
          testId="selection-overlay-canvas"
          zIndex={12}
        />
      ))}
      {panes.map((pane) => (
        <OverlayCanvasPane
          key={`table-resize:${pane.key}`}
          pane={pane}
          commands={toPaneCommands(tableResizeCommands, pane)}
          testId="table-resize-preview-canvas"
          zIndex={17}
        />
      ))}
    </>
  );
});

function OverlayCanvasPane({
  commands,
  pane,
  testId,
  zIndex,
}: {
  commands: readonly OverlayCanvasCommand[];
  pane: OverlayPaneConfig;
  testId: string;
  zIndex: number;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    paintOverlayCanvas({
      canvas,
      commands,
      height: pane.height,
      pixelRatio: getCanvasPixelRatio(),
      width: pane.width,
    });
  }, [commands, pane.height, pane.width]);

  const placement = {
    stickyLeftOffset: pane.stickyLeftOffset,
    stickyTopOffset: pane.stickyTopOffset,
    stickyX: pane.stickyX,
    stickyY: pane.stickyY,
  };
  const canvas = (
    <canvas
      ref={canvasRef}
      data-testid={testId}
      aria-hidden="true"
      className="absolute pointer-events-none"
      style={{
        ...getStickyPanePositionStyle({
          left: pane.screenLeft,
          placement,
          top: pane.screenTop,
        }),
        width: `${pane.width}px`,
        height: `${pane.height}px`,
        zIndex,
      }}
    />
  );

  return (
    <GridStickyPane
      className="pointer-events-none"
      stickyX={pane.stickyX}
      stickyY={pane.stickyY}
      zIndex={zIndex}
    >
      {canvas}
    </GridStickyPane>
  );
}

function toPaneCommands(
  commands: Array<{ command: OverlayCanvasCommand } & PanePlacedOverlay>,
  pane: OverlayPaneConfig,
): OverlayCanvasCommand[] {
  return commands.flatMap((command) => {
    if (!isItemInPane(command, pane)) return [];
    return {
      ...command.command,
      rect: getPaneLocalRect(command.command.rect, command, pane),
    } as OverlayCanvasCommand;
  });
}

function getOverlayPane(
  pane: CellRenderPane,
  viewport: Pick<GridViewportState, "scrollLeft" | "scrollTop">,
): OverlayPaneConfig {
  const stickyX = pane.frozenColumns;
  const stickyY = pane.frozenRows;

  return {
    key: pane.id,
    height: pane.viewportRect.height,
    screenLeft: pane.viewportRect.left - ROW_HEADER_WIDTH + viewport.scrollLeft,
    screenTop: pane.viewportRect.top - COL_HEADER_HEIGHT + viewport.scrollTop,
    scrollLeft: pane.sheetViewport.left,
    scrollTop: pane.sheetViewport.top,
    stickyLeftOffset: stickyX ? viewport.scrollLeft : undefined,
    stickyTopOffset: stickyY ? viewport.scrollTop : undefined,
    stickyX,
    stickyY,
    visibleWindow: pane.window,
    width: pane.viewportRect.width,
  };
}

function isItemInPane(
  item: PanePlacedOverlay,
  pane: Pick<OverlayPaneConfig, "stickyX" | "stickyY">,
): boolean {
  return (item.stickyX === true) === pane.stickyX
    && (item.stickyY === true) === pane.stickyY;
}

function getPaneLocalRect(
  rect: LayoutRect,
  item: PanePlacedOverlay,
  pane: Pick<OverlayPaneConfig, "scrollLeft" | "scrollTop">,
): LayoutRect {
  return {
    ...rect,
    left: rect.left - pane.scrollLeft - (item.stickyX ? item.stickyLeftOffset ?? 0 : 0),
    top: rect.top - pane.scrollTop - (item.stickyY ? item.stickyTopOffset ?? 0 : 0),
  };
}

function getClipboardVisualCommands({
  layout,
  model,
  renderTransaction,
}: {
  layout: GridLayoutMetrics;
  model: ReturnType<typeof useClipboardOverlayStoreBridge>;
  renderTransaction: GridRenderTransaction;
}): Array<{ command: OverlayCanvasCommand } & PanePlacedOverlay> {
  const {
    activeSheetId,
    clipboard,
    clipboardMode,
    showClipboardOverlay,
  } = model;

  if (!clipboard || !clipboardMode || !showClipboardOverlay) return [];
  if (clipboard.sourceSheetId !== activeSheetId) return [];

  const rect = getBoundsLayoutRect(layout, clipboard.bounds);
  if (!rect) return [];

  const geometry = getSheetOverlayRenderGeometry(renderTransaction, rect);
  if (!geometry) return [];

  const primary = clipboardMode === "cut" ? "#d97706" : "#111827";
  const fill = clipboardMode === "cut" ? "rgba(245, 158, 11, 0.12)" : "rgba(26, 115, 232, 0.04)";
  const label = clipboardMode === "cut" ? "CUT" : "COPY";
  const labelRect = getClippedLabelRect(geometry.rect, geometry.clipBounds, label.length);
  const placement = getPanePlacement(geometry);
  const commands: Array<{ command: OverlayCanvasCommand } & PanePlacedOverlay> = [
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
    ...getBoundsSideCommands({
      anchorRect: rect,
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

function getReferenceHighlightVisualCommands({
  layout,
  model,
  renderTransaction,
}: {
  layout: GridLayoutMetrics;
  model: ReturnType<typeof useRefHighlightOverlayStoreBridge>;
  renderTransaction: GridRenderTransaction;
}): Array<{ command: OverlayCanvasCommand } & PanePlacedOverlay> {
  const {
    activeSheetName,
    editingSheetName,
    formulaRefs,
  } = model;

  return formulaRefs.flatMap((ref) => {
    const refSheetName = ref.sheet ?? editingSheetName;
    if (refSheetName !== activeSheetName) return [];

    const bounds = buildReferenceBounds(ref.cells);
    if (!bounds) return [];

    const rect = getBoundsLayoutRect(layout, bounds);
    if (!rect) return [];

    return getBoundsSideCommands({
      anchorRect: rect,
      bounds,
      color: ref.color,
      layout,
      lineStyle: "dashed",
      renderTransaction,
      width: REF_HIGHLIGHT_WIDTH,
    });
  });
}

function getTableResizePreviewVisualCommands({
  layout,
  model,
  preview,
  renderTransaction,
}: {
  layout: GridLayoutMetrics;
  model: ReturnType<typeof useTableResizeOverlayStoreBridge>;
  preview: TableResizePreview | null;
  renderTransaction: GridRenderTransaction;
}): Array<{ command: OverlayCanvasCommand } & PanePlacedOverlay> {
  if (!preview || model.editingCell) return [];

  const table = model.tables.find((candidate) => candidate.id === preview.tableId);
  if (!table) return [];

  const frameBounds = getTableResizeFrameBounds(table, preview.bounds);
  const anchorRect = getTableResizeLayoutRect(layout, frameBounds);
  if (!anchorRect || anchorRect.width <= 0 || anchorRect.height <= 0) return [];

  return getBoundsSideCommands({
    anchorRect,
    bounds: frameBounds,
    color: TABLE_RESIZE_PREVIEW_COLOR,
    layout,
    lineStyle: "dashed",
    renderTransaction,
    width: TABLE_RESIZE_PREVIEW_WIDTH,
  });
}

function getBoundsSideCommands({
  anchorRect,
  bounds,
  color,
  layout,
  lineStyle,
  renderTransaction,
  width,
}: {
  anchorRect: LayoutRect;
  bounds: RectBounds;
  color: string;
  layout: GridLayoutMetrics;
  lineStyle: "dashed" | "solid";
  renderTransaction: GridRenderTransaction;
  width: number;
}): Array<{ command: OverlayCanvasCommand } & PanePlacedOverlay> {
  const placementGeometry = getSheetOverlayRenderGeometry(renderTransaction, anchorRect);
  if (!placementGeometry) return [];
  const placement = getPanePlacement(placementGeometry);

  return OUTLINE_SIDE_ENTRIES.flatMap(([side, axis]) => {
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
      } satisfies OverlayCanvasCommand,
    };
  });
}

function getPanePlacement(
  geometry: ReturnType<typeof getSheetOverlayRenderGeometry>,
): PanePlacedOverlay {
  return {
    stickyLeftOffset: geometry?.stickyLeftOffset,
    stickyTopOffset: geometry?.stickyTopOffset,
    stickyX: geometry?.stickyX,
    stickyY: geometry?.stickyY,
  };
}

function buildReferenceBounds(cells: CellCoord[]) {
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

function getClippedLabelRect(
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

function getSelectionVisualCommands({
  fillModel,
  freeze,
  layout,
  preview,
  renderTransaction,
  viewport,
}: {
  fillModel: ReturnType<typeof useFillHandleOverlayStoreBridge>;
  freeze: Pick<FreezePaneMetrics, "height" | "width">;
  layout: GridLayoutMetrics;
  preview: AutofillPlan | null;
  renderTransaction: GridRenderTransaction;
  viewport: GridViewportState;
}): Array<{ command: OverlayCanvasCommand } & PanePlacedOverlay> {
  const canAutofill = fillModel.selection.ranges.length === 1;
  const outlineFrames = getSelectionOutlineFrames(layout, fillModel.selection).flatMap((frame) => {
    const adjustedFrame = adjustOutlineFrame(frame, renderTransaction);
    if (!adjustedFrame) return [];
    return [{
      ...adjustedFrame,
      clipBounds: shouldClipOverlay(viewport, freeze) ? adjustedFrame.clipBounds : null,
    }];
  });
  const primaryFrame = outlineFrames[outlineFrames.length - 1] ?? null;
  const fillHandleRect = primaryFrame ? getFillHandleRect(primaryFrame.rect) : null;
  const visibleFillHandleRect =
    fillHandleRect && isRectVisibleWithinClipBounds(fillHandleRect, primaryFrame?.clipBounds)
      ? fillHandleRect
      : null;
  const spillFrame = adjustNullableOutlineFrame(
    getSpillOutlineFrame(layout, fillModel.selection, fillModel.spillAnchor),
    renderTransaction,
  );
  const previewBounds = canAutofill ? preview?.expanded ?? null : null;
  const previewFrame = previewBounds
    ? adjustNullableOutlineFrame(getOutlineFrame(layout, previewBounds, PREVIEW_BORDER_WIDTH), renderTransaction)
    : null;
  const commands: Array<{ command: OverlayCanvasCommand } & PanePlacedOverlay> = [];

  if (previewFrame) {
    commands.push({
      ...previewFrame,
      command: {
        color: "rgba(26, 115, 232, 0.06)",
        kind: "fillRect",
        rect: previewFrame.rect,
      },
    });
    commands.push(...getOutlineSideCommands(previewFrame, "#2563eb", "dashed"));
  }

  commands.push(...outlineFrames.flatMap((frame) =>
    getOutlineSideCommands(frame, "#2563eb", "solid", frame.clipBounds)
  ));

  if (spillFrame) {
    commands.push(...getOutlineSideCommands(spillFrame, "#10b981", "solid"));
  }

  if (canAutofill && visibleFillHandleRect && primaryFrame) {
    commands.push({
      ...primaryFrame,
      command: {
        color: "#ffffff",
        kind: "fillRect",
        rect: expandRect(visibleFillHandleRect, 1),
      },
    });
    commands.push({
      ...primaryFrame,
      command: {
        color: "#1a73e8",
        kind: "fillRect",
        rect: visibleFillHandleRect,
      },
    });
  }

  return commands;
}

interface CanvasOutlineFrame extends FillHandleOutlineFrame, PanePlacedOverlay {
  clipBounds?: LayoutRect | null;
}

function getOutlineSideCommands(
  frame: CanvasOutlineFrame,
  color: string,
  lineStyle: "dashed" | "solid",
  clipBounds?: LayoutRect | null,
): Array<{ command: OverlayCanvasCommand } & PanePlacedOverlay> {
  return OUTLINE_SIDE_ENTRIES.flatMap(([side, axis]) => {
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
  axis: OutlineAxis,
  clipBounds: LayoutRect | null | undefined,
): LayoutRect | null {
  const snapped = snapThinStrokeRect(sideRect, axis);
  const covered = coverGridSeamStrokeRect(snapped, axis);
  return clipBounds ? getClippedSideRect(covered, clipBounds) : covered;
}

function adjustNullableOutlineFrame(
  frame: FillHandleOutlineFrame | null,
  renderTransaction: GridRenderTransaction,
): CanvasOutlineFrame | null {
  return frame ? adjustOutlineFrame(frame, renderTransaction) : null;
}

function adjustOutlineFrame(
  frame: FillHandleOutlineFrame,
  renderTransaction: GridRenderTransaction,
): CanvasOutlineFrame | null {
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

function isRectVisibleWithinClipBounds(rect: LayoutRect, clipBounds: LayoutRect | null | undefined): boolean {
  if (!clipBounds) return true;
  return (
    rect.left + rect.width > clipBounds.left &&
    rect.left < clipBounds.left + clipBounds.width &&
    rect.top + rect.height > clipBounds.top &&
    rect.top < clipBounds.top + clipBounds.height
  );
}

function shouldClipOverlay(
  viewport: GridViewportState,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
): boolean {
  return viewport.scrollLeft > 0 || viewport.scrollTop > 0 || freeze.width > 0 || freeze.height > 0;
}

function getClippedSideRect(
  sideRect: LayoutRect | null,
  clipBounds: LayoutRect | null | undefined,
): LayoutRect | null {
  if (!sideRect || !clipBounds) return sideRect;

  const left = Math.max(sideRect.left, clipBounds.left);
  const top = Math.max(sideRect.top, clipBounds.top);
  const right = Math.min(sideRect.left + sideRect.width, clipBounds.left + clipBounds.width);
  const bottom = Math.min(sideRect.top + sideRect.height, clipBounds.top + clipBounds.height);

  if (right <= left || bottom <= top) return null;

  return {
    left,
    top,
    width: right - left,
    height: bottom - top,
  };
}

function expandRect(rect: LayoutRect, amount: number): LayoutRect {
  return {
    left: rect.left - amount,
    top: rect.top - amount,
    width: rect.width + amount * 2,
    height: rect.height + amount * 2,
  };
}

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}
