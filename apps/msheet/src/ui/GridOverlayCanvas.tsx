import { memo, useLayoutEffect, useMemo, useRef } from "react";
import {
  coverGridSeamStrokeRect,
  createBoundsFrameCommands,
  createClipboardOverlayCommands,
  createReferenceHighlightOverlayCommands,
  paintOverlayCanvas,
  snapThinStrokeRect,
  type OverlayCanvasCommand,
  type OverlayPanePlacement,
  type PlacedOverlayCanvasCommand,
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
import type { AutofillPlan } from "./spreadsheet-ui-session";
import {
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
  type TableResizePreview,
} from "./table-resize-overlay-model";
import { useTableResizeOverlayStoreBridge } from "./use-table-resize-overlay-store-bridge";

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
    () => createReferenceHighlightOverlayCommands({
      ...refHighlightModel,
      layout,
      renderTransaction,
    }),
    [layout, refHighlightModel, renderTransaction],
  );
  const clipboardCommands = useMemo(
    () => createClipboardOverlayCommands({
      ...clipboardModel,
      layout,
      renderTransaction,
    }),
    [clipboardModel, layout, renderTransaction],
  );
  const tableResizeCommands = useMemo(
    () => createBoundsFrameCommands({
      bounds: getTableResizePreviewBounds(tableResizeModel, tableResizePreview),
      color: TABLE_RESIZE_PREVIEW_COLOR,
      layout,
      lineStyle: "dashed",
      renderTransaction,
      width: TABLE_RESIZE_PREVIEW_WIDTH,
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
  commands: readonly PlacedOverlayCanvasCommand[],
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
  item: OverlayPanePlacement,
  pane: Pick<OverlayPaneConfig, "stickyX" | "stickyY">,
): boolean {
  return (item.stickyX === true) === pane.stickyX
    && (item.stickyY === true) === pane.stickyY;
}

function getPaneLocalRect(
  rect: LayoutRect,
  item: OverlayPanePlacement,
  pane: Pick<OverlayPaneConfig, "scrollLeft" | "scrollTop">,
): LayoutRect {
  return {
    ...rect,
    left: rect.left - pane.scrollLeft - (item.stickyX ? item.stickyLeftOffset ?? 0 : 0),
    top: rect.top - pane.scrollTop - (item.stickyY ? item.stickyTopOffset ?? 0 : 0),
  };
}

function getTableResizePreviewBounds(
  model: ReturnType<typeof useTableResizeOverlayStoreBridge>,
  preview: TableResizePreview | null,
) {
  if (!preview || model.editingCell) return null;

  const table = model.tables.find((candidate) => candidate.id === preview.tableId);
  if (!table) return null;

  return getTableResizeFrameBounds(table, preview.bounds);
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
}): Array<{ command: OverlayCanvasCommand } & OverlayPanePlacement> {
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
  const commands: Array<{ command: OverlayCanvasCommand } & OverlayPanePlacement> = [];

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

interface CanvasOutlineFrame extends FillHandleOutlineFrame, OverlayPanePlacement {
  clipBounds?: LayoutRect | null;
}

function getOutlineSideCommands(
  frame: CanvasOutlineFrame,
  color: string,
  lineStyle: "dashed" | "solid",
  clipBounds?: LayoutRect | null,
): Array<{ command: OverlayCanvasCommand } & OverlayPanePlacement> {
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
