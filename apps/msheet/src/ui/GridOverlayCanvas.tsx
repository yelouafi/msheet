import { memo, useLayoutEffect, useMemo, useRef } from "react";
import {
  createBoundsCornerHandleCommands,
  createBoundsFrameCommands,
  createClipboardOverlayCommands,
  createFreezePaneDividerCommands,
  createReferenceHighlightOverlayCommands,
  createSelectionOverlayCommands,
  paintOverlayCanvas,
  type OverlayCanvasCommand,
  type OverlayPanePlacement,
  type PlacedOverlayCanvasCommand,
} from "@msheet/renderer";
import { GridStickyPane, getStickyPanePositionStyle } from "./GridStickyPane";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type {
  CellRenderPane,
  GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import type { AutofillPlan } from "./spreadsheet-ui-session";
import {
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import { useBorderOverlayModel } from "./use-border-overlay-model";
import { useClipboardOverlayStoreBridge } from "./use-clipboard-overlay-store-bridge";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import { useRefHighlightOverlayStoreBridge } from "./use-ref-highlight-overlay-store-bridge";
import {
  findActiveTable,
  getTableBounds,
  getTableResizeFrameBounds,
  TABLE_RESIZE_HANDLE_BORDER,
  TABLE_RESIZE_HANDLE_FILL,
  TABLE_RESIZE_HANDLE_SIZE,
  type TableResizePreview,
} from "./table-resize-overlay-model";
import { useTableResizeOverlayStoreBridge } from "./use-table-resize-overlay-store-bridge";

const TABLE_RESIZE_PREVIEW_WIDTH = 2;
const TABLE_RESIZE_PREVIEW_COLOR = "#107c41";

interface GridOverlayCanvasProps {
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
  width: number;
}

export const GridOverlayCanvas = memo(function GridOverlayCanvas({
  layout,
  preview,
  renderTransaction,
  tableResizePreview,
  viewport,
}: GridOverlayCanvasProps) {
  const borderCommands = useBorderOverlayModel(layout, renderTransaction);
  const clipboardModel = useClipboardOverlayStoreBridge();
  const fillModel = useFillHandleOverlayStoreBridge();
  const refHighlightModel = useRefHighlightOverlayStoreBridge();
  const tableResizeModel = useTableResizeOverlayStoreBridge();
  const panes = useMemo(
    () => renderTransaction.cellPanes.map((pane) => getOverlayPane(pane, viewport)),
    [renderTransaction, viewport.scrollLeft, viewport.scrollTop],
  );
  const freezeDividerCommands = useMemo(
    () => createFreezePaneDividerCommands(renderTransaction),
    [renderTransaction],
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
  const tableResizeHandleCommands = useMemo(
    () => createBoundsCornerHandleCommands({
      borderColor: TABLE_RESIZE_HANDLE_BORDER,
      borderWidth: 1,
      bounds: getTableResizeHandleBounds(tableResizeModel, tableResizePreview),
      fillColor: TABLE_RESIZE_HANDLE_FILL,
      layout,
      renderTransaction,
      size: TABLE_RESIZE_HANDLE_SIZE,
    }),
    [layout, renderTransaction, tableResizeModel, tableResizePreview],
  );
  const visualCommands = useMemo(
    () => fillModel.editingCell
      ? []
      : createSelectionOverlayCommands({
          layout,
          previewBounds: preview?.expanded ?? null,
          renderTransaction,
          selection: fillModel.selection,
          spillAnchor: fillModel.spillAnchor,
        }),
    [fillModel, layout, preview, renderTransaction],
  );

  return (
    <>
      {freezeDividerCommands.length > 0 ? (
        <OverlayCanvasPane
          pane={getFreezeDividerPane(renderTransaction)}
          commands={freezeDividerCommands}
          testId="freeze-pane-divider-canvas"
          zIndex={4}
        />
      ) : null}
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
          commands={toPaneCommands(borderCommands, pane)}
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
      {panes.map((pane) => (
        <OverlayCanvasPane
          key={`table-resize-handle:${pane.key}`}
          pane={pane}
          commands={toPaneCommands(tableResizeHandleCommands, pane)}
          testId="table-resize-handle-canvas"
          zIndex={18}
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

function getFreezeDividerPane(renderTransaction: GridRenderTransaction): OverlayPaneConfig {
  return {
    key: "freeze-divider",
    height: renderTransaction.sheetSurfaceRect.height,
    screenLeft: 0,
    screenTop: 0,
    scrollLeft: 0,
    scrollTop: 0,
    stickyX: true,
    stickyY: true,
    width: renderTransaction.sheetSurfaceRect.width,
  };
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

function getTableResizeHandleBounds(
  model: ReturnType<typeof useTableResizeOverlayStoreBridge>,
  preview: TableResizePreview | null,
) {
  if (model.editingCell) return null;

  const activeTable = findActiveTable(model.tables, model.activeSheetId, model.activeCell);
  if (!activeTable) return null;

  const activeBounds = getTableBounds(activeTable);
  const handleBounds = preview?.tableId === activeTable.id ? preview.bounds : activeBounds;
  return getTableResizeFrameBounds(activeTable, handleBounds);
}

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}
