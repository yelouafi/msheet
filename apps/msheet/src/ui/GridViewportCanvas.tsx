import { memo, useLayoutEffect, useMemo, useRef } from "react";
import {
  HEADER_THIN_STROKE_WIDTH,
  createBoundsCornerHandleCommands,
  createBoundsFrameCommands,
  createClipboardOverlayCommands,
  createFreezePaneDividerCommands,
  createReferenceHighlightOverlayCommands,
  createSelectionOverlayCommands,
  paintColumnHeaderCanvasContext,
  paintCornerHeaderCanvasContext,
  paintOverlayCanvasContext,
  paintRowHeaderCanvasContext,
  paintSheetCanvasContext,
  prepareGridCanvasContext,
  type GridCanvasContext2D,
  type OverlayCanvasCommand,
  type OverlayPanePlacement,
  type PlacedOverlayCanvasCommand,
  type SheetCanvasPaintCaches,
} from "@msheet/renderer";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type {
  AxisHeaderRenderPane,
  CellRenderPane,
  GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import type {
  GridLayoutMetrics,
  GridWindow,
  LayoutRect,
} from "./spreadsheet-ui-layout";
import type { AutofillPlan, RectBounds } from "./spreadsheet-ui-session";
import { buildCanvasCells } from "./sheet-canvas-cell-model";
import { getCanvasTableRegions } from "./sheet-canvas-table-style";
import { useSheetCanvasStoreBridge } from "./use-sheet-canvas-store-bridge";
import { useHeaderCanvasSelection } from "./use-header-canvas-store-bridge";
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

const RENDER_CHROME = {
  columnHeaderHeight: COL_HEADER_HEIGHT,
  rowHeaderWidth: ROW_HEADER_WIDTH,
};
const TABLE_RESIZE_PREVIEW_WIDTH = 2;
const TABLE_RESIZE_PREVIEW_COLOR = "#107c41";

interface GridViewportCanvasProps {
  fillPreview: AutofillPlan | null;
  fontVersion: number;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableResizePreview: TableResizePreview | null;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}

interface CellPanePaintModel {
  cells: ReturnType<typeof buildCanvasCells>;
  pane: CellRenderPane;
}

interface OverlayPaneConfig {
  height: number;
  key: string;
  scrollLeft: number;
  scrollTop: number;
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX: boolean;
  stickyY: boolean;
  viewportRect: LayoutRect;
  width: number;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  fillPreview,
  fontVersion,
  freeze,
  layout,
  renderTransaction,
  tableResizePreview,
  viewport,
  visibleWindow,
}: GridViewportCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const paintCaches = useMemo<SheetCanvasPaintCaches>(() => ({
    textLayout: new Map(),
    fontMetrics: new Map(),
  }), [fontVersion]);
  const {
    activeCell,
    cellReader,
    displaySettings,
    renderKey,
    tables,
  } = useSheetCanvasStoreBridge();
  const headerSelection = useHeaderCanvasSelection();
  const borderCommands = useBorderOverlayModel(layout, renderTransaction);
  const clipboardModel = useClipboardOverlayStoreBridge();
  const fillModel = useFillHandleOverlayStoreBridge();
  const refHighlightModel = useRefHighlightOverlayStoreBridge();
  const tableResizeModel = useTableResizeOverlayStoreBridge();

  const tableRegions = useMemo(
    () => getCanvasTableRegions(tables, activeCell),
    [activeCell, tables],
  );
  const cellPanes = useMemo<CellPanePaintModel[]>(
    () => renderTransaction.cellPanes.map((pane) => ({
      pane,
      cells: buildCanvasCells(
        layout,
        pane.window,
        displaySettings,
        cellReader,
        tables,
        (bounds) => isBoundsInPane(bounds, pane, freeze),
      ),
    })),
    [
      cellReader,
      displaySettings,
      freeze.frozenColumns,
      freeze.frozenRows,
      layout,
      renderKey,
      renderTransaction,
      tables,
    ],
  );
  const overlayPanes = useMemo(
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
          previewBounds: fillPreview?.expanded ?? null,
          renderTransaction,
          selection: fillModel.selection,
          spillAnchor: fillModel.spillAnchor,
        }),
    [fillModel, fillPreview, layout, renderTransaction],
  );

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    const pixelRatio = getCanvasPixelRatio();
    const ctx = prepareGridCanvasContext({
      canvas,
      height: viewport.height,
      pixelRatio,
      width: viewport.width,
    });
    if (!ctx) return;

    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, viewport.width, viewport.height);

    for (const { cells, pane } of cellPanes) {
      paintInRect(ctx, pane.viewportRect, () => {
        paintSheetCanvasContext(
          ctx,
          layout,
          cells,
          tableRegions,
          {
            height: pane.viewportRect.height,
            scrollLeft: pane.sheetViewport.left,
            scrollTop: pane.sheetViewport.top,
            width: pane.viewportRect.width,
          },
          paintCaches,
          pixelRatio,
        );
      });
    }

    paintPlacedOverlayCommands(ctx, overlayPanes, referenceCommands);
    paintPlacedOverlayCommands(ctx, overlayPanes, clipboardCommands);
    paintPlacedOverlayCommands(ctx, overlayPanes, borderCommands);
    paintPlacedOverlayCommands(ctx, overlayPanes, visualCommands);
    paintPlacedOverlayCommands(ctx, overlayPanes, tableResizeCommands);
    paintPlacedOverlayCommands(ctx, overlayPanes, tableResizeHandleCommands);
    paintInRect(ctx, renderTransaction.sheetSurfaceRect, () => {
      paintOverlayCanvasContext(ctx, freezeDividerCommands);
    });

    paintColumnHeaders(ctx, layout, renderTransaction.columnHeaderPanes, headerSelection, viewport, visibleWindow, pixelRatio);
    paintRowHeaders(ctx, layout, renderTransaction.rowHeaderPanes, headerSelection, viewport, visibleWindow, pixelRatio);
    paintInRect(ctx, {
      height: COL_HEADER_HEIGHT + HEADER_THIN_STROKE_WIDTH,
      left: 0,
      top: 0,
      width: ROW_HEADER_WIDTH + HEADER_THIN_STROKE_WIDTH,
    }, () => {
      paintCornerHeaderCanvasContext(
        ctx,
        COL_HEADER_HEIGHT + HEADER_THIN_STROKE_WIDTH,
        ROW_HEADER_WIDTH + HEADER_THIN_STROKE_WIDTH,
        RENDER_CHROME,
        pixelRatio,
      );
    });
  }, [
    borderCommands,
    cellPanes,
    clipboardCommands,
    freezeDividerCommands,
    headerSelection,
    layout,
    overlayPanes,
    paintCaches,
    referenceCommands,
    renderTransaction,
    tableRegions,
    tableResizeCommands,
    tableResizeHandleCommands,
    viewport.height,
    viewport.width,
    visibleWindow,
    visualCommands,
  ]);

  return (
    <div
      className="sticky left-0 top-0 z-[1] h-0 w-0 pointer-events-none"
      aria-hidden="true"
    >
      <canvas
        ref={canvasRef}
        data-testid="grid-viewport-canvas"
        className="absolute left-0 top-0 pointer-events-none"
        style={{
          width: `${viewport.width}px`,
          height: `${viewport.height}px`,
        }}
      />
    </div>
  );
});

function paintColumnHeaders(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  panes: readonly AxisHeaderRenderPane[],
  selection: ReturnType<typeof useHeaderCanvasSelection>,
  viewport: GridViewportState,
  visibleWindow: GridWindow,
  pixelRatio: number,
) {
  for (const pane of panes) {
    const canvasHeight = COL_HEADER_HEIGHT + HEADER_THIN_STROKE_WIDTH;
    const canvasWidth = pane.viewportRect.width + HEADER_THIN_STROKE_WIDTH;
    paintInRect(ctx, {
      height: canvasHeight,
      left: pane.viewportRect.left,
      top: pane.viewportRect.top,
      width: canvasWidth,
    }, () => {
      paintColumnHeaderCanvasContext({
        canvasHeight,
        canvasWidth,
        chrome: RENDER_CHROME,
        ctx,
        layout,
        pixelRatio,
        selection,
        surfaceWidth: pane.viewportRect.width,
        viewport: { ...viewport, scrollLeft: pane.sheetOffset },
        visibleWindow: {
          ...visibleWindow,
          colStart: pane.window.start,
          colEnd: pane.window.end,
        },
      });
    });
  }
}

function paintRowHeaders(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  panes: readonly AxisHeaderRenderPane[],
  selection: ReturnType<typeof useHeaderCanvasSelection>,
  viewport: GridViewportState,
  visibleWindow: GridWindow,
  pixelRatio: number,
) {
  for (const pane of panes) {
    const canvasHeight = pane.viewportRect.height + HEADER_THIN_STROKE_WIDTH;
    const canvasWidth = ROW_HEADER_WIDTH + HEADER_THIN_STROKE_WIDTH;
    paintInRect(ctx, {
      height: canvasHeight,
      left: pane.viewportRect.left,
      top: pane.viewportRect.top,
      width: canvasWidth,
    }, () => {
      paintRowHeaderCanvasContext({
        canvasHeight,
        canvasWidth,
        chrome: RENDER_CHROME,
        ctx,
        layout,
        pixelRatio,
        selection,
        surfaceHeight: pane.viewportRect.height,
        viewport: { ...viewport, scrollTop: pane.sheetOffset },
        visibleWindow: {
          ...visibleWindow,
          rowStart: pane.window.start,
          rowEnd: pane.window.end,
        },
      });
    });
  }
}

function paintPlacedOverlayCommands(
  ctx: GridCanvasContext2D,
  panes: readonly OverlayPaneConfig[],
  commands: readonly PlacedOverlayCanvasCommand[],
) {
  for (const pane of panes) {
    const paneCommands = toPaneCommands(commands, pane);
    if (paneCommands.length === 0) continue;

    paintInRect(ctx, pane.viewportRect, () => {
      paintOverlayCanvasContext(ctx, paneCommands);
    });
  }
}

function paintInRect(
  ctx: GridCanvasContext2D,
  rect: LayoutRect,
  paint: () => void,
) {
  if (rect.width <= 0 || rect.height <= 0) return;

  ctx.save();
  ctx.rect(rect.left, rect.top, rect.width, rect.height);
  ctx.clip();
  ctx.translate(rect.left, rect.top);
  paint();
  ctx.restore();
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
    scrollLeft: pane.sheetViewport.left,
    scrollTop: pane.sheetViewport.top,
    stickyLeftOffset: stickyX ? viewport.scrollLeft : undefined,
    stickyTopOffset: stickyY ? viewport.scrollTop : undefined,
    stickyX,
    stickyY,
    viewportRect: pane.viewportRect,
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

function isBoundsInPane(
  bounds: RectBounds,
  pane: CellRenderPane,
  freeze: FreezePaneMetrics,
): boolean {
  const inFrozenRows = bounds.topLeft.row < freeze.frozenRows;
  const inFrozenColumns = bounds.topLeft.col < freeze.frozenColumns;

  return pane.frozenRows === inFrozenRows && pane.frozenColumns === inFrozenColumns;
}

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}
