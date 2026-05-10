import { memo, useLayoutEffect, useMemo, useRef } from "react";
import {
  TABLE_RESIZE_HANDLE_BORDER,
  TABLE_RESIZE_HANDLE_FILL,
  TABLE_RESIZE_HANDLE_SIZE,
  TABLE_RESIZE_PREVIEW_COLOR,
  TABLE_RESIZE_PREVIEW_WIDTH,
  createBoundsCornerHandleCommands,
  createBoundsFrameCommands,
  createClipboardOverlayCommands,
  createReferenceHighlightOverlayCommands,
  createSelectionOverlayCommands,
  findActiveTable,
  getTableBounds,
  getTableResizeFrameBounds,
  paintGridViewportCanvas,
  type GridViewportCellPanePaintModel,
  type SheetCanvasPaintCaches,
  type TableResizePreview,
} from "@msheet/renderer";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type {
  CellRenderPane,
  GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import type {
  GridLayoutMetrics,
  GridWindow,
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
import { useTableResizeOverlayStoreBridge } from "./use-table-resize-overlay-store-bridge";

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
  const cellPanes = useMemo<GridViewportCellPanePaintModel[]>(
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

    paintGridViewportCanvas({
      canvas,
      cellPanes,
      headerSelection,
      layout,
      overlayCommandGroups: [
        referenceCommands,
        clipboardCommands,
        borderCommands,
        visualCommands,
        tableResizeCommands,
        tableResizeHandleCommands,
      ],
      paintCaches,
      pixelRatio: getCanvasPixelRatio(),
      renderTransaction,
      tableRegions,
      visibleWindow,
    });
  }, [
    borderCommands,
    cellPanes,
    clipboardCommands,
    headerSelection,
    layout,
    paintCaches,
    referenceCommands,
    renderTransaction,
    tableRegions,
    tableResizeCommands,
    tableResizeHandleCommands,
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
