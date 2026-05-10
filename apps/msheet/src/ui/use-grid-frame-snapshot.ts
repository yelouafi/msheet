import { useMemo } from "react";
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
  type GridViewportCellPanePaintModel,
  type HeaderSelectionState,
  type PlacedOverlayCanvasCommand,
  type TableResizePreview,
} from "@msheet/renderer";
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
import { useBorderOverlayModel } from "./use-border-overlay-model";
import { useClipboardOverlayStoreBridge } from "./use-clipboard-overlay-store-bridge";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import { useHeaderCanvasSelection } from "./use-header-canvas-store-bridge";
import { useRefHighlightOverlayStoreBridge } from "./use-ref-highlight-overlay-store-bridge";
import { useSheetCanvasStoreBridge } from "./use-sheet-canvas-store-bridge";
import {
  useTableResizeOverlayStoreBridge,
  type TableResizeOverlayStoreBridge,
} from "./use-table-resize-overlay-store-bridge";

export interface GridFrameSnapshot {
  cellPanes: readonly GridViewportCellPanePaintModel[];
  headerSelection: HeaderSelectionState;
  layout: GridLayoutMetrics;
  overlayCommandGroups: readonly (readonly PlacedOverlayCanvasCommand[])[];
  renderTransaction: GridRenderTransaction;
  tableRegions: ReturnType<typeof getCanvasTableRegions>;
  visibleWindow: GridWindow;
}

interface GridFrameSnapshotInput {
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function useGridFrameSnapshot({
  fillPreview,
  freeze,
  layout,
  renderTransaction,
  tableResizePreview,
  visibleWindow,
}: GridFrameSnapshotInput): GridFrameSnapshot {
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
  const overlayCommandGroups = useMemo(
    () => [
      referenceCommands,
      clipboardCommands,
      borderCommands,
      visualCommands,
      tableResizeCommands,
      tableResizeHandleCommands,
    ],
    [
      borderCommands,
      clipboardCommands,
      referenceCommands,
      tableResizeCommands,
      tableResizeHandleCommands,
      visualCommands,
    ],
  );

  return useMemo(
    () => ({
      cellPanes,
      headerSelection,
      layout,
      overlayCommandGroups,
      renderTransaction,
      tableRegions,
      visibleWindow,
    }),
    [
      cellPanes,
      headerSelection,
      layout,
      overlayCommandGroups,
      renderTransaction,
      tableRegions,
      visibleWindow,
    ],
  );
}

function getTableResizePreviewBounds(
  model: TableResizeOverlayStoreBridge,
  preview: TableResizePreview | null,
) {
  if (!preview || model.editingCell) return null;

  const table = model.tables.find((candidate) => candidate.id === preview.tableId);
  if (!table) return null;

  return getTableResizeFrameBounds(table, preview.bounds);
}

function getTableResizeHandleBounds(
  model: TableResizeOverlayStoreBridge,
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
