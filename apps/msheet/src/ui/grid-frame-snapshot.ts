import {
  TABLE_RESIZE_HANDLE_BORDER,
  TABLE_RESIZE_HANDLE_FILL,
  TABLE_RESIZE_HANDLE_SIZE,
  TABLE_RESIZE_PREVIEW_COLOR,
  TABLE_RESIZE_PREVIEW_WIDTH,
  createBorderOverlayCommands,
  createBoundsCornerHandleCommands,
  createBoundsFrameCommands,
  createClipboardOverlayCommands,
  createReferenceHighlightOverlayCommands,
  createSelectionOverlayCommands,
  findActiveTable,
  getTableBounds,
  getTableResizeFrameBounds,
  parseBorderOverlayState,
  type BorderOverlayKeys,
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
import type { AutofillPlan, CellCoord, RectBounds, SpreadsheetTable } from "./spreadsheet-ui-session";
import { buildCanvasCells } from "./sheet-canvas-cell-model";
import { getCanvasTableRegions } from "./sheet-canvas-table-style";
import type { ClipboardOverlayStoreBridge } from "./use-clipboard-overlay-store-bridge";
import type { FillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import type { RefHighlightOverlayStoreBridge } from "./use-ref-highlight-overlay-store-bridge";
import type {
  SheetCanvasCellReader,
  SheetCanvasDisplaySettings,
} from "./use-sheet-canvas-store-bridge";
import type { TableResizeOverlayStoreBridge } from "./use-table-resize-overlay-store-bridge";

export interface GridFrameSourceSnapshot {
  activeCell: CellCoord;
  borderOverlayKeys: BorderOverlayKeys;
  cellReader: SheetCanvasCellReader;
  clipboardModel: ClipboardOverlayStoreBridge;
  displaySettings: SheetCanvasDisplaySettings;
  fillModel: FillHandleOverlayStoreBridge;
  headerSelection: HeaderSelectionState;
  refHighlightModel: RefHighlightOverlayStoreBridge;
  renderKey: string;
  tableResizeModel: TableResizeOverlayStoreBridge;
  tables: readonly SpreadsheetTable[];
}

export interface GridFrameSnapshot {
  cellPanes: readonly GridViewportCellPanePaintModel[];
  headerSelection: HeaderSelectionState;
  layout: GridLayoutMetrics;
  overlayCommandGroups: readonly (readonly PlacedOverlayCanvasCommand[])[];
  renderTransaction: GridRenderTransaction;
  tableRegions: ReturnType<typeof getCanvasTableRegions>;
  visibleWindow: GridWindow;
}

export interface CreateGridFrameSnapshotInput {
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSourceSnapshot;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function createGridFrameSnapshot({
  fillPreview,
  freeze,
  layout,
  renderTransaction,
  source,
  tableResizePreview,
  visibleWindow,
}: CreateGridFrameSnapshotInput): GridFrameSnapshot {
  const tableRegions = getCanvasTableRegions(source.tables, source.activeCell);
  const cellPanes = renderTransaction.cellPanes.map((pane) => ({
    pane,
    cells: buildCanvasCells(
      layout,
      pane.window,
      source.displaySettings,
      source.cellReader,
      source.tables,
      (bounds) => isBoundsInPane(bounds, pane, freeze),
    ),
  }));
  const borderCommands = createBorderOverlayCommands({
    layout,
    renderTransaction,
    state: parseBorderOverlayState(source.borderOverlayKeys),
  });
  const referenceCommands = createReferenceHighlightOverlayCommands({
    ...source.refHighlightModel,
    layout,
    renderTransaction,
  });
  const clipboardCommands = createClipboardOverlayCommands({
    ...source.clipboardModel,
    layout,
    renderTransaction,
  });
  const tableResizeCommands = createBoundsFrameCommands({
    bounds: getTableResizePreviewBounds(source.tableResizeModel, tableResizePreview),
    color: TABLE_RESIZE_PREVIEW_COLOR,
    layout,
    lineStyle: "dashed",
    renderTransaction,
    width: TABLE_RESIZE_PREVIEW_WIDTH,
  });
  const tableResizeHandleCommands = createBoundsCornerHandleCommands({
    borderColor: TABLE_RESIZE_HANDLE_BORDER,
    borderWidth: 1,
    bounds: getTableResizeHandleBounds(source.tableResizeModel, tableResizePreview),
    fillColor: TABLE_RESIZE_HANDLE_FILL,
    layout,
    renderTransaction,
    size: TABLE_RESIZE_HANDLE_SIZE,
  });
  const visualCommands = source.fillModel.editingCell
    ? []
    : createSelectionOverlayCommands({
        layout,
        previewBounds: fillPreview?.expanded ?? null,
        renderTransaction,
        selection: source.fillModel.selection,
        spillAnchor: source.fillModel.spillAnchor,
      });

  return {
    cellPanes,
    headerSelection: source.headerSelection,
    layout,
    overlayCommandGroups: [
      referenceCommands,
      clipboardCommands,
      borderCommands,
      visualCommands,
      tableResizeCommands,
      tableResizeHandleCommands,
    ],
    renderTransaction,
    tableRegions,
    visibleWindow,
  };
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
