import type { RectBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
  SelectionState,
  SpreadsheetTable,
} from "@msheet/core/types";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "@msheet/grid-layout";
import {
  createBorderOverlayCommands,
  type BorderOverlayState,
} from "./border-overlay";
import type { HeaderSelectionState } from "./header-canvas";
import type {
  ClipboardOverlaySource,
  PlacedOverlayCanvasCommand,
  ReferenceHighlight,
} from "./overlay-commands";
import {
  createBoundsCornerHandleCommands,
  createBoundsFrameCommands,
  createClipboardOverlayCommands,
  createReferenceHighlightOverlayCommands,
} from "./overlay-commands";
import {
  createSelectionOverlayCommands,
  type SelectionOverlaySpillAnchor,
} from "./selection-overlay";
import {
  buildCanvasCellModelsForWindow,
  type CanvasCellSourceProvider,
} from "./sheet-canvas-cell-model";
import { getCanvasTableRegions } from "./sheet-canvas-table-regions";
import type { CanvasTableRegion } from "./sheet-canvas-types";
import {
  TABLE_RESIZE_HANDLE_BORDER,
  TABLE_RESIZE_HANDLE_FILL,
  TABLE_RESIZE_HANDLE_SIZE,
  TABLE_RESIZE_PREVIEW_COLOR,
  TABLE_RESIZE_PREVIEW_WIDTH,
  findActiveTable,
  getTableBounds,
  getTableResizeFrameBounds,
  type TableResizePreview,
} from "./table-resize-overlay";
import type {
  CellRenderPane,
  GridRenderTransaction,
} from "./transaction";
import type { GridViewportCellPanePaintModel } from "./grid-viewport-canvas";

export interface GridFrameClipboardModel {
  activeSheetId: string;
  clipboard: ClipboardOverlaySource | null;
  clipboardMode: "copy" | "cut" | null;
  showClipboardOverlay: boolean;
}

export interface GridFrameFillModel {
  editingCell: CellCoord | null;
  selection: SelectionState;
  spillAnchor: SelectionOverlaySpillAnchor | null;
}

export interface GridFrameReferenceHighlightModel {
  activeSheetName: string | undefined;
  editingSheetName: string | undefined;
  formulaRefs: readonly ReferenceHighlight[];
}

export interface GridFrameTableResizeModel {
  activeCell: CellCoord;
  activeSheetId: string;
  editingCell: CellCoord | null;
  tables: readonly SpreadsheetTable[];
}

export interface GridFrameCellModel<TReadModel extends { bounds: RectBounds }> {
  includeBounds?: (bounds: RectBounds, pane: CellRenderPane) => boolean;
  sourceProvider: CanvasCellSourceProvider<TReadModel>;
  tables?: readonly SpreadsheetTable[];
}

export interface GridFrameTableModel {
  activeCell: CellCoord;
  tables: readonly SpreadsheetTable[];
}

export interface GridFrameModel {
  cellPanes: readonly GridViewportCellPanePaintModel[];
  headerSelection: HeaderSelectionState;
  layout: GridLayoutMetrics;
  overlayCommandGroups: readonly (readonly PlacedOverlayCanvasCommand[])[];
  renderTransaction: GridRenderTransaction;
  tableRegions: readonly CanvasTableRegion[];
  visibleWindow: GridWindow;
}

export interface GridFrameModelInput<TReadModel extends { bounds: RectBounds }> {
  borderState: BorderOverlayState;
  cellModel: GridFrameCellModel<TReadModel>;
  clipboardModel: GridFrameClipboardModel;
  fillModel: GridFrameFillModel;
  headerSelection: HeaderSelectionState;
  layout: GridLayoutMetrics;
  previewBounds?: RectBounds | null;
  refHighlightModel: GridFrameReferenceHighlightModel;
  renderTransaction: GridRenderTransaction;
  tableModel: GridFrameTableModel;
  tableResizeModel: GridFrameTableResizeModel;
  tableResizePreview?: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function createGridFrameModel<TReadModel extends { bounds: RectBounds }>({
  borderState,
  cellModel,
  clipboardModel,
  fillModel,
  headerSelection,
  layout,
  previewBounds = null,
  refHighlightModel,
  renderTransaction,
  tableModel,
  tableResizeModel,
  tableResizePreview = null,
  visibleWindow,
}: GridFrameModelInput<TReadModel>): GridFrameModel {
  const cellPanes = buildGridFrameCellPanes({
    cellModel,
    layout,
    renderTransaction,
  });
  const tableRegions = getCanvasTableRegions(tableModel.tables, tableModel.activeCell);
  const referenceCommands = createReferenceHighlightOverlayCommands({
    ...refHighlightModel,
    layout,
    renderTransaction,
  });
  const clipboardCommands = createClipboardOverlayCommands({
    ...clipboardModel,
    layout,
    renderTransaction,
  });
  const borderCommands = createBorderOverlayCommands({
    layout,
    renderTransaction,
    state: borderState,
  });
  const visualCommands = fillModel.editingCell
    ? []
    : createSelectionOverlayCommands({
        layout,
        previewBounds,
        renderTransaction,
        selection: fillModel.selection,
        spillAnchor: fillModel.spillAnchor,
      });
  const tableResizeCommands = createBoundsFrameCommands({
    bounds: getTableResizePreviewBounds(tableResizeModel, tableResizePreview),
    color: TABLE_RESIZE_PREVIEW_COLOR,
    layout,
    lineStyle: "dashed",
    renderTransaction,
    width: TABLE_RESIZE_PREVIEW_WIDTH,
  });
  const tableResizeHandleCommands = createBoundsCornerHandleCommands({
    borderColor: TABLE_RESIZE_HANDLE_BORDER,
    borderWidth: 1,
    bounds: getTableResizeHandleBounds(tableResizeModel, tableResizePreview),
    fillColor: TABLE_RESIZE_HANDLE_FILL,
    layout,
    renderTransaction,
    size: TABLE_RESIZE_HANDLE_SIZE,
  });

  return {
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
    renderTransaction,
    tableRegions,
    visibleWindow,
  };
}

function buildGridFrameCellPanes<TReadModel extends { bounds: RectBounds }>({
  cellModel,
  layout,
  renderTransaction,
}: {
  cellModel: GridFrameCellModel<TReadModel>;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
}): GridViewportCellPanePaintModel[] {
  return renderTransaction.cellPanes.map((pane) => ({
    pane,
    cells: buildCanvasCellModelsForWindow<TReadModel>({
      ...cellModel.sourceProvider,
      includeBounds: cellModel.includeBounds
        ? (bounds) => cellModel.includeBounds?.(bounds, pane) ?? true
        : undefined,
      layout,
      tables: cellModel.tables,
      window: pane.window,
    }),
  }));
}

function getTableResizePreviewBounds(
  model: GridFrameTableResizeModel,
  preview: TableResizePreview | null,
) {
  if (!preview || model.editingCell) return null;

  const table = model.tables.find((candidate) => candidate.id === preview.tableId);
  if (!table) return null;

  return getTableResizeFrameBounds(table, preview.bounds);
}

function getTableResizeHandleBounds(
  model: GridFrameTableResizeModel,
  preview: TableResizePreview | null,
) {
  if (model.editingCell) return null;

  const activeTable = findActiveTable(model.tables, model.activeSheetId, model.activeCell);
  if (!activeTable) return null;

  const activeBounds = getTableBounds(activeTable);
  const handleBounds = preview?.tableId === activeTable.id ? preview.bounds : activeBounds;
  return getTableResizeFrameBounds(activeTable, handleBounds);
}
