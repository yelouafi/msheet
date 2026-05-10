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
import type { GridRenderTransaction } from "./transaction";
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

export interface GridFrameModel {
  cellPanes: readonly GridViewportCellPanePaintModel[];
  headerSelection: HeaderSelectionState;
  layout: GridLayoutMetrics;
  overlayCommandGroups: readonly (readonly PlacedOverlayCanvasCommand[])[];
  renderTransaction: GridRenderTransaction;
  tableRegions: readonly CanvasTableRegion[];
  visibleWindow: GridWindow;
}

export interface GridFrameModelInput {
  borderState: BorderOverlayState;
  cellPanes: readonly GridViewportCellPanePaintModel[];
  clipboardModel: GridFrameClipboardModel;
  fillModel: GridFrameFillModel;
  headerSelection: HeaderSelectionState;
  layout: GridLayoutMetrics;
  previewBounds?: RectBounds | null;
  refHighlightModel: GridFrameReferenceHighlightModel;
  renderTransaction: GridRenderTransaction;
  tableRegions: readonly CanvasTableRegion[];
  tableResizeModel: GridFrameTableResizeModel;
  tableResizePreview?: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function createGridFrameModel({
  borderState,
  cellPanes,
  clipboardModel,
  fillModel,
  headerSelection,
  layout,
  previewBounds = null,
  refHighlightModel,
  renderTransaction,
  tableRegions,
  tableResizeModel,
  tableResizePreview = null,
  visibleWindow,
}: GridFrameModelInput): GridFrameModel {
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
