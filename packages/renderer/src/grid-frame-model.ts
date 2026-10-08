import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
  SelectionState,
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
import type { CanvasCell, CanvasTableRegion } from "./sheet-canvas-types";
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
import {
  NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL,
  type GridPageLayoutViewModel,
} from "./page-layout-view-model";
import type { GridReadTable } from "./grid-read-types";

export interface GridFrameClipboardModel {
  activeSheetId: string;
  clipboard: ClipboardOverlaySource | null;
  clipboardMode: "copy" | "cut" | null;
  showClipboardOverlay: boolean;
}

export interface GridFrameFillModel {
  autofillEnabled?: boolean;
  editingCell: CellCoord | null;
  selection: SelectionState;
  spillAnchor: SelectionOverlaySpillAnchor | null;
}

export interface GridFrameReferenceHighlightModel {
  activeSheetName: string | undefined;
  editingSheetName: string | undefined;
  formulaRefs: readonly ReferenceHighlight[];
}

export interface GridFrameCellModel<TReadModel extends { bounds: RectBounds }> {
  includeBounds?: (bounds: RectBounds, pane: CellRenderPane) => boolean;
  sourceProvider: CanvasCellSourceProvider<TReadModel>;
  tables?: readonly GridReadTable[];
}

export interface GridFrameTableModel {
  activeCell: CellCoord;
  activeSheetId: string;
  editingCell: CellCoord | null;
  tables: readonly GridReadTable[];
}

export interface GridFrameModel {
  cellPanes: readonly GridViewportCellPanePaintModel[];
  headerSelection: HeaderSelectionState;
  layout: GridLayoutMetrics;
  overlayCommandGroups: readonly (readonly PlacedOverlayCanvasCommand[])[];
  pageLayout: GridPageLayoutViewModel;
  renderTransaction: GridRenderTransaction;
  showGridlines: boolean;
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
  pageLayout?: GridPageLayoutViewModel;
  previewBounds?: RectBounds | null;
  refHighlightModel: GridFrameReferenceHighlightModel;
  renderTransaction: GridRenderTransaction;
  showGridlines?: boolean;
  tableModel: GridFrameTableModel;
  tableResizePreview?: TableResizePreview | null;
  visibleWindow: GridWindow;
}

interface GridFrameCellPaneCache {
  cellPanes: readonly GridViewportCellPanePaintModel[];
  layout: GridLayoutMetrics;
  paneKey: string;
  renderKey: unknown;
  tables: readonly GridReadTable[] | undefined;
}

const gridFrameCellPaneCaches = new WeakMap<object, GridFrameCellPaneCache>();

export function createGridFrameModel<TReadModel extends { bounds: RectBounds }>({
  borderState,
  cellModel,
  clipboardModel,
  fillModel,
  headerSelection,
  layout,
  pageLayout = NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL,
  previewBounds = null,
  refHighlightModel,
  renderTransaction,
  showGridlines = true,
  tableModel,
  tableResizePreview = null,
  visibleWindow,
}: GridFrameModelInput<TReadModel>): GridFrameModel {
  const documentCellPanes = buildGridFrameCellPanes({
    cellModel,
    layout,
    renderTransaction,
  });
  const cellPanes = decorateGridFrameCellPaneSelection(
    documentCellPanes,
    fillModel.selection,
  );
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
  const suppressSelectionOverlay = refHighlightModel.formulaRefs
    .some((ref) => ref.suppressSelectionOverlay === true);
  const visualCommands = fillModel.editingCell || suppressSelectionOverlay
    ? []
    : createSelectionOverlayCommands({
        layout,
        previewBounds,
        autofillEnabled: fillModel.autofillEnabled,
        renderTransaction,
        selection: fillModel.selection,
        spillAnchor: fillModel.spillAnchor,
      });
  const tableResizeCommands = createBoundsFrameCommands({
    bounds: getTableResizePreviewBounds(tableModel, tableResizePreview),
    color: TABLE_RESIZE_PREVIEW_COLOR,
    layout,
    lineStyle: "dashed",
    renderTransaction,
    width: TABLE_RESIZE_PREVIEW_WIDTH,
  });
  const tableResizeHandleCommands = createBoundsCornerHandleCommands({
    borderColor: TABLE_RESIZE_HANDLE_BORDER,
    borderWidth: 1,
    bounds: getTableResizeHandleBounds(tableModel, tableResizePreview),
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
    pageLayout,
    renderTransaction,
    showGridlines,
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
  const cacheScope = cellModel.sourceProvider.cacheScope;
  const paneKey = getGridFrameCellPaneKey(renderTransaction);
  const cached = cacheScope ? gridFrameCellPaneCaches.get(cacheScope) : undefined;
  if (
    cached
    && cached.layout === layout
    && cached.paneKey === paneKey
    && Object.is(cached.renderKey, cellModel.sourceProvider.renderKey)
    && cached.tables === cellModel.tables
  ) {
    return cached.cellPanes.slice();
  }

  const cellPanes = renderTransaction.cellPanes.map((pane) => ({
    pane,
    cells: buildCanvasCellModelsForWindow<TReadModel>({
      ...cellModel.sourceProvider,
      includeBounds: cellModel.includeBounds
        ? (bounds) => cellModel.includeBounds?.(bounds, pane) ?? true
        : undefined,
      layout,
      tables: cellModel.tables,
      window: pane.window,
    }).map(removeCanvasCellSelectionBackground),
  }));

  if (cacheScope) {
    gridFrameCellPaneCaches.set(cacheScope, {
      cellPanes,
      layout,
      paneKey,
      renderKey: cellModel.sourceProvider.renderKey,
      tables: cellModel.tables,
    });
  }
  return cellPanes;
}

function getGridFrameCellPaneKey(renderTransaction: GridRenderTransaction): string {
  return renderTransaction.cellPanes.map((pane) => [
    pane.frozenColumns ? 1 : 0,
    pane.frozenRows ? 1 : 0,
    pane.window.rowStart,
    pane.window.rowEnd,
    pane.window.colStart,
    pane.window.colEnd,
    pane.viewportRect.left,
    pane.viewportRect.top,
    pane.viewportRect.width,
    pane.viewportRect.height,
    pane.sheetViewport.left,
    pane.sheetViewport.top,
  ].join(":"))
    .join("|");
}

function removeCanvasCellSelectionBackground(cell: CanvasCell): CanvasCell {
  if (!cell.selectionBackgroundColor) return cell;
  const { selectionBackgroundColor: _selectionBackgroundColor, ...documentCell } = cell;
  return documentCell;
}

function decorateGridFrameCellPaneSelection(
  cellPanes: readonly GridViewportCellPanePaintModel[],
  selection: SelectionState,
): GridViewportCellPanePaintModel[] {
  const ranges = selection.ranges.map(normalizeBounds);
  return cellPanes.map(({ cells, pane }) => ({
    pane,
    cells: cells.map((cell) => {
      if (
        cell.backgroundColor !== null
        || cell.selectionBackgroundBlocked
        || (cell.bounds.topLeft.row === selection.activeCell.row
          && cell.bounds.topLeft.col === selection.activeCell.col)
        || !ranges.some((range) => isCanvasCellBoundsContained(cell.bounds, range))
      ) {
        return cell;
      }
      return {
        ...cell,
        selectionBackgroundColor: "#e8f0fe",
      };
    }),
  }));
}

function isCanvasCellBoundsContained(bounds: RectBounds, range: RectBounds): boolean {
  const target = normalizeBounds(bounds);
  return target.topLeft.row >= range.topLeft.row
    && target.bottomRight.row <= range.bottomRight.row
    && target.topLeft.col >= range.topLeft.col
    && target.bottomRight.col <= range.bottomRight.col;
}

function getTableResizePreviewBounds(
  model: GridFrameTableModel,
  preview: TableResizePreview | null,
) {
  if (!preview || model.editingCell) return null;

  const table = model.tables.find((candidate) => candidate.id === preview.tableId);
  if (!table) return null;

  return getTableResizeFrameBounds(table, preview.bounds);
}

function getTableResizeHandleBounds(
  model: GridFrameTableModel,
  preview: TableResizePreview | null,
) {
  if (model.editingCell) return null;

  const activeTable = findActiveTable(model.tables, model.activeSheetId, model.activeCell);
  if (!activeTable) return null;

  const activeBounds = getTableBounds(activeTable);
  const handleBounds = preview?.tableId === activeTable.id ? preview.bounds : activeBounds;
  return getTableResizeFrameBounds(activeTable, handleBounds);
}
