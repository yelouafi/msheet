import type { RectBounds } from "@msheet/core/bounds";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "@msheet/grid-layout";
import {
  parseBorderOverlayState,
  type BorderOverlayKeys,
} from "./border-overlay";
import {
  createGridFrameModel,
  type GridFrameClipboardModel,
  type GridFrameFillModel,
  type GridFrameModel,
  type GridFrameReferenceHighlightModel,
  type GridFrameTableModel,
} from "./grid-frame-model";
import type { HeaderSelectionState } from "./header-canvas";
import type { CanvasCellSourceProvider } from "./sheet-canvas-cell-model";
import type { TableResizePreview } from "./table-resize-overlay";
import type {
  CellRenderPane,
  FreezePaneMetrics,
  GridRenderTransaction,
} from "./transaction";
import {
  NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL,
  type GridPageLayoutViewModel,
} from "./page-layout-view-model";

export interface GridFrameSnapshotSource<TReadModel extends { bounds: RectBounds }> {
  borderOverlayKeys: BorderOverlayKeys;
  cellSourceProvider: CanvasCellSourceProvider<TReadModel>;
  clipboardModel: GridFrameClipboardModel;
  fillModel: GridFrameFillModel;
  headerSelection: HeaderSelectionState;
  refHighlightModel: GridFrameReferenceHighlightModel;
  tableModel: GridFrameTableModel;
}

export interface GridFrameSnapshotCells<TReadModel extends { bounds: RectBounds }> {
  cellSourceProvider: CanvasCellSourceProvider<TReadModel>;
}

export interface GridFrameSnapshotOverlays {
  borderOverlayKeys: BorderOverlayKeys;
  clipboardModel: GridFrameClipboardModel;
  fillModel: GridFrameFillModel;
  refHighlightModel: GridFrameReferenceHighlightModel;
}

export interface GridFrameSnapshotHeaders {
  headerSelection: HeaderSelectionState;
}

export interface GridFrameSnapshotTables {
  tableModel: GridFrameTableModel;
}

export interface GridFrameSnapshotSourceSections<TReadModel extends { bounds: RectBounds }> {
  cells: GridFrameSnapshotCells<TReadModel>;
  headers: GridFrameSnapshotHeaders;
  overlays: GridFrameSnapshotOverlays;
  tables: GridFrameSnapshotTables;
}

export interface GridFrameFillPreview {
  expanded: RectBounds;
}

export type GridFrameSnapshot = GridFrameModel;

export interface CreateGridFrameSnapshotInput<TReadModel extends { bounds: RectBounds }> {
  freeze: Pick<FreezePaneMetrics, "frozenRows" | "frozenColumns">;
  layout: GridLayoutMetrics;
  pageLayout?: GridPageLayoutViewModel;
  previewBounds?: RectBounds | null;
  renderTransaction: GridRenderTransaction;
  showGridlines?: boolean;
  source: GridFrameSnapshotSource<TReadModel>;
  tableResizePreview?: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export interface CreateGridFrameSnapshotFromSectionsInput<TReadModel extends { bounds: RectBounds }>
  extends GridFrameSnapshotSourceSections<TReadModel> {
  fillPreview?: GridFrameFillPreview | null;
  freeze: Pick<FreezePaneMetrics, "frozenRows" | "frozenColumns">;
  layout: GridLayoutMetrics;
  pageLayout?: GridPageLayoutViewModel;
  renderTransaction: GridRenderTransaction;
  showGridlines?: boolean;
  tableResizePreview?: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function createGridFrameSnapshotSourceFromSections<TReadModel extends { bounds: RectBounds }>({
  cells,
  headers,
  overlays,
  tables,
}: GridFrameSnapshotSourceSections<TReadModel>): GridFrameSnapshotSource<TReadModel> {
  return {
    borderOverlayKeys: overlays.borderOverlayKeys,
    cellSourceProvider: cells.cellSourceProvider,
    clipboardModel: overlays.clipboardModel,
    fillModel: overlays.fillModel,
    headerSelection: headers.headerSelection,
    refHighlightModel: overlays.refHighlightModel,
    tableModel: tables.tableModel,
  };
}

export function createGridFrameSnapshotFromSections<TReadModel extends { bounds: RectBounds }>({
  cells,
  fillPreview = null,
  freeze,
  headers,
  layout,
  overlays,
  pageLayout = NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL,
  renderTransaction,
  showGridlines = true,
  tables,
  tableResizePreview = null,
  visibleWindow,
}: CreateGridFrameSnapshotFromSectionsInput<TReadModel>): GridFrameSnapshot {
  return createGridFrameSnapshot({
    freeze,
    layout,
    pageLayout,
    previewBounds: fillPreview?.expanded ?? null,
    renderTransaction,
    showGridlines,
    source: createGridFrameSnapshotSourceFromSections({
      cells,
      headers,
      overlays,
      tables,
    }),
    tableResizePreview,
    visibleWindow,
  });
}

export function createGridFrameSnapshot<TReadModel extends { bounds: RectBounds }>({
  freeze,
  layout,
  pageLayout = NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL,
  previewBounds = null,
  renderTransaction,
  showGridlines = true,
  source,
  tableResizePreview = null,
  visibleWindow,
}: CreateGridFrameSnapshotInput<TReadModel>): GridFrameSnapshot {
  return createGridFrameModel({
    borderState: parseBorderOverlayState(source.borderOverlayKeys),
    cellModel: {
      includeBounds: (bounds, pane) => isBoundsInPane(bounds, pane, freeze),
      sourceProvider: source.cellSourceProvider,
      tables: source.tableModel.tables,
    },
    headerSelection: source.headerSelection,
    layout,
    pageLayout,
    clipboardModel: source.clipboardModel,
    fillModel: source.fillModel,
    previewBounds,
    refHighlightModel: source.refHighlightModel,
    renderTransaction,
    showGridlines,
    tableModel: source.tableModel,
    tableResizePreview,
    visibleWindow,
  });
}

function isBoundsInPane(
  bounds: RectBounds,
  pane: Pick<CellRenderPane, "frozenColumns" | "frozenRows">,
  freeze: Pick<FreezePaneMetrics, "frozenRows" | "frozenColumns">,
): boolean {
  const inFrozenRows = bounds.topLeft.row < freeze.frozenRows;
  const inFrozenColumns = bounds.topLeft.col < freeze.frozenColumns;

  return pane.frozenRows === inFrozenRows && pane.frozenColumns === inFrozenColumns;
}
