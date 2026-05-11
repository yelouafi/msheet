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

export interface GridFrameSnapshotSource<TReadModel extends { bounds: RectBounds }> {
  borderOverlayKeys: BorderOverlayKeys;
  cellSourceProvider: CanvasCellSourceProvider<TReadModel>;
  clipboardModel: GridFrameClipboardModel;
  fillModel: GridFrameFillModel;
  headerSelection: HeaderSelectionState;
  refHighlightModel: GridFrameReferenceHighlightModel;
  tableModel: GridFrameTableModel;
}

export type GridFrameSnapshot = GridFrameModel;

export interface CreateGridFrameSnapshotInput<TReadModel extends { bounds: RectBounds }> {
  freeze: Pick<FreezePaneMetrics, "frozenRows" | "frozenColumns">;
  layout: GridLayoutMetrics;
  previewBounds?: RectBounds | null;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSnapshotSource<TReadModel>;
  tableResizePreview?: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function createGridFrameSnapshot<TReadModel extends { bounds: RectBounds }>({
  freeze,
  layout,
  previewBounds = null,
  renderTransaction,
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
    clipboardModel: source.clipboardModel,
    fillModel: source.fillModel,
    previewBounds,
    refHighlightModel: source.refHighlightModel,
    renderTransaction,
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
