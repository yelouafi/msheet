import {
  createGridRendererCellSource,
  type GridRendererCellsSource,
} from "./grid-renderer-cell-source";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CellReadContext, CellReadModel } from "./spreadsheet-ui-session";
import type {
  GridFrameClipboardModel,
  GridFrameFillModel,
  GridFrameFillPreview,
  GridFrameReferenceHighlightModel,
  GridRendererSnapshot,
  GridRendererSnapshotHeaders,
  GridRendererSnapshotOverlays,
  GridRendererSnapshotTables,
  GridWindowModel,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";

export interface GridRendererSnapshotClipboardInput {
  activeSheetId: GridFrameClipboardModel["activeSheetId"];
  clipboard: GridFrameClipboardModel["clipboard"];
  clipboardMode: GridFrameClipboardModel["clipboardMode"];
  showClipboardOverlay: GridFrameClipboardModel["showClipboardOverlay"];
}

export interface CreateGridRendererSnapshotInput {
  borderOverlayKeys: GridRendererSnapshotOverlays["borderOverlayKeys"];
  cells: GridRendererCellsSource;
  clipboard: GridRendererSnapshotClipboardInput;
  fill: GridFrameFillModel;
  fillPreview: GridFrameFillPreview | null;
  freeze: GridRendererSnapshot<CellReadModel, CellReadContext>["freeze"];
  gridWindow: Pick<GridWindowModel, "renderTransaction" | "visibleWindow">;
  headers: GridRendererSnapshotHeaders;
  layout: GridLayoutMetrics;
  referenceHighlights: GridFrameReferenceHighlightModel;
  tables: GridRendererSnapshotTables;
  tableResizePreview: TableResizePreview | null;
}

export function createGridRendererSnapshot({
  borderOverlayKeys,
  cells,
  clipboard,
  fill,
  fillPreview,
  freeze,
  gridWindow,
  headers,
  layout,
  referenceHighlights,
  tables,
  tableResizePreview,
}: CreateGridRendererSnapshotInput): GridRendererSnapshot<CellReadModel, CellReadContext> {
  return {
    cells: {
      cellSource: createGridRendererCellSource(layout, cells),
    },
    fillPreview,
    freeze,
    headers,
    layout,
    overlays: {
      borderOverlayKeys,
      clipboard: {
        activeSheetId: clipboard.activeSheetId,
        clipboard: clipboard.clipboard
          ? {
              bounds: clipboard.clipboard.bounds,
              sourceSheetId: clipboard.clipboard.sourceSheetId,
            }
          : null,
        clipboardMode: clipboard.clipboardMode,
        showClipboardOverlay: clipboard.showClipboardOverlay,
      },
      fill,
      referenceHighlights,
    },
    renderTransaction: gridWindow.renderTransaction,
    tables,
    tableResizePreview,
    visibleWindow: gridWindow.visibleWindow,
  };
}
