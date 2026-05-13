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
  GridRendererInput,
  GridRendererInputHeaders,
  GridRendererInputOverlays,
  GridRendererInputTables,
  GridWindowModel,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";

export interface GridRendererInputClipboardInput {
  activeSheetId: GridFrameClipboardModel["activeSheetId"];
  clipboard: GridFrameClipboardModel["clipboard"];
  clipboardMode: GridFrameClipboardModel["clipboardMode"];
  showClipboardOverlay: GridFrameClipboardModel["showClipboardOverlay"];
}

export interface CreateGridRendererInput {
  borderOverlayKeys: GridRendererInputOverlays["borderOverlayKeys"];
  cells: GridRendererCellsSource;
  clipboard: GridRendererInputClipboardInput;
  fill: GridFrameFillModel;
  fillPreview: GridFrameFillPreview | null;
  freeze: GridRendererInput<CellReadModel, CellReadContext>["freeze"];
  gridWindow: Pick<GridWindowModel, "renderTransaction" | "visibleWindow">;
  headers: GridRendererInputHeaders;
  layout: GridLayoutMetrics;
  referenceHighlights: GridFrameReferenceHighlightModel;
  tables: GridRendererInputTables;
  tableResizePreview: TableResizePreview | null;
}

export type GridRendererSnapshotClipboardInput = GridRendererInputClipboardInput;

export type CreateGridRendererSnapshotInput = CreateGridRendererInput;

export function createGridRendererInput({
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
}: CreateGridRendererInput): GridRendererInput<CellReadModel, CellReadContext> {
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

export const createGridRendererSnapshot = createGridRendererInput;
