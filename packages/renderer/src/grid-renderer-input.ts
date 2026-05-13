import type {
  GridLayoutMetrics,
  GridWindow,
} from "@msheet/grid-layout";
import type { BorderOverlayKeys } from "./border-overlay";
import type {
  GridFrameClipboardModel,
  GridFrameFillModel,
  GridFrameReferenceHighlightModel,
  GridFrameTableModel,
} from "./grid-frame-model";
import type {
  GridFrameFillPreview,
  GridFrameSnapshotSourceSections,
} from "./grid-frame-snapshot";
import type { HeaderSelectionState } from "./header-canvas";
import {
  createCanvasCellSourceProvider,
  type CanvasCellSourceProviderTextClipInput,
  type CanvasCellSourceReadModel,
  type CanvasCellSourceReader,
} from "./sheet-canvas-cell-model";
import type {
  CanvasCell,
  CanvasCellTextClipRect,
} from "./sheet-canvas-types";
import type { TableResizePreview } from "./table-resize-overlay";
import type {
  FreezePaneMetrics,
  GridRenderTransaction,
} from "./transaction";

export interface GridRendererCellSource<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  reader: CanvasCellSourceReader<TReadModel, TReadContext>;
  resolveDisplayText: (model: TReadModel) => string;
  resolveTextAlign: (model: TReadModel) => CanvasCell["textAlign"];
  resolveTextClipRect: (
    input: CanvasCellSourceProviderTextClipInput<TReadModel, TReadContext>,
  ) => CanvasCellTextClipRect;
  resolveTextColorOverride: (model: TReadModel) => string | null;
}

export interface GridRendererInputCells<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  cellSource: GridRendererCellSource<TReadModel, TReadContext>;
}

export type GridRendererInputHeaders = HeaderSelectionState;

export interface GridRendererInputOverlays {
  borderOverlayKeys: BorderOverlayKeys;
  clipboard: GridFrameClipboardModel;
  fill: GridFrameFillModel;
  referenceHighlights: GridFrameReferenceHighlightModel;
}

export type GridRendererInputTables = GridFrameTableModel;

export interface GridRendererInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  cells: GridRendererInputCells<TReadModel, TReadContext>;
  fillPreview?: GridFrameFillPreview | null;
  freeze: Pick<FreezePaneMetrics, "frozenRows" | "frozenColumns">;
  headers: GridRendererInputHeaders;
  layout: GridLayoutMetrics;
  overlays: GridRendererInputOverlays;
  renderTransaction: GridRenderTransaction;
  tables: GridRendererInputTables;
  tableResizePreview?: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export interface GridRendererInputClipboardInput {
  activeSheetId: GridFrameClipboardModel["activeSheetId"];
  clipboard: GridFrameClipboardModel["clipboard"];
  clipboardMode: GridFrameClipboardModel["clipboardMode"];
  showClipboardOverlay: GridFrameClipboardModel["showClipboardOverlay"];
}

export interface CreateGridRendererInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  borderOverlayKeys: GridRendererInputOverlays["borderOverlayKeys"];
  cells: GridRendererInputCells<TReadModel, TReadContext>;
  clipboard: GridRendererInputClipboardInput;
  fill: GridFrameFillModel;
  fillPreview: GridFrameFillPreview | null;
  freeze: GridRendererInput<TReadModel, TReadContext>["freeze"];
  gridWindow: Pick<
    GridRendererInput<TReadModel, TReadContext>,
    "renderTransaction" | "visibleWindow"
  >;
  headers: GridRendererInputHeaders;
  layout: GridLayoutMetrics;
  referenceHighlights: GridFrameReferenceHighlightModel;
  tables: GridRendererInputTables;
  tableResizePreview: TableResizePreview | null;
}

export function createGridRendererInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>({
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
}: CreateGridRendererInput<TReadModel, TReadContext>): GridRendererInput<
  TReadModel,
  TReadContext
> {
  return {
    cells,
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

export function createGridFrameSnapshotSectionsFromRendererInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>({
  cells,
  headers,
  layout,
  overlays,
  tables,
}: Pick<
  GridRendererInput<TReadModel, TReadContext>,
  "cells" | "headers" | "layout" | "overlays" | "tables"
>): GridFrameSnapshotSourceSections<TReadModel> {
  return {
    cells: {
      cellSourceProvider: createCanvasCellSourceProvider({
        layout,
        ...cells.cellSource,
      }),
    },
    headers: {
      headerSelection: headers,
    },
    overlays: {
      borderOverlayKeys: overlays.borderOverlayKeys,
      clipboardModel: overlays.clipboard,
      fillModel: overlays.fill,
      refHighlightModel: overlays.referenceHighlights,
    },
    tables: {
      tableModel: tables,
    },
  };
}
