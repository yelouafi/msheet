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

export interface GridRendererSnapshotCells<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  cellSource: GridRendererCellSource<TReadModel, TReadContext>;
}

export type GridRendererSnapshotHeaders = HeaderSelectionState;

export interface GridRendererSnapshotOverlays {
  borderOverlayKeys: BorderOverlayKeys;
  clipboard: GridFrameClipboardModel;
  fill: GridFrameFillModel;
  referenceHighlights: GridFrameReferenceHighlightModel;
}

export type GridRendererSnapshotTables = GridFrameTableModel;

export interface GridRendererSnapshot<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  cells: GridRendererSnapshotCells<TReadModel, TReadContext>;
  fillPreview?: GridFrameFillPreview | null;
  freeze: Pick<FreezePaneMetrics, "frozenRows" | "frozenColumns">;
  headers: GridRendererSnapshotHeaders;
  layout: GridLayoutMetrics;
  overlays: GridRendererSnapshotOverlays;
  renderTransaction: GridRenderTransaction;
  tables: GridRendererSnapshotTables;
  tableResizePreview?: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function createGridFrameSnapshotSectionsFromRendererSnapshot<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>({
  cells,
  headers,
  layout,
  overlays,
  tables,
}: Pick<
  GridRendererSnapshot<TReadModel, TReadContext>,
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
