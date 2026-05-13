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

export type GridRendererSnapshotCells<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> = GridRendererInputCells<TReadModel, TReadContext>;

export type GridRendererSnapshotHeaders = GridRendererInputHeaders;

export type GridRendererSnapshotOverlays = GridRendererInputOverlays;

export type GridRendererSnapshotTables = GridRendererInputTables;

export type GridRendererSnapshot<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> = GridRendererInput<TReadModel, TReadContext>;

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

export const createGridFrameSnapshotSectionsFromRendererSnapshot =
  createGridFrameSnapshotSectionsFromRendererInput;
