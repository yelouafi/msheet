import type {
  GridLayoutMetrics,
  GridWindow,
} from "@msheet/grid-layout";
import type {
  GridFrameFillPreview,
  GridFrameSnapshotSourceSections,
} from "./grid-frame-snapshot";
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

export interface GridRendererSnapshot<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> extends Omit<GridFrameSnapshotSourceSections<TReadModel>, "cells"> {
  cells: GridRendererSnapshotCells<TReadModel, TReadContext>;
  fillPreview?: GridFrameFillPreview | null;
  freeze: Pick<FreezePaneMetrics, "frozenRows" | "frozenColumns">;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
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
    headers,
    overlays,
    tables,
  };
}
