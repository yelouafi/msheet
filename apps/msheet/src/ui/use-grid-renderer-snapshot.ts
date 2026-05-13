import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridFrameSource } from "./grid-frame-source";
import { createGridRendererCellSource } from "./grid-renderer-cell-source";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CellReadContext, CellReadModel } from "./spreadsheet-ui-session";
import type {
  GridFrameFillPreview,
  GridRendererSnapshot,
  GridWindowModel,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";

interface UseGridRendererSnapshotInput {
  fillPreview: GridFrameFillPreview | null;
  frameSource: GridFrameSource;
  freeze: FreezePaneMetrics;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  tableResizePreview: TableResizePreview | null;
}

export function useGridRendererSnapshot({
  fillPreview,
  frameSource,
  freeze,
  gridWindow,
  layout,
  tableResizePreview,
}: UseGridRendererSnapshotInput): GridRendererSnapshot<CellReadModel, CellReadContext> {
  const cells = frameSource.cells;
  const cellSource = useMemo(
    () => createGridRendererCellSource(layout, cells),
    [
      cells.displaySettings,
      cells.reader,
      cells.renderKey,
      layout,
    ],
  );

  return useMemo(
    () => ({
      cells: {
        cellSource,
      },
      fillPreview,
      freeze,
      headers: frameSource.headers,
      layout,
      overlays: frameSource.overlays,
      renderTransaction: gridWindow.renderTransaction,
      tables: frameSource.tables,
      tableResizePreview,
      visibleWindow: gridWindow.visibleWindow,
    }),
    [
      cellSource,
      fillPreview,
      freeze,
      frameSource.headers,
      frameSource.overlays,
      frameSource.tables,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      tableResizePreview,
    ],
  );
}
