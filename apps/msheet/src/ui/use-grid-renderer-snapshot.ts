import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridRendererSource } from "./grid-renderer-source";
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
  freeze: FreezePaneMetrics;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  rendererSource: GridRendererSource;
  tableResizePreview: TableResizePreview | null;
}

export function useGridRendererSnapshot({
  fillPreview,
  freeze,
  gridWindow,
  layout,
  rendererSource,
  tableResizePreview,
}: UseGridRendererSnapshotInput): GridRendererSnapshot<CellReadModel, CellReadContext> {
  const cells = rendererSource.cells;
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
      headers: rendererSource.headers,
      layout,
      overlays: rendererSource.overlays,
      renderTransaction: gridWindow.renderTransaction,
      tables: rendererSource.tables,
      tableResizePreview,
      visibleWindow: gridWindow.visibleWindow,
    }),
    [
      cellSource,
      fillPreview,
      freeze,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      rendererSource.headers,
      rendererSource.overlays,
      rendererSource.tables,
      tableResizePreview,
    ],
  );
}
