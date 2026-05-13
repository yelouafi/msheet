import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { createGridRendererSnapshot } from "./grid-renderer-snapshot-builder";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CellReadContext, CellReadModel } from "./spreadsheet-ui-session";
import type {
  GridFrameFillPreview,
  GridRendererSnapshot,
  GridWindowModel,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import { useGridRendererState } from "./use-grid-renderer-state";

interface UseGridRendererSnapshotInput {
  fillPreview: GridFrameFillPreview | null;
  freeze: FreezePaneMetrics;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  tableResizePreview: TableResizePreview | null;
}

export function useGridRendererSnapshot({
  fillPreview,
  freeze,
  gridWindow,
  layout,
  tableResizePreview,
}: UseGridRendererSnapshotInput): GridRendererSnapshot<CellReadModel, CellReadContext> {
  const rendererState = useGridRendererState();

  return useMemo(
    () => createGridRendererSnapshot({
      ...rendererState,
      fillPreview,
      freeze,
      gridWindow,
      layout,
      tableResizePreview,
    }),
    [
      fillPreview,
      freeze,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      rendererState,
      tableResizePreview,
    ],
  );
}
