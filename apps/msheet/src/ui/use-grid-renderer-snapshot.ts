import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridFrameSource } from "./grid-frame-source";
import { createGridFrameSnapshotSectionsFromAppSections } from "./grid-frame-snapshot-sections-adapter";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CellReadModel } from "./spreadsheet-ui-session";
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
}: UseGridRendererSnapshotInput): GridRendererSnapshot<CellReadModel> {
  const frameSnapshotSections = useMemo(
    () => createGridFrameSnapshotSectionsFromAppSections({
      ...frameSource,
      layout,
    }),
    [
      frameSource,
      layout,
    ],
  );

  return useMemo(
    () => ({
      ...frameSnapshotSections,
      fillPreview,
      freeze,
      layout,
      renderTransaction: gridWindow.renderTransaction,
      tableResizePreview,
      visibleWindow: gridWindow.visibleWindow,
    }),
    [
      fillPreview,
      freeze,
      frameSnapshotSections,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      tableResizePreview,
    ],
  );
}
