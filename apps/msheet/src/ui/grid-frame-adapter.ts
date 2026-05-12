import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { gridRenderController } from "./grid-render-controller";
import type {
  GridFrameCellsSource,
  GridFrameHeaderSource,
  GridFrameOverlaySource,
  GridFrameTableSource,
} from "./grid-frame-source";
import { createGridFrameSnapshotSectionsFromAppSections } from "./grid-frame-snapshot-sections-adapter";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type {
  GridFrameFillPreview,
  GridFrameModels,
  GridWindowModel,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";

export interface GridFrameModelsAdapterInput {
  cells: GridFrameCellsSource;
  fillPreview: GridFrameFillPreview | null;
  freeze: FreezePaneMetrics;
  gridWindow: GridWindowModel;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  tables: GridFrameTableSource;
  tableResizePreview: TableResizePreview | null;
}

export function createGridFrameModelsFromSections({
  cells,
  fillPreview,
  freeze,
  gridWindow,
  headers,
  layout,
  overlays,
  tables,
  tableResizePreview,
}: GridFrameModelsAdapterInput): GridFrameModels {
  const frameSnapshotSections = createGridFrameSnapshotSectionsFromAppSections({
    cells,
    headers,
    layout,
    overlays,
    tables,
  });

  return gridRenderController.createFrameModelsFromSections({
    ...frameSnapshotSections,
    fillPreview,
    freeze,
    layout,
    renderTransaction: gridWindow.renderTransaction,
    tableResizePreview,
    visibleWindow: gridWindow.visibleWindow,
  });
}
