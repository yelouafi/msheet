import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { gridRenderController } from "./grid-render-controller";
import type {
  GridFrameCellsSource,
  GridFrameHeaderSource,
  GridFrameOverlaySource,
  GridFrameTableSource,
} from "./grid-frame-source";
import { createGridFrameSnapshotSectionsFromAppSections } from "./grid-frame-snapshot-sections-adapter";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type {
  GridFrameFillPreview,
  GridFrameModels,
  GridRenderTransaction,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";

export interface GridFrameModelsAdapterInput {
  cells: GridFrameCellsSource;
  fillPreview: GridFrameFillPreview | null;
  freeze: FreezePaneMetrics;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  renderTransaction: GridRenderTransaction;
  tables: GridFrameTableSource;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function createGridFrameModelsFromSections({
  cells,
  fillPreview,
  freeze,
  headers,
  layout,
  overlays,
  renderTransaction,
  tables,
  tableResizePreview,
  visibleWindow,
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
    renderTransaction,
    tableResizePreview,
    visibleWindow,
  });
}
