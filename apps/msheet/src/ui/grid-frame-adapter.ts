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
import type { AutofillPlan } from "./spreadsheet-ui-session";
import type {
  GridFrameModel,
  GridInteractionFrameModel,
  GridRenderTransaction,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";

export interface GridFrameModelAdapterInput {
  cells: GridFrameCellsSource;
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  renderTransaction: GridRenderTransaction;
  tables: GridFrameTableSource;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export interface GridInteractionFrameModelAdapterInput {
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  renderTransaction: GridRenderTransaction;
  tables: GridFrameTableSource;
  tableResizePreview: TableResizePreview | null;
}

export function createGridFrameModelFromSections({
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
}: GridFrameModelAdapterInput): GridFrameModel {
  const frameSnapshotSections = createGridFrameSnapshotSectionsFromAppSections({
    cells,
    headers,
    layout,
    overlays,
    tables,
  });

  return gridRenderController.createFrameSnapshotFromSections({
    ...frameSnapshotSections,
    freeze,
    layout,
    previewBounds: fillPreview?.expanded ?? null,
    renderTransaction,
    tableResizePreview,
    visibleWindow,
  });
}

export function createGridInteractionFrameModelFromSections({
  layout,
  overlays,
  renderTransaction,
  tables,
  tableResizePreview,
}: GridInteractionFrameModelAdapterInput): GridInteractionFrameModel {
  return gridRenderController.createInteractionFrame({
    fillModel: overlays.fill,
    layout,
    renderTransaction,
    tableModel: tables.model,
    tableResizePreview,
  });
}
