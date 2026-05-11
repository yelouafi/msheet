import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { gridRenderController } from "./grid-render-controller";
import type { GridFrameSource } from "./grid-frame-source";
import { createSheetCanvasCellSourceProvider } from "./sheet-canvas-cell-model";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type { AutofillPlan, CellReadModel } from "./spreadsheet-ui-session";
import type {
  GridFrameSnapshot,
  GridFrameSnapshotSource as RendererGridFrameSnapshotSource,
  GridInteractionFrameModel,
  GridRenderTransaction,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";

export interface GridFrameSnapshotAdapterInput {
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSource;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export interface GridInteractionFrameAdapterInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSource;
  tableResizePreview: TableResizePreview | null;
}

export function createGridFrameSnapshotFromSource({
  fillPreview,
  freeze,
  layout,
  renderTransaction,
  source,
  tableResizePreview,
  visibleWindow,
}: GridFrameSnapshotAdapterInput): GridFrameSnapshot {
  return gridRenderController.createFrameSnapshot({
    freeze,
    layout,
    previewBounds: fillPreview?.expanded ?? null,
    renderTransaction,
    source: createRendererFrameSource(layout, source),
    tableResizePreview,
    visibleWindow,
  });
}

export function createGridInteractionFrameFromSource({
  layout,
  renderTransaction,
  source,
  tableResizePreview,
}: GridInteractionFrameAdapterInput): GridInteractionFrameModel {
  return gridRenderController.createInteractionFrame({
    fillModel: source.fillModel,
    layout,
    renderTransaction,
    tableModel: source.tableModel,
    tableResizePreview,
  });
}

function createRendererFrameSource(
  layout: GridLayoutMetrics,
  source: GridFrameSource,
): RendererGridFrameSnapshotSource<CellReadModel> {
  const cellSourceProvider = createSheetCanvasCellSourceProvider(
    layout,
    source.displaySettings,
    source.cellReader,
  );

  return {
    borderOverlayKeys: source.borderOverlayKeys,
    cellSourceProvider,
    clipboardModel: source.clipboardModel,
    fillModel: source.fillModel,
    headerSelection: source.headerSelection,
    refHighlightModel: source.refHighlightModel,
    tableModel: source.tableModel,
  };
}
