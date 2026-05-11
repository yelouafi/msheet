import {
  type BorderOverlayKeys,
  type GridFrameClipboardModel,
  type GridFrameFillModel,
  type GridFrameModel,
  type GridFrameReferenceHighlightModel,
  type GridFrameSnapshotSource as RendererGridFrameSnapshotSource,
  type GridFrameTableModel,
  type HeaderSelectionState,
  type TableResizePreview,
} from "./spreadsheet-ui-renderer";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { gridRenderController } from "./grid-render-controller";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type {
  AutofillPlan,
  CellReadContext,
  CellReadModel,
  CellReadOptions,
  RectBounds,
  SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { createSheetCanvasCellSourceProvider } from "./sheet-canvas-cell-model";

export interface GridFrameCellReader {
  createReadContext: () => CellReadContext;
  getCellReadModel: (
    row: number,
    col: number,
    options?: CellReadOptions,
  ) => CellReadModel;
  getCellReadModels: (
    bounds: RectBounds,
    options?: CellReadOptions,
  ) => CellReadModel[];
}

export type GridFrameDisplaySettings = Pick<
  SpreadsheetSettings,
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export interface GridFrameSourceSnapshot {
  borderOverlayKeys: BorderOverlayKeys;
  cellReader: GridFrameCellReader;
  clipboardModel: GridFrameClipboardModel;
  displaySettings: GridFrameDisplaySettings;
  fillModel: GridFrameFillModel;
  headerSelection: HeaderSelectionState;
  refHighlightModel: GridFrameReferenceHighlightModel;
  renderKey: string;
  tableModel: GridFrameTableModel;
}

export type GridFrameSnapshot = GridFrameModel;

export interface CreateGridFrameSnapshotInput {
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSourceSnapshot;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function createGridFrameSnapshot({
  fillPreview,
  freeze,
  layout,
  renderTransaction,
  source,
  tableResizePreview,
  visibleWindow,
}: CreateGridFrameSnapshotInput): GridFrameSnapshot {
  const cellSourceProvider = createSheetCanvasCellSourceProvider(
    layout,
    source.displaySettings,
    source.cellReader,
  );
  const rendererSource: RendererGridFrameSnapshotSource<CellReadModel> = {
    borderOverlayKeys: source.borderOverlayKeys,
    cellSourceProvider,
    clipboardModel: source.clipboardModel,
    fillModel: source.fillModel,
    headerSelection: source.headerSelection,
    refHighlightModel: source.refHighlightModel,
    tableModel: source.tableModel,
  };

  return gridRenderController.createFrameSnapshot({
    freeze,
    layout,
    previewBounds: fillPreview?.expanded ?? null,
    renderTransaction,
    source: rendererSource,
    tableResizePreview,
    visibleWindow,
  });
}
