import {
  createGridFrameModel,
  parseBorderOverlayState,
  type BorderOverlayKeys,
  type GridFrameClipboardModel,
  type GridFrameFillModel,
  type GridFrameModel,
  type GridFrameReferenceHighlightModel,
  type GridFrameTableResizeModel,
  type HeaderSelectionState,
  type TableResizePreview,
} from "@msheet/renderer";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type {
  GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type {
  AutofillPlan,
  CellCoord,
  CellReadContext,
  CellReadModel,
  CellReadOptions,
  RectBounds,
  SpreadsheetSettings,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";
import { createSheetCanvasCellSourceProvider } from "./sheet-canvas-cell-model";
import { getCanvasTableRegions } from "./sheet-canvas-table-style";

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
  activeCell: CellCoord;
  borderOverlayKeys: BorderOverlayKeys;
  cellReader: GridFrameCellReader;
  clipboardModel: GridFrameClipboardModel;
  displaySettings: GridFrameDisplaySettings;
  fillModel: GridFrameFillModel;
  headerSelection: HeaderSelectionState;
  refHighlightModel: GridFrameReferenceHighlightModel;
  renderKey: string;
  tableResizeModel: GridFrameTableResizeModel;
  tables: readonly SpreadsheetTable[];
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
  const tableRegions = getCanvasTableRegions(source.tables, source.activeCell);
  const cellSourceProvider = createSheetCanvasCellSourceProvider(
    layout,
    source.displaySettings,
    source.cellReader,
  );
  return createGridFrameModel({
    borderState: parseBorderOverlayState(source.borderOverlayKeys),
    cellModel: {
      includeBounds: (bounds, pane) => isBoundsInPane(bounds, pane, freeze),
      sourceProvider: cellSourceProvider,
      tables: source.tables,
    },
    headerSelection: source.headerSelection,
    layout,
    clipboardModel: source.clipboardModel,
    fillModel: source.fillModel,
    previewBounds: fillPreview?.expanded ?? null,
    refHighlightModel: source.refHighlightModel,
    renderTransaction,
    tableResizeModel: source.tableResizeModel,
    tableResizePreview,
    tableRegions,
    visibleWindow,
  });
}

function isBoundsInPane(
  bounds: RectBounds,
  pane: { frozenColumns: boolean; frozenRows: boolean },
  freeze: FreezePaneMetrics,
): boolean {
  const inFrozenRows = bounds.topLeft.row < freeze.frozenRows;
  const inFrozenColumns = bounds.topLeft.col < freeze.frozenColumns;

  return pane.frozenRows === inFrozenRows && pane.frozenColumns === inFrozenColumns;
}
