import {
  type BorderOverlayKeys,
  type GridFrameClipboardModel,
  type GridFrameFillModel,
  type GridFrameReferenceHighlightModel,
  type GridFrameTableModel,
  type HeaderSelectionState,
} from "./spreadsheet-ui-renderer";
import type {
  CellReadContext,
  CellReadModel,
  CellReadOptions,
  RectBounds,
  SpreadsheetSettings,
} from "./spreadsheet-ui-session";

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

export interface GridFrameCellsSource {
  displaySettings: GridFrameDisplaySettings;
  reader: GridFrameCellReader;
  renderKey: string;
}

export interface GridFrameOverlaySource {
  borderKeys: BorderOverlayKeys;
  clipboard: GridFrameClipboardModel;
  fill: GridFrameFillModel;
  referenceHighlights: GridFrameReferenceHighlightModel;
}

export interface GridFrameHeaderSource {
  selection: HeaderSelectionState;
}

export interface GridFrameTableSource {
  model: GridFrameTableModel;
}

export interface GridFrameSource {
  cells: GridFrameCellsSource;
  headers: GridFrameHeaderSource;
  overlays: GridFrameOverlaySource;
  tables: GridFrameTableSource;
}
