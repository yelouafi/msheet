import {
  type BorderOverlayKeys,
  type GridFrameClipboardModel,
  type GridFrameFillModel,
  type GridFrameModel,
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
