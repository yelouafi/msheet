import {
  type GridFrameSnapshotHeaders,
  type GridFrameSnapshotOverlays,
  type GridFrameSnapshotTables,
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

export type GridFrameOverlaySource = GridFrameSnapshotOverlays;

export type GridFrameHeaderSource = GridFrameSnapshotHeaders;

export type GridFrameTableSource = GridFrameSnapshotTables;

export interface GridFrameSource {
  cells: GridFrameCellsSource;
  headers: GridFrameHeaderSource;
  overlays: GridFrameOverlaySource;
  tables: GridFrameTableSource;
}
