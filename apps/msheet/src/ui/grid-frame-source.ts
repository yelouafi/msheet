import {
  type GridRendererSnapshotHeaders,
  type GridRendererSnapshotOverlays,
  type GridRendererSnapshotTables,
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

export type GridFrameOverlaySource = GridRendererSnapshotOverlays;

export type GridFrameHeaderSource = GridRendererSnapshotHeaders;

export type GridFrameTableSource = GridRendererSnapshotTables;

export interface GridFrameSource {
  cells: GridFrameCellsSource;
  headers: GridFrameHeaderSource;
  overlays: GridFrameOverlaySource;
  tables: GridFrameTableSource;
}
