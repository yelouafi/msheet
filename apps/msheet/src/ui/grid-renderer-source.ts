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

export interface GridRendererCellReader {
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

export type GridRendererDisplaySettings = Pick<
  SpreadsheetSettings,
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export interface GridRendererCellsSource {
  displaySettings: GridRendererDisplaySettings;
  reader: GridRendererCellReader;
  renderKey: string;
}

export type GridRendererOverlaySource = GridRendererSnapshotOverlays;

export type GridRendererHeaderSource = GridRendererSnapshotHeaders;

export type GridRendererTableSource = GridRendererSnapshotTables;

export interface GridRendererSource {
  cells: GridRendererCellsSource;
  headers: GridRendererHeaderSource;
  overlays: GridRendererOverlaySource;
  tables: GridRendererTableSource;
}
