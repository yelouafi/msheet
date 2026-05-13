import { getCellTextAlign } from "./cell-text-layout";
import { gridRenderController } from "./grid-render-controller";
import { getOverflowTextClipRect } from "./overflow-clip";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import {
  createCellDisplayResolver,
  EMPTY_CELL_DISPLAY,
  getCellDisplayTextColor,
  type CellReadContext,
  type CellReadModel,
  type CellReadOptions,
  type RectBounds,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import type { GridRendererCellSource } from "./spreadsheet-ui-renderer";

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

export function createGridRendererCellSource(
  layout: GridLayoutMetrics,
  cells: GridRendererCellsSource,
): GridRendererCellSource<CellReadModel, CellReadContext> {
  const {
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    locale,
    thousandsSeparator,
  } = cells.displaySettings;
  const resolveDisplay = createCellDisplayResolver(
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  );
  const resolveModelDisplay = (model: CellReadModel) =>
    model.isEditing ? EMPTY_CELL_DISPLAY : resolveDisplay(model.cell);

  return {
    reader: cells.reader,
    resolveDisplayText: (model) => resolveModelDisplay(model).text,
    resolveTextAlign: (model) => getCellTextAlign(model.cell),
    resolveTextClipRect: ({ model, rect, resolveCellReadModel }) =>
      getOverflowTextClipRect(
        layout,
        model.bounds,
        rect,
        model.cell,
        gridRenderController.getCanvasCellWrapStyle(model.cell),
        resolveDisplay,
        resolveCellReadModel,
      ),
    resolveTextColorOverride: (model) =>
      getCellDisplayTextColor(model.cell, resolveModelDisplay(model), "") || null,
  };
}
