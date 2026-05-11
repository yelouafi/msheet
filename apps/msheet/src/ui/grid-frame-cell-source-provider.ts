import { getCellTextAlign } from "./cell-text-layout";
import { getOverflowTextClipRect } from "./overflow-clip";
import { gridRenderController } from "./grid-render-controller";
import type { GridFrameCellsSource } from "./grid-frame-source";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import {
  createCellDisplayResolver,
  EMPTY_CELL_DISPLAY,
  getCellDisplayTextColor,
  type CellReadModel,
} from "./spreadsheet-ui-session";
import type { CanvasCellSourceProvider } from "./spreadsheet-ui-renderer";

export function createGridFrameCellSourceProvider(
  layout: GridLayoutMetrics,
  cells: GridFrameCellsSource,
): CanvasCellSourceProvider<CellReadModel> {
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

  return gridRenderController.createCanvasCellSourceProvider({
    layout,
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
  });
}
