import {
  type GridLayoutMetrics,
} from "./spreadsheet-ui-layout";
import { gridRenderController } from "./grid-render-controller";
import type { CanvasCellSourceProvider } from "./spreadsheet-ui-renderer";
import {
  createCellDisplayResolver,
  EMPTY_CELL_DISPLAY,
  getCellDisplayTextColor,
  type CellReadModel,
} from "./spreadsheet-ui-session";
import {
  getCellTextAlign,
} from "./cell-text-layout";
import { getOverflowTextClipRect } from "./overflow-clip";
import type {
  SheetCanvasCellReader,
  SheetCanvasDisplaySettings,
} from "./use-sheet-canvas-store-bridge";

export function createSheetCanvasCellSourceProvider(
  layout: GridLayoutMetrics,
  displaySettings: SheetCanvasDisplaySettings,
  cellReader: SheetCanvasCellReader,
): CanvasCellSourceProvider<CellReadModel> {
  const {
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    locale,
    thousandsSeparator,
  } = displaySettings;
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
    reader: cellReader,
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
