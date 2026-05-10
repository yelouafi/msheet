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
  const readContext = cellReader.createReadContext();
  const resolveDisplay = createCellDisplayResolver(
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  );
  const resolveCellReadModel = (row: number, col: number) =>
    cellReader.getCellReadModel(row, col, { context: readContext });

  return {
    createSource: (model, rect) => {
      const { bounds, cell } = model;
      const display = model.isEditing
        ? EMPTY_CELL_DISPLAY
        : resolveDisplay(cell);

      return gridRenderController.createCanvasCellModelSource({
        bounds,
        cell,
        displayText: display.text,
        isActive: model.isActive,
        isEditing: model.isEditing,
        isSelected: model.isSelected,
        rect,
        textAlign: getCellTextAlign(cell),
        textClipRect: getOverflowTextClipRect(
          layout,
          bounds,
          rect,
          cell,
          gridRenderController.getCanvasCellWrapStyle(cell),
          resolveDisplay,
          resolveCellReadModel,
        ),
        textColorOverride: getCellDisplayTextColor(cell, display, "") || null,
      });
    },
    getReadModels: (bounds) =>
      cellReader.getCellReadModels(bounds, { context: readContext }),
  };
}
