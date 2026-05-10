import {
  type GridLayoutMetrics,
  type GridWindow,
} from "./spreadsheet-ui-layout";
import {
  buildCanvasCellModelsForWindow,
  createCanvasCellModelSource,
  getCanvasCellWrapStyle,
  type CanvasCell,
} from "@msheet/renderer";
import {
  createCellDisplayResolver,
  EMPTY_CELL_DISPLAY,
  getCellDisplayTextColor,
  type CellReadModel,
  type RectBounds,
  type SpreadsheetTable,
} from "./spreadsheet-ui-session";
import {
  getCellTextAlign,
} from "./cell-text-layout";
import { getOverflowTextClipRect } from "./overflow-clip";
import type {
  SheetCanvasCellReader,
  SheetCanvasDisplaySettings,
} from "./use-sheet-canvas-store-bridge";

export function buildCanvasCells(
  layout: GridLayoutMetrics,
  window: GridWindow,
  displaySettings: SheetCanvasDisplaySettings,
  cellReader: SheetCanvasCellReader,
  tables: readonly SpreadsheetTable[] = [],
  includeBounds: (bounds: RectBounds) => boolean = () => true,
): CanvasCell[] {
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

  return buildCanvasCellModelsForWindow<CellReadModel>({
    createSource: (model, rect) => {
      const { bounds, cell } = model;
      const display = model.isEditing
        ? EMPTY_CELL_DISPLAY
        : resolveDisplay(cell);

      return createCanvasCellModelSource({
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
          getCanvasCellWrapStyle(cell),
          resolveDisplay,
          resolveCellReadModel,
        ),
        textColorOverride: getCellDisplayTextColor(cell, display, "") || null,
      });
    },
    getReadModels: (bounds) => cellReader.getCellReadModels(bounds, { context: readContext }),
    includeBounds,
    layout,
    tables,
    window,
  });
}
