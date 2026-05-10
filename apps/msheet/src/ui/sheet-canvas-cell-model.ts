import {
  getBoundsLayoutRect,
  gridWindowToBounds,
  type GridLayoutMetrics,
  type GridWindow,
} from "./spreadsheet-ui-layout";
import {
  buildCanvasCellModels,
  type CanvasCell,
  type CanvasCellModelSource,
} from "@msheet/renderer";
import {
  createCellDisplayResolver,
  EMPTY_CELL_DISPLAY,
  getCellDisplayTextColor,
  type RectBounds,
  type SpreadsheetTable,
} from "./spreadsheet-ui-session";
import {
  getCanvasCellFont,
  getCellLineHeight,
  getCellTextSize,
  getCellTextAlign,
  getCellTextDecorations,
  getCellVerticalAlign,
  getCellWrapStyle,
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
  const visibleBounds = gridWindowToBounds(window);
  const readContext = cellReader.createReadContext();
  const readModels = cellReader.getCellReadModels(visibleBounds, { context: readContext });
  const sources: CanvasCellModelSource[] = [];
  const resolveDisplay = createCellDisplayResolver(
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  );
  const resolveCellReadModel = (row: number, col: number) =>
    cellReader.getCellReadModel(row, col, { context: readContext });

  for (const model of readModels) {
    const { bounds, cell } = model;
    if (!includeBounds(bounds)) continue;
    const rect = getBoundsLayoutRect(layout, bounds);
    if (!rect || rect.width <= 0 || rect.height <= 0) continue;

    const wrapStyle = getCellWrapStyle(cell);
    const textDecorations = getCellTextDecorations(cell);
    const display = model.isEditing
      ? EMPTY_CELL_DISPLAY
      : resolveDisplay(cell);

    sources.push({
      bounds,
      dataBar: cell?.format?.dataBar,
      displayText: display.text,
      explicitBackgroundColor: cell?.format?.bgColor ?? null,
      font: getCanvasCellFont(cell),
      fontSize: getCellTextSize(cell),
      forcedBoldFont: getCanvasCellFont(cell, true),
      hiddenFont: getCanvasCellFont(undefined),
      isActive: model.isActive,
      isEditing: model.isEditing,
      isSelected: model.isSelected,
      lineHeight: getCellLineHeight(cell),
      rect,
      strikethrough: textDecorations.strikethrough,
      textAlign: getCellTextAlign(cell),
      textClipRect: getOverflowTextClipRect(
        layout,
        bounds,
        rect,
        cell,
        wrapStyle,
        resolveDisplay,
        resolveCellReadModel,
      ),
      textColorOverride: getCellDisplayTextColor(cell, display, "") || null,
      underline: textDecorations.underline,
      verticalAlign: getCellVerticalAlign(cell),
      wrapStyle,
    });
  }

  return buildCanvasCellModels({
    sources,
    tables,
  });
}
