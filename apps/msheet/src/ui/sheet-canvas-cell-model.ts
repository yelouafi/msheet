import {
  getBoundsLayoutRect,
  gridWindowToBounds,
  type GridLayoutMetrics,
  type GridWindow,
} from "./spreadsheet-ui-layout";
import {
  createCellDisplayResolver,
  EMPTY_CELL_DISPLAY,
  getCellDisplayTextColor,
  type CellFormatDataBar,
  type CellWrapStyle,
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
  type CellVerticalAlign,
} from "./cell-text-layout";
import { getCellBackgroundColor, getOverflowTextClipRect } from "./overflow-clip";
import type {
  SheetCanvasCellReader,
  SheetCanvasDisplaySettings,
} from "./use-sheet-canvas-store-bridge";
import { getCanvasTableCellStyle } from "./sheet-canvas-table-style";

export interface CanvasCell {
  bounds: RectBounds;
  rect: {
    left: number;
    top: number;
    width: number;
    height: number;
  };
  backgroundColor: string | null;
  backgroundPaintLayer: "under-grid" | "over-grid";
  dataBar?: CellFormatDataBar;
  displayValue: string;
  textColor: string;
  textAlign: "left" | "center" | "right";
  verticalAlign: CellVerticalAlign;
  wrapStyle: CellWrapStyle;
  textClipRect: {
    left: number;
    width: number;
  };
  font: string;
  fontSize: number;
  lineHeight: number;
  underline: boolean;
  strikethrough: boolean;
}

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
  const cells: CanvasCell[] = [];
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
    const tableStyle = getCanvasTableCellStyle(tables, model.bounds.topLeft);
    const hiddenByTable = !!tableStyle?.hidden;
    const explicitBackgroundColor = hiddenByTable ? null : cell?.format?.bgColor ?? null;
    const selectionBackgroundColor = tableStyle && !hiddenByTable
      ? null
      : getCellBackgroundColor(cell, model.isActive, model.isSelected);
    const backgroundColor =
      explicitBackgroundColor
      ?? (hiddenByTable ? null : tableStyle?.backgroundColor)
      ?? selectionBackgroundColor
      ?? null;

    const display = model.isEditing || hiddenByTable
      ? EMPTY_CELL_DISPLAY
      : resolveDisplay(cell);

    cells.push({
      bounds,
      rect,
      backgroundColor,
      backgroundPaintLayer: model.isActive || !!explicitBackgroundColor
        ? "over-grid"
        : "under-grid",
      ...(cell?.format?.dataBar && !hiddenByTable ? { dataBar: cell.format.dataBar } : {}),
      displayValue: hiddenByTable || cell?.format?.dataBar?.showValue === false ? "" : display.text,
      textColor: hiddenByTable
        ? "#000"
        : getCellDisplayTextColor(cell, display, tableStyle?.textColor ?? "#000"),
      textAlign: getCellTextAlign(cell),
      verticalAlign: getCellVerticalAlign(cell),
      wrapStyle,
      textClipRect: getOverflowTextClipRect(
        layout,
        bounds,
        rect,
        cell,
        wrapStyle,
        resolveDisplay,
        resolveCellReadModel,
      ),
      font: getCanvasCellFont(hiddenByTable ? undefined : cell, !!tableStyle?.bold),
      fontSize: getCellTextSize(cell),
      lineHeight: getCellLineHeight(cell),
      underline: textDecorations.underline,
      strikethrough: textDecorations.strikethrough,
    });
  }

  return cells;
}
