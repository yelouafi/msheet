import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  type CellData,
  type CellDisplayResolver,
  type CellReadContext,
  type CellReadModel,
  type CellReadOptions,
  type CellWrapStyle,
} from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridResizeAxis } from "./grid-resize-types";
import {
  CELL_PADDING_X,
  CELL_PADDING_Y,
  getCellFontFamily,
  getCellFontStyle,
  getCellFontWeight,
  getCellLineHeight,
  getCellOverflowWrap,
  getCellTextAlign,
  getCellTextDecorationLine,
  getCellTextSize,
  getCellVerticalAlign,
  getCellWhiteSpace,
  getCellWrapStyle,
} from "./cell-text-layout";
import {
  MIN_COL_WIDTH,
  clampGridResizeSize,
  createAutoExpandedRowKey,
} from "./grid-resize-model";

interface MeasuredSize {
  width: number;
  height: number;
}

interface MeasureCellTextOptions {
  availableTextWidth?: number | null;
  wrapStyle?: CellWrapStyle;
}

export interface GridResizeCellReader {
  createReadContext: () => CellReadContext;
  getCellReadModel: (
    row: number,
    col: number,
    options?: CellReadOptions,
  ) => CellReadModel;
}

interface GetGridAutoFitSizeOptions {
  axis: GridResizeAxis;
  index: number;
  cellReader: GridResizeCellReader;
  layout: GridLayoutMetrics;
  rows: number;
  cols: number;
  hasActiveSheet: boolean;
  resolveMeasuredDisplay: CellDisplayResolver;
}

interface RecomputeAutoExpandedRowHeightsOptions {
  sheetId: string;
  cellReader: GridResizeCellReader;
  layout: GridLayoutMetrics;
  rows: number;
  cols: number;
  rowHeights: Record<number, number>;
  autoExpandedRowBaseHeights: Map<string, number>;
  resolveMeasuredDisplay: CellDisplayResolver;
  setRowHeight: (row: number, height: number) => void;
}

function getRenderedCellWidth(
  cellReader: GridResizeCellReader,
  layout: GridLayoutMetrics,
  row: number,
  col: number,
  context: CellReadContext,
): number {
  const bounds = cellReader.getCellReadModel(row, col, { context }).bounds;
  const left = layout.columnBoundaries[bounds.topLeft.col] ?? 0;
  const right = layout.columnBoundaries[bounds.bottomRight.col + 1] ?? left + DEFAULT_COL_WIDTH;
  return Math.max(0, right - left);
}

function measureCellTextSize(
  cell: CellData | undefined,
  text: string,
  options: MeasureCellTextOptions = {},
): MeasuredSize | null {
  const measurement = document.createElement("div");
  measurement.dataset.autofitMeasure = "true";
  const align = getCellTextAlign(cell);
  const verticalAlign = getCellVerticalAlign(cell);
  const wrapStyle = options.wrapStyle ?? getCellWrapStyle(cell);
  const availableTextWidth = options.availableTextWidth ?? null;
  const shouldWrap = wrapStyle === "wrap" && availableTextWidth !== null;
  measurement.dataset.wrapStyle = wrapStyle;
  if (availableTextWidth !== null) {
    measurement.dataset.availableWidth = String(availableTextWidth);
  }
  measurement.style.justifyContent =
    align === "center" ? "center" : align === "right" ? "flex-end" : "flex-start";
  measurement.style.fontFamily = getCellFontFamily(cell);
  measurement.style.fontSize = `${getCellTextSize(cell)}px`;
  measurement.style.lineHeight = `${getCellLineHeight(cell)}px`;
  measurement.style.fontWeight = `${getCellFontWeight(cell)}`;
  measurement.style.fontStyle = getCellFontStyle(cell);
  measurement.style.textDecorationLine = getCellTextDecorationLine(cell);
  measurement.style.color = cell?.format?.textColor ?? "inherit";
  measurement.style.backgroundColor = cell?.format?.bgColor ?? "white";
  measurement.style.position = "fixed";
  measurement.style.left = "-99999px";
  measurement.style.top = "0";
  measurement.style.width = shouldWrap ? `${Math.max(0, availableTextWidth)}px` : "max-content";
  measurement.style.minWidth = "0";
  measurement.style.maxWidth = shouldWrap ? `${Math.max(0, availableTextWidth)}px` : "none";
  measurement.style.height = "auto";
  measurement.style.minHeight = "0";
  measurement.style.maxHeight = "none";
  measurement.style.overflow = "visible";
  measurement.style.visibility = "hidden";
  measurement.style.pointerEvents = "none";
  measurement.style.boxShadow = "none";
  measurement.style.display = "inline-flex";
  measurement.style.flex = "none";
  measurement.style.alignItems =
    verticalAlign === "top" ? "flex-start" : verticalAlign === "bottom" ? "flex-end" : "center";
  measurement.style.paddingLeft = `${CELL_PADDING_X}px`;
  measurement.style.paddingRight = `${CELL_PADDING_X}px`;
  measurement.style.paddingTop = `${CELL_PADDING_Y}px`;
  measurement.style.paddingBottom = `${CELL_PADDING_Y}px`;

  const inner = document.createElement("div");
  inner.style.width = shouldWrap ? "100%" : "max-content";
  inner.style.whiteSpace = getCellWhiteSpace(wrapStyle);
  inner.style.overflowWrap = getCellOverflowWrap(wrapStyle);
  inner.style.lineHeight = `${getCellLineHeight(cell)}px`;
  inner.style.textAlign = align;
  inner.textContent = text;
  measurement.appendChild(inner);

  document.body.appendChild(measurement);
  const rect = measurement.getBoundingClientRect();
  measurement.remove();

  return {
    width: Math.ceil(rect.width),
    height: Math.ceil(rect.height),
  };
}

export function getGridAutoFitSize({
  axis,
  index,
  cellReader,
  layout,
  rows,
  cols,
  hasActiveSheet,
  resolveMeasuredDisplay,
}: GetGridAutoFitSizeOptions): number {
  if (!hasActiveSheet) {
    return axis === "column" ? DEFAULT_COL_WIDTH : DEFAULT_ROW_HEIGHT;
  }

  const readContext = cellReader.createReadContext();
  const fallback = axis === "column" ? DEFAULT_COL_WIDTH : DEFAULT_ROW_HEIGHT;
  const limit = axis === "column" ? rows : cols;
  let maxSize = axis === "column" ? MIN_COL_WIDTH : fallback;
  let measuredContent = false;

  for (let offset = 0; offset < limit; offset++) {
    const row = axis === "column" ? offset : index;
    const col = axis === "column" ? index : offset;
    const model = cellReader.getCellReadModel(row, col, { context: readContext });

    if (model.isCovered) continue;

    const span = axis === "column"
      ? model.bounds.bottomRight.col - model.bounds.topLeft.col + 1
      : model.bounds.bottomRight.row - model.bounds.topLeft.row + 1;
    if (span > 1) continue;

    const cell = model.cell;
    const text = resolveMeasuredDisplay(cell).text;
    if (text === "") continue;

    const wrapStyle = getCellWrapStyle(cell);
    const availableTextWidth = Math.max(
      0,
      getRenderedCellWidth(
        cellReader,
        layout,
        model.anchor.row,
        model.anchor.col,
        readContext,
      ) - (CELL_PADDING_X * 2),
    );
    const naturalSize = measureCellTextSize(cell, text, axis === "column"
      ? { wrapStyle: "overflow" }
      : { availableTextWidth, wrapStyle });
    if (!naturalSize) continue;

    measuredContent = true;
    maxSize = Math.max(maxSize, axis === "column" ? naturalSize.width : naturalSize.height);
  }

  return clampGridResizeSize(axis, measuredContent ? maxSize : fallback);
}

export function recomputeAutoExpandedRowHeights({
  sheetId,
  cellReader,
  layout,
  rows,
  cols,
  rowHeights,
  autoExpandedRowBaseHeights,
  resolveMeasuredDisplay,
  setRowHeight,
}: RecomputeAutoExpandedRowHeightsOptions): void {
  const readContext = cellReader.createReadContext();

  for (let row = 0; row < rows; row++) {
    const key = createAutoExpandedRowKey(sheetId, row);
    const baseHeight =
      autoExpandedRowBaseHeights.get(key)
      ?? rowHeights[row]
      ?? DEFAULT_ROW_HEIGHT;

    let nextHeight = baseHeight;

    for (let col = 0; col < cols; col++) {
      const model = cellReader.getCellReadModel(row, col, { context: readContext });
      if (model.isCovered) continue;
      if (model.bounds.bottomRight.row > model.bounds.topLeft.row) continue;

      const cell = model.cell;
      const text = resolveMeasuredDisplay(cell).text;
      if (text === "") continue;

      const wrapStyle = getCellWrapStyle(cell);
      if (wrapStyle !== "wrap") {
        const lineHeight = getCellLineHeight(cell);
        const lineCount = Math.max(1, text.split(/\r?\n/).length);
        const minSingleLineHeight = lineHeight + (CELL_PADDING_Y * 2);
        const requiredHeight = Math.max(
          baseHeight + ((lineCount - 1) * lineHeight),
          minSingleLineHeight,
        );
        nextHeight = Math.max(nextHeight, requiredHeight);
        continue;
      }

      const availableTextWidth = Math.max(
        0,
        getRenderedCellWidth(
          cellReader,
          layout,
          model.anchor.row,
          model.anchor.col,
          readContext,
        ) - (CELL_PADDING_X * 2),
      );
      const measuredSize = measureCellTextSize(cell, text, {
        availableTextWidth,
        wrapStyle,
      });
      if (!measuredSize) continue;
      nextHeight = Math.max(nextHeight, measuredSize.height);
    }

    if (nextHeight > baseHeight) {
      autoExpandedRowBaseHeights.set(key, baseHeight);
      if ((rowHeights[row] ?? DEFAULT_ROW_HEIGHT) !== nextHeight) {
        setRowHeight(row, nextHeight);
      }
      continue;
    }

    autoExpandedRowBaseHeights.delete(key);
    if ((rowHeights[row] ?? DEFAULT_ROW_HEIGHT) !== baseHeight) {
      setRowHeight(row, baseHeight);
    }
  }
}
