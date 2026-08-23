import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
} from "@msheet/core/spreadsheet-defaults";
import { parseKey } from "@msheet/core/cell-address";
import type {
  CellCoord,
  CellWrapStyle,
} from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  MIN_COL_WIDTH,
  clampGridResizeSize,
  createAutoExpandedRowKey,
  type GridResizeAxis,
} from "./grid-resize-model";
import {
  createGridRendererCellsSourceFromSession,
  type GridRendererSessionWithCells,
} from "./grid-renderer-session";
import {
  createGridRendererCellSource,
} from "./grid-renderer-cell-source";
import type { GridRendererCellSource } from "./grid-renderer-input";
import type {
  CanvasCellSourceReadModel,
} from "./sheet-canvas-cell-model";
import {
  getCanvasCellFontFamily,
  getCanvasCellFontStyle,
  getCanvasCellFontWeight,
  getCanvasCellLineHeight,
  getCanvasCellTextDecorationLine,
  getCanvasCellTextSize,
  getCanvasCellVerticalAlign,
  getCanvasCellWrapStyle,
} from "./sheet-canvas-cell-style";
import {
  SHEET_CELL_PADDING_X,
  SHEET_CELL_PADDING_Y,
  SHEET_CELL_INDENT_WIDTH,
} from "./sheet-canvas-types";
import type { GridReadCell } from "./grid-read-types";

export interface GridResizeMeasuredSize {
  height: number;
  width: number;
}

export interface GridResizeMeasureCellTextInput {
  availableTextWidth?: number | null;
  cell: GridReadCell | undefined;
  text: string;
  wrapStyle?: CellWrapStyle;
}

export interface GridResizeMeasurementHost {
  measureCellText: (
    input: GridResizeMeasureCellTextInput,
  ) => GridResizeMeasuredSize | null;
}

export interface GetGridAutoFitSizeFromSessionOptions<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  axis: GridResizeAxis;
  cols: number;
  index: number;
  layout: GridLayoutMetrics;
  measurementHost: GridResizeMeasurementHost;
  rows: number;
  session: GridRendererSessionWithCells<TReadModel, TReadContext>;
}

export interface RecomputeAutoExpandedRowHeightsFromSessionOptions<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  autoExpandedRowBaseHeights: Map<string, number>;
  cols: number;
  layout: GridLayoutMetrics;
  measurementHost: GridResizeMeasurementHost;
  rows: number;
  session: GridRendererSessionWithCells<TReadModel, TReadContext>;
}

interface GridResizeMeasurementDocumentHost {
  body: {
    appendChild: (element: GridResizeMeasurementElement) => void;
  };
  createElement: (tagName: string) => GridResizeMeasurementElement;
}

interface GridResizeMeasurementElement {
  appendChild: (element: GridResizeMeasurementElement) => void;
  dataset: Record<string, string | undefined>;
  getBoundingClientRect: () => GridResizeMeasurementRect;
  remove: () => void;
  style: Record<string, string>;
  textContent: string | null;
}

interface GridResizeMeasurementRect {
  height: number;
  width: number;
}

export function createGridResizeDomMeasurementHost(
  documentTarget: unknown,
): GridResizeMeasurementHost | null {
  const documentHost = getGridResizeMeasurementDocumentHost(documentTarget);
  if (!documentHost) return null;

  return {
    measureCellText: (input) =>
      measureCellTextSize(documentHost, input),
  };
}

export function getGridAutoFitSizeFromSession<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>({
  axis,
  cols,
  index,
  layout,
  measurementHost,
  rows,
  session,
}: GetGridAutoFitSizeFromSessionOptions<TReadModel, TReadContext>): number {
  const { activeSheetId } = session.getState();
  if (!session.grid.getDocumentState().sheets[activeSheetId]) {
    return axis === "column" ? DEFAULT_COL_WIDTH : DEFAULT_ROW_HEIGHT;
  }

  const cellSource = createGridRendererCellSource(
    layout,
    createGridRendererCellsSourceFromSession(session),
  );
  const readContext = cellSource.reader.createReadContext();
  const fallback = axis === "column" ? DEFAULT_COL_WIDTH : DEFAULT_ROW_HEIGHT;
  const limit = axis === "column" ? rows : cols;
  let maxSize = axis === "column" ? MIN_COL_WIDTH : fallback;
  let measuredContent = false;

  for (let offset = 0; offset < limit; offset++) {
    const row = axis === "column" ? offset : index;
    const col = axis === "column" ? index : offset;
    const model = cellSource.reader.getCellReadModel(row, col, {
      context: readContext,
    });

    if (isCoveredCellReadModel(model)) continue;

    const span = axis === "column"
      ? model.bounds.bottomRight.col - model.bounds.topLeft.col + 1
      : model.bounds.bottomRight.row - model.bounds.topLeft.row + 1;
    if (span > 1) continue;

    const text = cellSource.resolveDisplayText(model);
    if (text === "") continue;

    const availableTextWidth = Math.max(
      0,
      getRenderedCellWidth(
        cellSource,
        layout,
        getCellReadModelAnchor(model).row,
        getCellReadModelAnchor(model).col,
        readContext,
      ) - (SHEET_CELL_PADDING_X * 2),
    );
    const naturalSize = measurementHost.measureCellText({
      availableTextWidth,
      cell: model.cell,
      text,
      wrapStyle: axis === "column"
        ? "overflow"
        : getCanvasCellWrapStyle(model.cell),
    });
    if (!naturalSize) continue;

    measuredContent = true;
    maxSize = Math.max(
      maxSize,
      axis === "column" ? naturalSize.width : naturalSize.height,
    );
  }

  return clampGridResizeSize(axis, measuredContent ? maxSize : fallback);
}

export function recomputeAutoExpandedRowHeightsFromSession<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>({
  autoExpandedRowBaseHeights,
  cols,
  layout,
  measurementHost,
  rows,
  session,
}: RecomputeAutoExpandedRowHeightsFromSessionOptions<TReadModel, TReadContext>): boolean {
  const { activeSheetId } = session.getState();
  const sheet = session.grid.getDocumentState().sheets[activeSheetId];
  const rowHeights = sheet?.rowHeights;
  if (!rowHeights) return false;

  const candidateColumnsByRow = new Map<number, Set<number>>();
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (cell.input === "" && cell.value === null) continue;
    if (!cellMayAffectAutoExpandedRowHeight(cell)) continue;
    const { col, row } = parseKey(key);
    if (row < 0 || row >= rows || col < 0 || col >= cols) continue;
    const columns = candidateColumnsByRow.get(row) ?? new Set<number>();
    columns.add(col);
    candidateColumnsByRow.set(row, columns);
  }

  const autoExpandedRowPrefix = `${activeSheetId}:`;
  for (const key of autoExpandedRowBaseHeights.keys()) {
    if (!key.startsWith(autoExpandedRowPrefix)) continue;
    const row = Number(key.slice(autoExpandedRowPrefix.length));
    if (!Number.isInteger(row) || row < 0 || row >= rows) continue;
    if (!candidateColumnsByRow.has(row)) {
      candidateColumnsByRow.set(row, new Set());
    }
  }

  if (candidateColumnsByRow.size === 0) return false;

  const cellSource = createGridRendererCellSource(
    layout,
    createGridRendererCellsSourceFromSession(session),
  );
  const readContext = cellSource.reader.createReadContext();
  let changed = false;

  for (const [row, candidateColumns] of candidateColumnsByRow) {
    const key = createAutoExpandedRowKey(activeSheetId, row);
    const baseHeight =
      autoExpandedRowBaseHeights.get(key)
      ?? rowHeights[row]
      ?? DEFAULT_ROW_HEIGHT;

    let nextHeight = baseHeight;

    for (const col of candidateColumns) {
      const model = cellSource.reader.getCellReadModel(row, col, {
        context: readContext,
      });
      if (isCoveredCellReadModel(model)) continue;
      if (model.bounds.bottomRight.row > model.bounds.topLeft.row) continue;

      const text = cellSource.resolveDisplayText(model);
      if (text === "") continue;

      const wrapStyle = getCanvasCellWrapStyle(model.cell);
      if (wrapStyle !== "wrap") {
        const lineHeight = getCanvasCellLineHeight(model.cell);
        const lineCount = Math.max(1, text.split(/\r?\n/).length);
        const minSingleLineHeight = lineHeight + (SHEET_CELL_PADDING_Y * 2);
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
          cellSource,
          layout,
          getCellReadModelAnchor(model).row,
          getCellReadModelAnchor(model).col,
          readContext,
        ) - (SHEET_CELL_PADDING_X * 2),
      );
      const measuredSize = measurementHost.measureCellText({
        availableTextWidth,
        cell: model.cell,
        text,
        wrapStyle,
      });
      if (!measuredSize) continue;

      nextHeight = Math.max(nextHeight, measuredSize.height);
    }

    const currentHeight = rowHeights[row] ?? DEFAULT_ROW_HEIGHT;
    if (nextHeight > baseHeight) {
      autoExpandedRowBaseHeights.set(key, baseHeight);
      if (currentHeight !== nextHeight) {
        session.structural.setRowHeight(row, nextHeight);
        changed = true;
      }
      continue;
    }

    autoExpandedRowBaseHeights.delete(key);
    if (currentHeight !== baseHeight) {
      session.structural.setRowHeight(row, baseHeight);
      changed = true;
    }
  }

  return changed;
}

function cellMayAffectAutoExpandedRowHeight(cell: GridReadCell): boolean {
  if (getCanvasCellWrapStyle(cell) === "wrap") return true;
  if (
    getCanvasCellLineHeight(cell) + (SHEET_CELL_PADDING_Y * 2)
    > DEFAULT_ROW_HEIGHT
  ) {
    return true;
  }

  return containsLineBreak(cell.input) || containsLineBreak(cell.value);
}

function containsLineBreak(value: unknown): boolean {
  return typeof value === "string"
    && (value.includes("\n") || value.includes("\r"));
}

function getRenderedCellWidth<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>(
  cellSource: GridRendererCellSource<TReadModel, TReadContext>,
  layout: GridLayoutMetrics,
  row: number,
  col: number,
  context: TReadContext,
): number {
  const bounds = cellSource.reader.getCellReadModel(row, col, { context }).bounds;
  const left = layout.columnBoundaries[bounds.topLeft.col] ?? 0;
  const right =
    layout.columnBoundaries[bounds.bottomRight.col + 1]
    ?? left + DEFAULT_COL_WIDTH;
  return Math.max(0, right - left);
}

function isCoveredCellReadModel(model: CanvasCellSourceReadModel): boolean {
  return Boolean(
    "isCovered" in model
    && (model as Partial<{ isCovered: boolean }>).isCovered,
  );
}

function getCellReadModelAnchor(model: CanvasCellSourceReadModel): CellCoord {
  const candidate = model as Partial<{ anchor: CellCoord }>;
  return candidate.anchor ?? model.bounds.topLeft;
}

function measureCellTextSize(
  documentHost: GridResizeMeasurementDocumentHost,
  {
    availableTextWidth = null,
    cell,
    text,
    wrapStyle = getCanvasCellWrapStyle(cell),
  }: GridResizeMeasureCellTextInput,
): GridResizeMeasuredSize | null {
  const measurement = documentHost.createElement("div");
  measurement.dataset.autofitMeasure = "true";
  const align = getCellTextAlign(cell);
  const verticalAlign = getCanvasCellVerticalAlign(cell);
  const shouldWrap = wrapStyle === "wrap" && availableTextWidth !== null;
  measurement.dataset.wrapStyle = wrapStyle;
  if (availableTextWidth !== null) {
    measurement.dataset.availableWidth = String(availableTextWidth);
  }
  measurement.style.justifyContent =
    align === "center" ? "center" : align === "right" ? "flex-end" : "flex-start";
  measurement.style.fontFamily = getCanvasCellFontFamily(cell);
  measurement.style.fontSize = `${getCanvasCellTextSize(cell)}px`;
  measurement.style.lineHeight = `${getCanvasCellLineHeight(cell)}px`;
  measurement.style.fontWeight = `${getCanvasCellFontWeight(cell)}`;
  measurement.style.fontStyle = getCanvasCellFontStyle(cell);
  measurement.style.textDecorationLine = getCanvasCellTextDecorationLine(cell);
  measurement.style.color = cell?.format?.textColor ?? "inherit";
  measurement.style.backgroundColor = cell?.format?.bgColor ?? "white";
  measurement.style.position = "fixed";
  measurement.style.left = "-99999px";
  measurement.style.top = "0";
  measurement.style.width = shouldWrap
    ? `${Math.max(0, availableTextWidth)}px`
    : "max-content";
  measurement.style.minWidth = "0";
  measurement.style.maxWidth = shouldWrap
    ? `${Math.max(0, availableTextWidth)}px`
    : "none";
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
  measurement.style.paddingLeft = `${
    SHEET_CELL_PADDING_X
    + ((cell?.format?.indent ?? 0) * SHEET_CELL_INDENT_WIDTH)
  }px`;
  measurement.style.paddingRight = `${SHEET_CELL_PADDING_X}px`;
  measurement.style.paddingTop = `${SHEET_CELL_PADDING_Y}px`;
  measurement.style.paddingBottom = `${SHEET_CELL_PADDING_Y}px`;

  const inner = documentHost.createElement("div");
  inner.style.width = shouldWrap ? "100%" : "max-content";
  inner.style.whiteSpace = getCellWhiteSpace(wrapStyle);
  inner.style.overflowWrap = getCellOverflowWrap(wrapStyle);
  inner.style.lineHeight = `${getCanvasCellLineHeight(cell)}px`;
  inner.style.textAlign = align;
  inner.textContent = text;
  measurement.appendChild(inner);

  documentHost.body.appendChild(measurement);
  const rect = measurement.getBoundingClientRect();
  measurement.remove();

  return {
    height: Math.ceil(rect.height),
    width: Math.ceil(rect.width),
  };
}

function getCellTextAlign(cell: GridReadCell | undefined): "left" | "center" | "right" {
  const align = cell?.format?.align;
  return align === "center" || align === "right" ? align : "left";
}

function getCellWhiteSpace(wrapStyle: CellWrapStyle): "pre" | "pre-wrap" {
  return wrapStyle === "wrap" ? "pre-wrap" : "pre";
}

function getCellOverflowWrap(wrapStyle: CellWrapStyle): "normal" | "break-word" {
  return wrapStyle === "wrap" ? "break-word" : "normal";
}

function getGridResizeMeasurementDocumentHost(
  target: unknown,
): GridResizeMeasurementDocumentHost | null {
  const candidate = target as Partial<GridResizeMeasurementDocumentHost> | null;
  if (
    !candidate
    || !candidate.body
    || typeof candidate.body.appendChild !== "function"
    || typeof candidate.createElement !== "function"
  ) {
    return null;
  }

  return candidate as GridResizeMeasurementDocumentHost;
}
