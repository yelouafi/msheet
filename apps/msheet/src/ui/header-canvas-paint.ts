import { CELL_FONT_FAMILY } from "./cell-text-layout";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import { coverGridSeamStrokeRect, snapThinStrokeRect } from "./layout/sheet-layout";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import {
  getSpreadsheetColumnLabel,
  type SelectionState,
} from "./spreadsheet-ui-session";

const HEADER_BG_COLOR = "#f9fafb";
const HEADER_STROKE_COLOR = "#e5e7eb";
const HEADER_TEXT_COLOR = "#4b5563";
const HEADER_SELECTED_BG_COLOR = "#dbeafe";
const HEADER_SELECTED_TEXT_COLOR = "#1d4ed8";
const HEADER_FONT = `500 12px ${CELL_FONT_FAMILY}`;

export const HEADER_THIN_STROKE_WIDTH = 1;

type HeaderAxis = "row" | "col";

interface HeaderCanvasPaintInput {
  canvas: HTMLCanvasElement;
  canvasHeight: number;
  canvasWidth: number;
}

interface ColumnHeaderCanvasPaintInput extends HeaderCanvasPaintInput {
  layout: GridLayoutMetrics;
  selection: SelectionState;
  surfaceWidth: number;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}

interface RowHeaderCanvasPaintInput extends HeaderCanvasPaintInput {
  layout: GridLayoutMetrics;
  selection: SelectionState;
  surfaceHeight: number;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}

function getSelectedIndexSpans(
  selection: SelectionState,
  axis: HeaderAxis,
): Array<{ start: number; end: number }> {
  const spans = selection.ranges.map((range) => {
    const start = axis === "col"
      ? Math.min(range.start.col, range.end.col)
      : Math.min(range.start.row, range.end.row);
    const end = axis === "col"
      ? Math.max(range.start.col, range.end.col)
      : Math.max(range.start.row, range.end.row);

    return { start, end };
  });

  spans.sort((a, b) => a.start - b.start);
  return spans;
}

function isIndexSelected(index: number, spans: Array<{ start: number; end: number }>): boolean {
  return spans.some((span) => index >= span.start && index <= span.end);
}

function setHeaderCanvasSize(
  canvas: HTMLCanvasElement,
  cssWidth: number,
  cssHeight: number,
): CanvasRenderingContext2D | null {
  const ctx = canvas.getContext("2d");
  if (!ctx) return null;

  const dpr = globalThis.window?.devicePixelRatio || 1;
  const pixelWidth = Math.max(1, Math.round(cssWidth * dpr));
  const pixelHeight = Math.max(1, Math.round(cssHeight * dpr));

  if (canvas.width !== pixelWidth) {
    canvas.width = pixelWidth;
  }
  if (canvas.height !== pixelHeight) {
    canvas.height = pixelHeight;
  }

  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, cssWidth, cssHeight);
  return ctx;
}

function drawVerticalStroke(
  ctx: CanvasRenderingContext2D,
  x: number,
  top: number,
  height: number,
) {
  const rect = snapThinStrokeRect(
    coverGridSeamStrokeRect(
      {
        left: x - (HEADER_THIN_STROKE_WIDTH / 2),
        top,
        width: HEADER_THIN_STROKE_WIDTH,
        height,
      },
      "vertical",
    ),
    "vertical",
  );

  ctx.fillRect(rect.left, rect.top, rect.width, rect.height);
}

function drawHorizontalStroke(
  ctx: CanvasRenderingContext2D,
  left: number,
  y: number,
  width: number,
) {
  const rect = snapThinStrokeRect(
    coverGridSeamStrokeRect(
      {
        left,
        top: y - (HEADER_THIN_STROKE_WIDTH / 2),
        width,
        height: HEADER_THIN_STROKE_WIDTH,
      },
      "horizontal",
    ),
    "horizontal",
  );

  ctx.fillRect(rect.left, rect.top, rect.width, rect.height);
}

export function paintCornerHeaderCanvas({
  canvas,
  canvasHeight,
  canvasWidth,
}: HeaderCanvasPaintInput) {
  const ctx = setHeaderCanvasSize(canvas, canvasWidth, canvasHeight);
  if (!ctx) return;

  ctx.fillStyle = HEADER_BG_COLOR;
  ctx.fillRect(0, 0, ROW_HEADER_WIDTH, COL_HEADER_HEIGHT);

  ctx.fillStyle = HEADER_STROKE_COLOR;
  drawVerticalStroke(ctx, ROW_HEADER_WIDTH, 0, canvasHeight);
  drawHorizontalStroke(ctx, 0, COL_HEADER_HEIGHT, canvasWidth);
}

export function paintColumnHeaderCanvas({
  canvas,
  canvasHeight,
  canvasWidth,
  layout,
  selection,
  surfaceWidth,
  viewport,
  visibleWindow,
}: ColumnHeaderCanvasPaintInput) {
  const ctx = setHeaderCanvasSize(canvas, canvasWidth, canvasHeight);
  if (!ctx) return;

  const selectedColumns = getSelectedIndexSpans(selection, "col");

  ctx.fillStyle = HEADER_BG_COLOR;
  ctx.fillRect(0, 0, surfaceWidth, COL_HEADER_HEIGHT);

  ctx.fillStyle = HEADER_SELECTED_BG_COLOR;
  for (let col = visibleWindow.colStart; col <= visibleWindow.colEnd; col += 1) {
    if (!isIndexSelected(col, selectedColumns)) continue;

    const left = (layout.columnBoundaries[col] ?? 0) - viewport.scrollLeft;
    const right = (layout.columnBoundaries[col + 1] ?? left) - viewport.scrollLeft;

    if (right <= left || right < 0 || left > surfaceWidth) continue;
    ctx.fillRect(left, 0, right - left, COL_HEADER_HEIGHT);
  }

  ctx.fillStyle = HEADER_STROKE_COLOR;
  drawHorizontalStroke(ctx, 0, COL_HEADER_HEIGHT, canvasWidth);

  for (let col = visibleWindow.colStart; col <= visibleWindow.colEnd; col += 1) {
    const boundary = (layout.columnBoundaries[col + 1] ?? 0) - viewport.scrollLeft;
    const left = (layout.columnBoundaries[col] ?? 0) - viewport.scrollLeft;
    if (boundary <= left) continue;
    drawVerticalStroke(ctx, boundary, 0, canvasHeight);
  }

  ctx.fillStyle = HEADER_TEXT_COLOR;
  ctx.font = HEADER_FONT;
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";

  for (let col = visibleWindow.colStart; col <= visibleWindow.colEnd; col += 1) {
    const left = (layout.columnBoundaries[col] ?? 0) - viewport.scrollLeft;
    const right = (layout.columnBoundaries[col + 1] ?? left) - viewport.scrollLeft;

    if (right <= left || right < 0 || left > surfaceWidth) continue;
    ctx.fillStyle = isIndexSelected(col, selectedColumns)
      ? HEADER_SELECTED_TEXT_COLOR
      : HEADER_TEXT_COLOR;
    ctx.fillText(getSpreadsheetColumnLabel(col), left + ((right - left) / 2), COL_HEADER_HEIGHT / 2);
  }
}

export function paintRowHeaderCanvas({
  canvas,
  canvasHeight,
  canvasWidth,
  layout,
  selection,
  surfaceHeight,
  viewport,
  visibleWindow,
}: RowHeaderCanvasPaintInput) {
  const ctx = setHeaderCanvasSize(canvas, canvasWidth, canvasHeight);
  if (!ctx) return;

  const selectedRows = getSelectedIndexSpans(selection, "row");

  ctx.fillStyle = HEADER_BG_COLOR;
  ctx.fillRect(0, 0, ROW_HEADER_WIDTH, surfaceHeight);

  ctx.fillStyle = HEADER_SELECTED_BG_COLOR;
  for (let row = visibleWindow.rowStart; row <= visibleWindow.rowEnd; row += 1) {
    if (!isIndexSelected(row, selectedRows)) continue;

    const top = (layout.rowBoundaries[row] ?? 0) - viewport.scrollTop;
    const bottom = (layout.rowBoundaries[row + 1] ?? top) - viewport.scrollTop;

    if (bottom <= top || bottom < 0 || top > surfaceHeight) continue;
    ctx.fillRect(0, top, ROW_HEADER_WIDTH, bottom - top);
  }

  ctx.fillStyle = HEADER_STROKE_COLOR;
  drawVerticalStroke(ctx, ROW_HEADER_WIDTH, 0, canvasHeight);

  for (let row = visibleWindow.rowStart; row <= visibleWindow.rowEnd; row += 1) {
    const boundary = (layout.rowBoundaries[row + 1] ?? 0) - viewport.scrollTop;
    const top = (layout.rowBoundaries[row] ?? 0) - viewport.scrollTop;
    if (boundary <= top) continue;
    drawHorizontalStroke(ctx, 0, boundary, canvasWidth);
  }

  ctx.fillStyle = HEADER_TEXT_COLOR;
  ctx.font = HEADER_FONT;
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";

  for (let row = visibleWindow.rowStart; row <= visibleWindow.rowEnd; row += 1) {
    const top = (layout.rowBoundaries[row] ?? 0) - viewport.scrollTop;
    const bottom = (layout.rowBoundaries[row + 1] ?? top) - viewport.scrollTop;

    if (bottom <= top || bottom < 0 || top > surfaceHeight) continue;
    ctx.fillStyle = isIndexSelected(row, selectedRows)
      ? HEADER_SELECTED_TEXT_COLOR
      : HEADER_TEXT_COLOR;
    ctx.fillText(`${row + 1}`, ROW_HEADER_WIDTH / 2, top + ((bottom - top) / 2));
  }
}
