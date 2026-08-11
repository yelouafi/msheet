import { colToLetter } from "@msheet/core/cell-address";
import type { GridLayoutMetrics, GridWindow } from "@msheet/grid-layout";
import {
  prepareGridCanvasContext,
  type GridCanvasContext2D,
  type GridCanvasSurface,
} from "./canvas";
import { coverGridSeamStrokeRect, snapThinStrokeRect } from "./stroke";
import type { RenderSurfaceChrome } from "./transaction";

const HEADER_BG_COLOR = "#f9fafb";
const HEADER_STROKE_COLOR = "#e5e7eb";
const HEADER_TEXT_COLOR = "#4b5563";
const HEADER_SELECTED_BG_COLOR = "#dbeafe";
const HEADER_SELECTED_TEXT_COLOR = "#1d4ed8";
const HEADER_FONT_FAMILY =
  'ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif';
const HEADER_FONT_SIZE = 12;
const DEFAULT_COLUMN_HEADER_HEIGHT = 24;

function getHeaderFont(chrome: RenderSurfaceChrome): string {
  const scale = getColumnHeaderLabelHeight(chrome) / DEFAULT_COLUMN_HEADER_HEIGHT;
  return `500 ${HEADER_FONT_SIZE * scale}px ${HEADER_FONT_FAMILY}`;
}

function getColumnHeaderLabelHeight(chrome: RenderSurfaceChrome): number {
  return Math.max(
    0,
    chrome.columnHeaderHeight - (chrome.columnOutlineGutterHeight ?? 0),
  );
}

function getRowHeaderLabelWidth(chrome: RenderSurfaceChrome): number {
  return Math.max(
    0,
    chrome.rowHeaderWidth - (chrome.rowOutlineGutterWidth ?? 0),
  );
}

export const HEADER_THIN_STROKE_WIDTH = 1;

type HeaderAxis = "row" | "col";

export interface HeaderSelectionRange {
  end: {
    col: number;
    row: number;
  };
  start: {
    col: number;
    row: number;
  };
}

export interface HeaderSelectionState {
  ranges: readonly HeaderSelectionRange[];
}

interface HeaderCanvasPaintInput {
  canvas: GridCanvasSurface;
  canvasHeight: number;
  canvasWidth: number;
  chrome: RenderSurfaceChrome;
  pixelRatio?: number;
}

interface ColumnHeaderCanvasPaintInput extends HeaderCanvasPaintInput {
  layout: GridLayoutMetrics;
  selection: HeaderSelectionState;
  surfaceWidth: number;
  viewport: Pick<RenderHeaderViewport, "scrollLeft">;
  visibleWindow: GridWindow;
}

interface RowHeaderCanvasPaintInput extends HeaderCanvasPaintInput {
  layout: GridLayoutMetrics;
  selection: HeaderSelectionState;
  surfaceHeight: number;
  viewport: Pick<RenderHeaderViewport, "scrollTop">;
  visibleWindow: GridWindow;
}

interface RenderHeaderViewport {
  scrollLeft: number;
  scrollTop: number;
}

function getSelectedIndexSpans(
  selection: HeaderSelectionState,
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

function drawVerticalStroke(
  ctx: GridCanvasContext2D,
  x: number,
  top: number,
  height: number,
  pixelRatio: number,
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
      pixelRatio,
    ),
    "vertical",
    pixelRatio,
  );

  ctx.fillRect(rect.left, rect.top, rect.width, rect.height);
}

function drawHorizontalStroke(
  ctx: GridCanvasContext2D,
  left: number,
  y: number,
  width: number,
  pixelRatio: number,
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
      pixelRatio,
    ),
    "horizontal",
    pixelRatio,
  );

  ctx.fillRect(rect.left, rect.top, rect.width, rect.height);
}

export function paintCornerHeaderCanvas({
  canvas,
  canvasHeight,
  canvasWidth,
  chrome,
  pixelRatio = 1,
}: HeaderCanvasPaintInput) {
  const ctx = prepareGridCanvasContext({
    canvas,
    height: canvasHeight,
    pixelRatio,
    width: canvasWidth,
  });
  if (!ctx) return;

  paintCornerHeaderCanvasContext(
    ctx,
    canvasHeight,
    canvasWidth,
    chrome,
    pixelRatio,
  );
}

export function paintCornerHeaderCanvasContext(
  ctx: GridCanvasContext2D,
  canvasHeight: number,
  canvasWidth: number,
  chrome: RenderSurfaceChrome,
  pixelRatio: number = 1,
) {
  ctx.fillStyle = HEADER_BG_COLOR;
  ctx.fillRect(0, 0, chrome.rowHeaderWidth, chrome.columnHeaderHeight);

  ctx.fillStyle = HEADER_STROKE_COLOR;
  drawVerticalStroke(ctx, chrome.rowHeaderWidth, 0, canvasHeight, pixelRatio);
  drawHorizontalStroke(ctx, 0, chrome.columnHeaderHeight, canvasWidth, pixelRatio);
}

export function paintColumnHeaderCanvas({
  canvas,
  canvasHeight,
  canvasWidth,
  chrome,
  layout,
  pixelRatio = 1,
  selection,
  surfaceWidth,
  viewport,
  visibleWindow,
}: ColumnHeaderCanvasPaintInput) {
  const ctx = prepareGridCanvasContext({
    canvas,
    height: canvasHeight,
    pixelRatio,
    width: canvasWidth,
  });
  if (!ctx) return;

  paintColumnHeaderCanvasContext({
    canvasHeight,
    canvasWidth,
    chrome,
    ctx,
    layout,
    pixelRatio,
    selection,
    surfaceWidth,
    viewport,
    visibleWindow,
  });
}

export function paintColumnHeaderCanvasContext({
  canvasHeight,
  canvasWidth,
  chrome,
  ctx,
  layout,
  pixelRatio = 1,
  selection,
  surfaceWidth,
  viewport,
  visibleWindow,
}: Omit<ColumnHeaderCanvasPaintInput, "canvas"> & {
  ctx: GridCanvasContext2D;
}) {
  const selectedColumns = getSelectedIndexSpans(selection, "col");
  const outlineGutterHeight = chrome.columnOutlineGutterHeight ?? 0;
  const labelHeight = getColumnHeaderLabelHeight(chrome);

  ctx.fillStyle = HEADER_BG_COLOR;
  ctx.fillRect(0, 0, surfaceWidth, chrome.columnHeaderHeight);

  ctx.fillStyle = HEADER_SELECTED_BG_COLOR;
  for (let col = visibleWindow.colStart; col <= visibleWindow.colEnd; col += 1) {
    if (!isIndexSelected(col, selectedColumns)) continue;

    const left = (layout.columnBoundaries[col] ?? 0) - viewport.scrollLeft;
    const right = (layout.columnBoundaries[col + 1] ?? left) - viewport.scrollLeft;

    if (right <= left || right < 0 || left > surfaceWidth) continue;
    ctx.fillRect(left, outlineGutterHeight, right - left, labelHeight);
  }

  ctx.fillStyle = HEADER_STROKE_COLOR;
  if (outlineGutterHeight > 0) {
    drawHorizontalStroke(ctx, 0, outlineGutterHeight, canvasWidth, pixelRatio);
  }
  drawHorizontalStroke(ctx, 0, chrome.columnHeaderHeight, canvasWidth, pixelRatio);

  for (let col = visibleWindow.colStart; col <= visibleWindow.colEnd; col += 1) {
    const boundary = (layout.columnBoundaries[col + 1] ?? 0) - viewport.scrollLeft;
    const left = (layout.columnBoundaries[col] ?? 0) - viewport.scrollLeft;
    if (boundary <= left) continue;
    drawVerticalStroke(
      ctx,
      boundary,
      outlineGutterHeight,
      canvasHeight - outlineGutterHeight,
      pixelRatio,
    );
  }

  ctx.fillStyle = HEADER_TEXT_COLOR;
  ctx.font = getHeaderFont(chrome);
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";

  for (let col = visibleWindow.colStart; col <= visibleWindow.colEnd; col += 1) {
    const left = (layout.columnBoundaries[col] ?? 0) - viewport.scrollLeft;
    const right = (layout.columnBoundaries[col + 1] ?? left) - viewport.scrollLeft;

    if (right <= left || right < 0 || left > surfaceWidth) continue;
    ctx.fillStyle = isIndexSelected(col, selectedColumns)
      ? HEADER_SELECTED_TEXT_COLOR
      : HEADER_TEXT_COLOR;
    ctx.fillText(
      colToLetter(col),
      left + ((right - left) / 2),
      outlineGutterHeight + (labelHeight / 2),
    );
  }
}

export function paintRowHeaderCanvas({
  canvas,
  canvasHeight,
  canvasWidth,
  chrome,
  layout,
  pixelRatio = 1,
  selection,
  surfaceHeight,
  viewport,
  visibleWindow,
}: RowHeaderCanvasPaintInput) {
  const ctx = prepareGridCanvasContext({
    canvas,
    height: canvasHeight,
    pixelRatio,
    width: canvasWidth,
  });
  if (!ctx) return;

  paintRowHeaderCanvasContext({
    canvasHeight,
    canvasWidth,
    chrome,
    ctx,
    layout,
    pixelRatio,
    selection,
    surfaceHeight,
    viewport,
    visibleWindow,
  });
}

export function paintRowHeaderCanvasContext({
  canvasHeight,
  canvasWidth,
  chrome,
  ctx,
  layout,
  pixelRatio = 1,
  selection,
  surfaceHeight,
  viewport,
  visibleWindow,
}: Omit<RowHeaderCanvasPaintInput, "canvas"> & {
  ctx: GridCanvasContext2D;
}) {
  const selectedRows = getSelectedIndexSpans(selection, "row");
  const outlineGutterWidth = chrome.rowOutlineGutterWidth ?? 0;
  const labelWidth = getRowHeaderLabelWidth(chrome);

  ctx.fillStyle = HEADER_BG_COLOR;
  ctx.fillRect(0, 0, chrome.rowHeaderWidth, surfaceHeight);

  ctx.fillStyle = HEADER_SELECTED_BG_COLOR;
  for (let row = visibleWindow.rowStart; row <= visibleWindow.rowEnd; row += 1) {
    if (!isIndexSelected(row, selectedRows)) continue;

    const top = (layout.rowBoundaries[row] ?? 0) - viewport.scrollTop;
    const bottom = (layout.rowBoundaries[row + 1] ?? top) - viewport.scrollTop;

    if (bottom <= top || bottom < 0 || top > surfaceHeight) continue;
    ctx.fillRect(outlineGutterWidth, top, labelWidth, bottom - top);
  }

  ctx.fillStyle = HEADER_STROKE_COLOR;
  if (outlineGutterWidth > 0) {
    drawVerticalStroke(ctx, outlineGutterWidth, 0, canvasHeight, pixelRatio);
  }
  drawVerticalStroke(ctx, chrome.rowHeaderWidth, 0, canvasHeight, pixelRatio);

  for (let row = visibleWindow.rowStart; row <= visibleWindow.rowEnd; row += 1) {
    const boundary = (layout.rowBoundaries[row + 1] ?? 0) - viewport.scrollTop;
    const top = (layout.rowBoundaries[row] ?? 0) - viewport.scrollTop;
    if (boundary <= top) continue;
    drawHorizontalStroke(
      ctx,
      outlineGutterWidth,
      boundary,
      canvasWidth - outlineGutterWidth,
      pixelRatio,
    );
  }

  ctx.fillStyle = HEADER_TEXT_COLOR;
  ctx.font = getHeaderFont(chrome);
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";

  for (let row = visibleWindow.rowStart; row <= visibleWindow.rowEnd; row += 1) {
    const top = (layout.rowBoundaries[row] ?? 0) - viewport.scrollTop;
    const bottom = (layout.rowBoundaries[row + 1] ?? top) - viewport.scrollTop;

    if (bottom <= top || bottom < 0 || top > surfaceHeight) continue;
    ctx.fillStyle = isIndexSelected(row, selectedRows)
      ? HEADER_SELECTED_TEXT_COLOR
      : HEADER_TEXT_COLOR;
    ctx.fillText(
      `${row + 1}`,
      outlineGutterWidth + (labelWidth / 2),
      top + ((bottom - top) / 2),
    );
  }
}
