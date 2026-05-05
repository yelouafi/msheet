import {
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
} from "./spreadsheet-ui-layout";
import {
  CELL_PADDING_X,
  getCellVerticalInsets,
} from "./cell-text-layout";
import { coverGridSeamStrokeRect, snapThinStrokeRect } from "./layout/sheet-layout";
import type { CanvasCell } from "./sheet-canvas-cell-model";
import {
  getDisplayLines,
  getFontVerticalMetrics,
  type FontVerticalMetrics,
} from "./sheet-canvas-text-layout";

const GRID_STROKE_COLOR = "#e5e7eb";
const GRID_STROKE_WIDTH = 1;

export interface SheetCanvasPaintCaches {
  textLayout: Map<string, string[]>;
  fontMetrics: Map<string, FontVerticalMetrics>;
}

export interface SheetCanvasPaintViewport {
  scrollLeft: number;
  scrollTop: number;
  width: number;
  height: number;
}

export function paintSheetCanvas(
  ctx: CanvasRenderingContext2D,
  layout: GridLayoutMetrics,
  cells: readonly CanvasCell[],
  viewport: SheetCanvasPaintViewport,
  caches: SheetCanvasPaintCaches,
) {
  ctx.clearRect(0, 0, viewport.width, viewport.height);
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, viewport.width, viewport.height);

  for (const cell of cells) {
    if (cell.backgroundPaintLayer !== "under-grid") continue;
    drawCellBackground(ctx, cell, viewport.scrollLeft, viewport.scrollTop);
  }

  for (const cell of cells) {
    drawCellGrid(ctx, layout, cell, viewport.scrollLeft, viewport.scrollTop);
  }

  for (const cell of cells) {
    if (cell.backgroundPaintLayer !== "over-grid") continue;
    drawCellBackground(ctx, cell, viewport.scrollLeft, viewport.scrollTop);
  }

  for (const cell of cells) {
    drawCellDataBar(ctx, cell, viewport.scrollLeft, viewport.scrollTop);
  }

  for (const cell of cells) {
    drawCellText(
      ctx,
      caches.textLayout,
      caches.fontMetrics,
      cell,
      viewport.scrollLeft,
      viewport.scrollTop,
    );
  }
}

function drawCellBackground(
  ctx: CanvasRenderingContext2D,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
) {
  if (!cell.backgroundColor) return;

  ctx.fillStyle = cell.backgroundColor;
  ctx.fillRect(
    cell.rect.left - scrollLeft,
    cell.rect.top - scrollTop,
    cell.rect.width,
    cell.rect.height,
  );
}

function drawCellDataBar(
  ctx: CanvasRenderingContext2D,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
) {
  const dataBar = cell.dataBar;
  if (!dataBar) return;

  const horizontalInset = 2;
  const verticalInset = 3;
  const availableWidth = Math.max(0, cell.rect.width - (horizontalInset * 2));
  const availableHeight = Math.max(0, cell.rect.height - (verticalInset * 2));
  if (availableWidth <= 0 || availableHeight <= 0) return;

  const left = cell.rect.left - scrollLeft + horizontalInset;
  const top = cell.rect.top - scrollTop + verticalInset;
  const axisX = left + (availableWidth * dataBar.axisRatio);
  if (dataBar.ratio > 0) {
    const sideWidth = dataBar.direction === "negative"
      ? availableWidth * dataBar.axisRatio
      : availableWidth * (1 - dataBar.axisRatio);
    const barWidth = Math.max(1, sideWidth * dataBar.ratio);
    const barLeft = dataBar.direction === "negative"
      ? axisX - barWidth
      : axisX;

    ctx.fillStyle = dataBar.color;
    ctx.fillRect(
      barLeft,
      top,
      barWidth,
      availableHeight,
    );
  }

  if (dataBar.axisRatio > 0 && dataBar.axisRatio < 1) {
    ctx.fillStyle = dataBar.axisColor;
    ctx.fillRect(axisX, top, 1, availableHeight);
  }
}

function drawCellGrid(
  ctx: CanvasRenderingContext2D,
  layout: GridLayoutMetrics,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
) {
  const visibleSides = [
    "right",
    "bottom",
  ] as const;

  ctx.fillStyle = GRID_STROKE_COLOR;

  for (const side of visibleSides) {
    const rect = getBoundsSideLayoutRect(layout, cell.bounds, side, GRID_STROKE_WIDTH);
    if (!rect) continue;

    const axis = side === "bottom" ? "horizontal" : "vertical";
    const snapped = snapThinStrokeRect(coverGridSeamStrokeRect(rect, axis), axis);
    ctx.fillRect(
      snapped.left - scrollLeft,
      snapped.top - scrollTop,
      snapped.width,
      snapped.height,
    );
  }
}

function drawCellText(
  ctx: CanvasRenderingContext2D,
  cache: Map<string, string[]>,
  fontMetricsCache: Map<string, FontVerticalMetrics>,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
) {
  if (cell.displayValue === "") return;

  const left = cell.rect.left - scrollLeft;
  const top = cell.rect.top - scrollTop;
  const maxTextWidth = Math.max(0, cell.rect.width - (CELL_PADDING_X * 2));
  const clipLeft = cell.textClipRect.left - scrollLeft;

  ctx.save();
  ctx.beginPath();
  ctx.rect(clipLeft, top, cell.textClipRect.width, cell.rect.height);
  ctx.clip();

  ctx.font = cell.font;
  ctx.fillStyle = cell.textColor;
  ctx.textBaseline = "alphabetic";
  ctx.textAlign = cell.textAlign;

  const lines = getDisplayLines(
    ctx,
    cache,
    cell.font,
    cell.displayValue,
    maxTextWidth,
    cell.wrapStyle,
  );
  const blockHeight = lines.length * cell.lineHeight;
  const { top: topInset } = getCellVerticalInsets(cell.rect.height, blockHeight, cell.verticalAlign);
  const startY = top + topInset;
  const { ascent, descent } = getFontVerticalMetrics(ctx, fontMetricsCache, cell.font, cell.fontSize);
  const textHeight = Math.max(1, ascent + descent);

  for (let index = 0; index < lines.length; index++) {
    const line = lines[index] ?? "";
    const lineTop = startY + (index * cell.lineHeight);
    const baselineY = lineTop + ((cell.lineHeight - textHeight) / 2) + ascent;
    const lineWidth = ctx.measureText(line).width;
    const textAlign = getPaintTextAlign(cell, lineWidth, maxTextWidth);
    const textX = getTextLineAnchorX(textAlign, left, cell.rect.width);

    ctx.textAlign = textAlign;
    ctx.fillText(line, textX, baselineY);

    if (lineWidth <= 0) continue;

    const lineLeft = getTextLineLeft(textAlign, textX, lineWidth);
    const lineThickness = 1;

    if (cell.strikethrough) {
      ctx.fillRect(
        lineLeft,
        baselineY - (ascent * 0.35),
        lineWidth,
        lineThickness,
      );
    }

    if (cell.underline) {
      ctx.fillRect(
        lineLeft,
        baselineY + Math.max(1, descent * 0.6),
        lineWidth,
        lineThickness,
      );
    }
  }

  ctx.restore();
}

function getTextLineLeft(
  textAlign: CanvasCell["textAlign"],
  textX: number,
  lineWidth: number,
) {
  if (textAlign === "center") return textX - (lineWidth / 2);
  if (textAlign === "right") return textX - lineWidth;
  return textX;
}

function getTextLineAnchorX(
  textAlign: CanvasCell["textAlign"],
  left: number,
  width: number,
) {
  if (textAlign === "center") return left + (width / 2);
  if (textAlign === "right") return left + width - CELL_PADDING_X;
  return left + CELL_PADDING_X;
}

function getPaintTextAlign(
  cell: CanvasCell,
  lineWidth: number,
  maxTextWidth: number,
): CanvasCell["textAlign"] {
  if (cell.wrapStyle !== "overflow") return cell.textAlign;
  if (cell.textAlign !== "right") return cell.textAlign;
  if (lineWidth <= maxTextWidth) return cell.textAlign;

  const canOverflowLeft = cell.textClipRect.left < cell.rect.left;
  return canOverflowLeft ? cell.textAlign : "left";
}
