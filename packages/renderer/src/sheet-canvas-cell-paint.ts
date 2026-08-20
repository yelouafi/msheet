import {
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
} from "@msheet/grid-layout";
import type { GridCanvasContext2D } from "./canvas";
import { coverGridSeamStrokeRect, snapThinStrokeRect } from "./stroke";
import {
  getCanvasCellVerticalInsets,
  SHEET_CELL_INDENT_WIDTH,
  SHEET_CELL_PADDING_X,
  type CanvasCell,
} from "./sheet-canvas-types";
import {
  getDisplayLines,
  getFontVerticalMetrics,
  getTextWidth,
  type FontVerticalMetrics,
} from "./sheet-canvas-text";
import { getConditionalFormatIconPresentation } from "./conditional-format-icon";

const GRID_STROKE_COLOR = "#e5e7eb";
const GRID_STROKE_WIDTH = 1;
const LEADING_GRID_SIDES = [
  "top",
  "left",
] as const;

export interface SheetCanvasCellPaintCaches {
  fontMetrics: Map<string, FontVerticalMetrics>;
  textLayout: Map<string, string[]>;
  textWidths: Map<string, number>;
}

export function drawCellBackground(
  ctx: GridCanvasContext2D,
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

export function drawCellDataBar(
  ctx: GridCanvasContext2D,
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

export function getCanvasCellIconSlotWidth(cell: CanvasCell): number {
  return cell.iconSet ? Math.min(20, Math.max(14, cell.rect.height - 2)) : 0;
}

export function drawCellIconSet(
  ctx: GridCanvasContext2D,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
) {
  if (!cell.iconSet) return;
  const presentation = getConditionalFormatIconPresentation(cell.iconSet);
  const size = Math.min(14, Math.max(10, cell.rect.height - 6));
  const left = cell.rect.left - scrollLeft + 3;
  const top = cell.rect.top - scrollTop + ((cell.rect.height - size) / 2);

  ctx.save();
  ctx.fillStyle = presentation.color;
  if (presentation.kind === "trafficLight") {
    if (presentation.variant === "rimmed") {
      ctx.fillStyle = presentation.outlineColor ?? "#334155";
      ctx.fillRect(left, top, size, size);
      ctx.fillStyle = presentation.color;
      ctx.fillRect(left + 2, top + 4, size - 4, size - 8);
      ctx.fillRect(left + 4, top + 2, size - 8, size - 4);
      ctx.fillRect(left + 3, top + 3, size - 6, size - 6);
    } else {
      ctx.fillRect(left, top + 3, size, size - 6);
      ctx.fillRect(left + 3, top, size - 6, size);
      ctx.fillRect(left + 1, top + 1, size - 2, size - 2);
    }
    ctx.restore();
    return;
  }

  const inset = 0.5;
  const minX = left + inset;
  const maxX = left + size - inset;
  const minY = top + inset;
  const maxY = top + size - inset;
  const centerX = left + (size / 2);
  const centerY = top + (size / 2);
  const headDepth = size * 0.44;
  const stemHalfWidth = Math.max(1.5, size * 0.14);
  let points: ReadonlyArray<readonly [number, number]>;

  if (presentation.direction === "up") {
    const headBaseY = minY + headDepth;
    points = [
      [centerX, minY],
      [maxX, headBaseY],
      [centerX + stemHalfWidth, headBaseY],
      [centerX + stemHalfWidth, maxY],
      [centerX - stemHalfWidth, maxY],
      [centerX - stemHalfWidth, headBaseY],
      [minX, headBaseY],
    ];
  } else if (presentation.direction === "down") {
    const headBaseY = maxY - headDepth;
    points = [
      [centerX, maxY],
      [maxX, headBaseY],
      [centerX + stemHalfWidth, headBaseY],
      [centerX + stemHalfWidth, minY],
      [centerX - stemHalfWidth, minY],
      [centerX - stemHalfWidth, headBaseY],
      [minX, headBaseY],
    ];
  } else {
    const headBaseX = maxX - headDepth;
    points = [
      [maxX, centerY],
      [headBaseX, maxY],
      [headBaseX, centerY + stemHalfWidth],
      [minX, centerY + stemHalfWidth],
      [minX, centerY - stemHalfWidth],
      [headBaseX, centerY - stemHalfWidth],
      [headBaseX, minY],
    ];
  }

  ctx.beginPath();
  ctx.moveTo(points[0]![0], points[0]![1]);
  for (const [x, y] of points.slice(1)) {
    ctx.lineTo(x, y);
  }
  ctx.closePath();
  ctx.fill();
  ctx.restore();
}

export function drawCellGrid(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
  pixelRatio: number,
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
    const snapped = snapThinStrokeRect(
      coverGridSeamStrokeRect(rect, axis, pixelRatio),
      axis,
      pixelRatio,
    );
    ctx.fillRect(
      snapped.left - scrollLeft,
      snapped.top - scrollTop,
      snapped.width,
      snapped.height,
    );
  }
}

export function drawCellLeadingGrid(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
  pixelRatio: number,
) {
  ctx.fillStyle = GRID_STROKE_COLOR;

  for (const side of LEADING_GRID_SIDES) {
    const rect = getBoundsSideLayoutRect(layout, cell.bounds, side, GRID_STROKE_WIDTH);
    if (!rect) continue;

    const axis = side === "top" ? "horizontal" : "vertical";
    const snapped = snapThinStrokeRect(
      coverGridSeamStrokeRect(rect, axis, pixelRatio),
      axis,
      pixelRatio,
    );
    const clipped = intersectRects(snapped, cell.rect);
    if (!clipped) continue;

    ctx.fillRect(
      clipped.left - scrollLeft,
      clipped.top - scrollTop,
      clipped.width,
      clipped.height,
    );
  }
}

function intersectRects(
  left: CanvasCell["rect"],
  right: CanvasCell["rect"],
): CanvasCell["rect"] | null {
  const intersectionLeft = Math.max(left.left, right.left);
  const intersectionTop = Math.max(left.top, right.top);
  const intersectionRight = Math.min(left.left + left.width, right.left + right.width);
  const intersectionBottom = Math.min(left.top + left.height, right.top + right.height);
  if (intersectionRight <= intersectionLeft || intersectionBottom <= intersectionTop) {
    return null;
  }

  return {
    height: intersectionBottom - intersectionTop,
    left: intersectionLeft,
    top: intersectionTop,
    width: intersectionRight - intersectionLeft,
  };
}

export function drawCellText(
  ctx: GridCanvasContext2D,
  cache: Map<string, string[]>,
  fontMetricsCache: Map<string, FontVerticalMetrics>,
  textWidthCache: Map<string, number>,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
) {
  if (cell.displayValue === "") return;

  const left = cell.rect.left - scrollLeft;
  const top = cell.rect.top - scrollTop;
  const indentWidth = cell.textAlign === "left"
    ? (cell.indentLevel ?? 0) * SHEET_CELL_INDENT_WIDTH
    : 0;
  const iconSlotWidth = getCanvasCellIconSlotWidth(cell);
  const maxTextWidth = Math.max(
    0,
    cell.rect.width - (SHEET_CELL_PADDING_X * 2) - indentWidth - iconSlotWidth,
  );
  const unclippedLeft = cell.textClipRect.left - scrollLeft;
  const clipLeft = Math.max(unclippedLeft, left + iconSlotWidth);
  const clipRight = cell.textClipRect.left - scrollLeft + cell.textClipRect.width;

  ctx.save();
  ctx.beginPath();
  ctx.rect(clipLeft, top, Math.max(0, clipRight - clipLeft), cell.rect.height);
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
  const { top: topInset } = getCanvasCellVerticalInsets(cell.rect.height, blockHeight, cell.verticalAlign);
  const startY = top + topInset;
  const { ascent, descent } = getFontVerticalMetrics(ctx, fontMetricsCache, cell.font, cell.fontSize);
  const textHeight = Math.max(1, ascent + descent);

  for (let index = 0; index < lines.length; index++) {
    const line = lines[index] ?? "";
    const lineTop = startY + (index * cell.lineHeight);
    const baselineY = lineTop + ((cell.lineHeight - textHeight) / 2) + ascent;
    const lineWidth = getTextWidth(
      ctx,
      textWidthCache,
      cell.font,
      line,
    );
    const textAlign = getPaintTextAlign(cell, lineWidth, maxTextWidth);
    const textX = getTextLineAnchorX(
      textAlign,
      left,
      cell.rect.width,
      indentWidth,
      iconSlotWidth,
    );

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

export function drawCellCheckbox(
  ctx: GridCanvasContext2D,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
) {
  const checkbox = cell.checkbox;
  if (!checkbox || checkbox.state === "invalid") return;

  const size = Math.max(12, Math.min(16, cell.rect.height - 6));
  const left = cell.rect.left - scrollLeft + ((cell.rect.width - size) / 2);
  const top = cell.rect.top - scrollTop + ((cell.rect.height - size) / 2);
  ctx.save();
  ctx.beginPath();
  ctx.fillStyle = checkbox.state === "checked" ? "#15803d" : "#fff";
  ctx.fillRect(left, top, size, size);
  ctx.strokeStyle = checkbox.state === "checked" ? "#15803d" : "#64748b";
  ctx.lineWidth = 1;
  ctx.rect(left, top, size, size);
  ctx.stroke();

  if (checkbox.state === "checked") {
    ctx.beginPath();
    ctx.moveTo(left + (size * 0.22), top + (size * 0.52));
    ctx.lineTo(left + (size * 0.44), top + (size * 0.74));
    ctx.lineTo(left + (size * 0.8), top + (size * 0.28));
    ctx.strokeStyle = "#fff";
    ctx.lineWidth = Math.max(1.5, size / 8);
    ctx.stroke();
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
  indentWidth: number,
  iconSlotWidth: number,
) {
  if (textAlign === "center") return left + iconSlotWidth + ((width - iconSlotWidth) / 2);
  if (textAlign === "right") return left + width - SHEET_CELL_PADDING_X;
  return left + SHEET_CELL_PADDING_X + indentWidth + iconSlotWidth;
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
