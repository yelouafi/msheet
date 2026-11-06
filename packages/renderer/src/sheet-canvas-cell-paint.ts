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
import {
  getConditionalFormatIconViewModel,
  type ConditionalFormatIconPrimitive,
} from "./conditional-format-icon";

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
  const viewModel = getConditionalFormatIconViewModel(cell.iconSet);
  const size = Math.min(14, Math.max(10, cell.rect.height - 6));
  const left = cell.rect.left - scrollLeft + 3;
  const top = cell.rect.top - scrollTop + ((cell.rect.height - size) / 2);
  const scale = size / viewModel.viewBoxSize;

  ctx.save();
  for (const primitive of viewModel.primitives) {
    drawConditionalFormatIconPrimitive(ctx, primitive, left, top, scale);
  }
  ctx.restore();
}

function drawConditionalFormatIconPrimitive(
  ctx: GridCanvasContext2D,
  primitive: ConditionalFormatIconPrimitive,
  left: number,
  top: number,
  scale: number,
) {
  const x = (value: number) => left + (value * scale);
  const y = (value: number) => top + (value * scale);

  ctx.beginPath();
  if (primitive.kind === "polygon") {
    ctx.moveTo(x(primitive.points[0]![0]), y(primitive.points[0]![1]));
    for (const [pointX, pointY] of primitive.points.slice(1)) {
      ctx.lineTo(x(pointX), y(pointY));
    }
  } else if (primitive.kind === "circle") {
    ctx.arc(
      x(primitive.centerX),
      y(primitive.centerY),
      primitive.radius * scale,
      0,
      Math.PI * 2,
    );
  } else {
    drawRoundedRectPath(ctx, {
      height: primitive.height * scale,
      radius: primitive.cornerRadius * scale,
      width: primitive.width * scale,
      x: x(primitive.x),
      y: y(primitive.y),
    });
  }
  ctx.closePath();

  ctx.fillStyle = primitive.fill;
  ctx.fill();
  if (primitive.stroke && primitive.strokeWidth) {
    ctx.strokeStyle = primitive.stroke;
    ctx.lineWidth = primitive.strokeWidth * scale;
    ctx.stroke();
  }
}

function drawRoundedRectPath(
  ctx: GridCanvasContext2D,
  rect: { height: number; radius: number; width: number; x: number; y: number },
) {
  const right = rect.x + rect.width;
  const bottom = rect.y + rect.height;
  const radius = Math.min(rect.radius, rect.width / 2, rect.height / 2);

  ctx.moveTo(rect.x + radius, rect.y);
  ctx.lineTo(right - radius, rect.y);
  ctx.quadraticCurveTo(right, rect.y, right, rect.y + radius);
  ctx.lineTo(right, bottom - radius);
  ctx.quadraticCurveTo(right, bottom, right - radius, bottom);
  ctx.lineTo(rect.x + radius, bottom);
  ctx.quadraticCurveTo(rect.x, bottom, rect.x, bottom - radius);
  ctx.lineTo(rect.x, rect.y + radius);
  ctx.quadraticCurveTo(rect.x, rect.y, rect.x + radius, rect.y);
}

export function drawCellGrid(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
  pixelRatio: number,
  hiddenBoundaries: CanvasHiddenGridBoundaries = new Map(),
) {
  const visibleSides = [
    "right",
    "bottom",
  ] as const;

  ctx.fillStyle = GRID_STROKE_COLOR;

  for (const side of visibleSides) {
    if (side === "right" && isHiddenGridBoundary(layout, cell, cell.bounds.bottomRight.col + 1, hiddenBoundaries)) continue;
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
  hiddenBoundaries: CanvasHiddenGridBoundaries = new Map(),
) {
  ctx.fillStyle = GRID_STROKE_COLOR;

  for (const side of LEADING_GRID_SIDES) {
    if (side === "left" && isHiddenGridBoundary(layout, cell, cell.bounds.topLeft.col, hiddenBoundaries)) continue;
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

export interface CanvasPaintedTextSpan { left: number; right: number }
export type CanvasHiddenGridBoundaries = ReadonlyMap<number, ReadonlySet<number>>;

/** Shared sheet-space layout for painting and grid suppression, including the effective clip. */
export function getCanvasCellPaintedTextLayout(
  ctx: GridCanvasContext2D,
  caches: SheetCanvasCellPaintCaches,
  cell: CanvasCell,
) {
  // Width-cache keys include the font, but measureText uses the context font.
  ctx.font = cell.font;
  const indentWidth = cell.textAlign === "left"
    ? (cell.indentLevel ?? 0) * SHEET_CELL_INDENT_WIDTH : 0;
  const rect = cell.textLayoutRect ?? cell.rect;
  const iconSlotWidth = getCanvasCellIconSlotWidth(cell);
  const maxTextWidth = Math.max(0, rect.width - SHEET_CELL_PADDING_X * 2 - indentWidth - iconSlotWidth);
  const clipLeft = iconSlotWidth > 0
    ? Math.max(cell.textClipRect.left, cell.rect.left + iconSlotWidth) : cell.textClipRect.left;
  const clipRight = cell.textClipRect.left + cell.textClipRect.width;
  const clip = { left: clipLeft, top: cell.rect.top, width: Math.max(0, clipRight - clipLeft), height: cell.rect.height };
  const displayLines = getDisplayLines(ctx, caches.textLayout, cell.font, cell.displayValue, maxTextWidth, cell.wrapStyle);
  const { top: topInset } = getCanvasCellVerticalInsets(cell.rect.height, displayLines.length * cell.lineHeight, cell.verticalAlign);
  const { ascent, descent } = getFontVerticalMetrics(ctx, caches.fontMetrics, cell.font, cell.fontSize);
  const textHeight = Math.max(1, ascent + descent);
  const lines = displayLines.map((text, index) => {
    const lineTop = cell.rect.top + topInset + index * cell.lineHeight;
    const baselineY = lineTop + ((cell.lineHeight - textHeight) / 2) + ascent;
    const width = getTextWidth(ctx, caches.textWidths, cell.font, text);
    const textAlign = getPaintTextAlign(cell, width, maxTextWidth);
    const anchorX = getTextLineAnchorX(textAlign, rect.left, rect.width, indentWidth, iconSlotWidth);
    const unclippedLeft = getTextLineLeft(textAlign, anchorX, width);
    return { text, width, textAlign, anchorX, unclippedLeft, baselineY,
      top: Math.max(clip.top, baselineY - ascent), bottom: Math.min(clip.top + clip.height, baselineY + descent),
      left: Math.max(clipLeft, unclippedLeft), right: Math.min(clipRight, unclippedLeft + width) };
  });
  return { clip, lines, ascent, descent };
}

/** Per-row spans in, unsnapped layout boundaries out; also usable by centre-across runs. */
export function getCanvasHiddenGridBoundaries(
  layout: GridLayoutMetrics,
  rowSpans: ReadonlyMap<number, readonly CanvasPaintedTextSpan[]>,
): CanvasHiddenGridBoundaries {
  const hidden = new Map<number, Set<number>>();
  const boundaries = layout.columnBoundaries;
  for (const [row, spans] of rowSpans) {
    const xs = new Set<number>();
    for (const span of spans) {
      // Jump to the first crossed boundary; never scan a whole sheet row.
      let low = 0, high = boundaries.length;
      while (low < high) {
        const middle = (low + high) >>> 1;
        if (boundaries[middle]! <= span.left) low = middle + 1;
        else high = middle;
      }
      for (let index = low; index < boundaries.length && boundaries[index]! < span.right; index++) {
        xs.add(boundaries[index]!);
      }
    }
    if (xs.size > 0) hidden.set(row, xs);
  }
  return hidden;
}

/** Build once from the full pane, including owners whose backgrounds stay cached. */
export function getCanvasOverflowHiddenGridBoundaries(
  ctx: GridCanvasContext2D,
  caches: SheetCanvasCellPaintCaches,
  layout: GridLayoutMetrics,
  cells: readonly CanvasCell[],
): CanvasHiddenGridBoundaries {
  const rowSpans = new Map<number, CanvasPaintedTextSpan[]>();
  for (const cell of cells) {
    if (cell.displayValue === "" || cell.bounds.topLeft.row !== cell.bounds.bottomRight.row
      || cell.bounds.topLeft.col !== cell.bounds.bottomRight.col) continue;
    const spans: CanvasPaintedTextSpan[] = [];
    if (cell.centerAcrossRun) spans.push({left: cell.centerAcrossRun.left, right: cell.centerAcrossRun.left + cell.centerAcrossRun.width});
    if (cell.wrapStyle === "overflow" && cell.textClipRect.width > (cell.textLayoutRect ?? cell.rect).width) {
      spans.push(...getCanvasCellPaintedTextLayout(ctx, caches, cell).lines.filter(line => line.top < line.bottom));
    }
    const row = cell.bounds.topLeft.row;
    const existing = rowSpans.get(row);
    if (existing) existing.push(...spans);
    else rowSpans.set(row, spans);
  }
  return getCanvasHiddenGridBoundaries(layout, rowSpans);
}

function isHiddenGridBoundary(
  layout: GridLayoutMetrics,
  cell: CanvasCell,
  boundaryColumn: number,
  hidden: CanvasHiddenGridBoundaries,
): boolean {
  return cell.bounds.topLeft.row === cell.bounds.bottomRight.row
    && (hidden.get(cell.bounds.topLeft.row)?.has(layout.columnBoundaries[boundaryColumn]!) ?? false);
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

  ctx.save();
  const { clip, lines, ascent, descent } = getCanvasCellPaintedTextLayout(ctx, {
    textLayout: cache, fontMetrics: fontMetricsCache, textWidths: textWidthCache,
  }, cell);
  ctx.beginPath();
  ctx.rect(clip.left - scrollLeft, clip.top - scrollTop, clip.width, clip.height);
  ctx.clip();
  ctx.fillStyle = cell.textColor;
  ctx.textBaseline = "alphabetic";

  for (const line of lines) {
    const baselineY = line.baselineY - scrollTop;
    const { width: lineWidth, textAlign } = line;
    ctx.textAlign = textAlign;
    ctx.fillText(line.text, line.anchorX - scrollLeft, baselineY);

    if (lineWidth <= 0) continue;
    const lineLeft = line.unclippedLeft - scrollLeft;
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

/** A note is discoverable even when its owning cell has no displayed content. */
export function drawCellNoteIndicator(ctx: GridCanvasContext2D, cell: CanvasCell, scrollLeft: number, scrollTop: number) {
  if (!cell.hasNote) return;
  const size = Math.min(7 * cell.fontSize / 11, cell.rect.width, cell.rect.height);
  const right = cell.rect.left + cell.rect.width - scrollLeft, top = cell.rect.top - scrollTop;
  ctx.save(); ctx.fillStyle = "#dc2626";
  ctx.beginPath(); ctx.moveTo(right-size,top); ctx.lineTo(right,top); ctx.lineTo(right,top+size); ctx.closePath(); ctx.fill(); ctx.restore();
}
