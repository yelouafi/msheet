import {getRepeatFillLayout} from "./repeat-fill-layout";
import {getCellTextLineLayout, getHiddenGridBoundaries} from "./cell-text-line-layout";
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
  getRichTextLineRanges,
  getFontVerticalMetrics,
  getTextWidth,
  type FontVerticalMetrics,
} from "./sheet-canvas-text";
import {
  getConditionalFormatIconViewModel,
  getConditionalFormatIconSlotWidth,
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
  return cell.iconSet ? getConditionalFormatIconSlotWidth(cell.rect.height) : 0;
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
  const fillLayout = getRepeatFillLayout(cell.displayValue, cell.fill,
    rect.left + SHEET_CELL_PADDING_X + iconSlotWidth + (cell.indentLevel ?? 0) * SHEET_CELL_INDENT_WIDTH,
    rect.left + rect.width - SHEET_CELL_PADDING_X,
    text => getTextWidth(ctx, caches.textWidths, cell.font, text));
  const clipLeft = fillLayout ? rect.left : iconSlotWidth > 0
    ? Math.max(cell.textClipRect.left, cell.rect.left + iconSlotWidth) : cell.textClipRect.left;
  const clipRight = fillLayout ? rect.left + rect.width : cell.textClipRect.left + cell.textClipRect.width;
  const clip = { left: clipLeft, top: cell.rect.top, width: Math.max(0, clipRight - clipLeft), height: cell.rect.height };
  if (cell.textRuns) {
    let offset = 0;
    const runs = cell.textRuns.map(run => {
      const start = offset; offset += run.text.length;
      return {...run, start, end: offset, ...getFontVerticalMetrics(ctx, caches.fontMetrics, run.font, run.fontSize)};
    });
    // Whole-run prefix widths answer interior spans without scanning or allocating
    // pieces for every wrap candidate. Independent moving cursors handle the start
    // and end of a candidate; a word's character fallback rewinds its end only once.
    const widths = runs.map(run => getTextWidth(ctx, caches.textWidths, run.font, run.text));
    const prefixWidths = [0];
    for (const width of widths) prefixWidths.push(prefixWidths[prefixWidths.length - 1]! + width);
    const startCursor = {index: 0}, endCursor = {index: 0};
    // Candidate and word measurements revisit the same line starts. Remember
    // those boundaries so they do not rewind the cursor for every fitting word.
    const runIndices = new Map<number, number>();
    const locate = (position: number, cursor: {index: number}) => {
      const known = runIndices.get(position);
      if (known !== undefined) return known;
      while (cursor.index > 0 && runs[cursor.index]!.start > position) cursor.index--;
      while (cursor.index < runs.length - 1 && runs[cursor.index]!.end <= position) cursor.index++;
      runIndices.set(position, cursor.index);
      return cursor.index;
    };
    const measurePiece = (index: number, start: number, end: number) => {
      const run = runs[index]!;
      return start <= run.start && end >= run.end ? widths[index]!
        : getTextWidth(ctx, caches.textWidths, run.font, run.text.slice(Math.max(0, start - run.start), end - run.start));
    };
    const measure = (start: number, end: number) => {
      if (start === end) return 0;
      const first = locate(start, startCursor), last = locate(end - 1, endCursor);
      if (first === last) return measurePiece(first, start, end);
      return measurePiece(first, start, runs[first]!.end) + prefixWidths[last]! - prefixWidths[first + 1]!
        + measurePiece(last, runs[last]!.start, end);
    };
    let pieceIndex = 0;
    const pieces = (start: number, end: number) => {
      const result: Array<(typeof runs)[number] & {width: number}> = [];
      if (start === end) return result;
      while (pieceIndex < runs.length && runs[pieceIndex]!.end <= start) pieceIndex++;
      for (let index = pieceIndex; index < runs.length && runs[index]!.start < end; index++) {
        const run = runs[index]!;
        const text = run.text.slice(Math.max(start - run.start, 0), Math.min(end - run.start, run.text.length));
        if (text) result.push({...run, text, width: measurePiece(index, start, end)});
      }
      return result;
    };
    const ranges = getRichTextLineRanges(cell.displayValue, maxTextWidth, cell.wrapStyle === "wrap", measure);
    const measured = ranges.map(range => {
      const segments = pieces(range.start, range.end);
      // Empty explicit lines still occupy the cell's normal line height.
      const lineHeight = segments.length ? Math.max(...segments.map(seg => seg.lineHeight)) : cell.lineHeight;
      const ascent = segments.length ? Math.max(...segments.map(seg => seg.ascent + seg.baselineShift))
        : getFontVerticalMetrics(ctx, caches.fontMetrics, cell.font, cell.fontSize).ascent;
      const descent = segments.length ? Math.max(...segments.map(seg => seg.descent - seg.baselineShift))
        : getFontVerticalMetrics(ctx, caches.fontMetrics, cell.font, cell.fontSize).descent;
      return {segments, lineHeight, ascent, descent, width: segments.reduce((sum, seg) => sum + seg.width, 0),
        text: cell.displayValue.slice(range.start, range.end)};
    });
    const {top} = getCanvasCellVerticalInsets(cell.rect.height, measured.reduce((sum, line) => sum + line.lineHeight, 0), cell.verticalAlign);
    let lineTop = cell.rect.top + top;
    const lines = measured.map(line => {
      const baselineY = lineTop + (line.lineHeight - (line.ascent + line.descent)) / 2 + line.ascent;
      lineTop += line.lineHeight;
      const placement = getCellTextLineLayout({align: cell.textAlign, wrapStyle: cell.wrapStyle, left: rect.left, width: rect.width,
        paddingX: SHEET_CELL_PADDING_X, indent: indentWidth, iconSlot: iconSlotWidth, clipLeft, clipRight,
        isNumeric: cell.isNumeric, canOverflowLeft: cell.textClipRect.left < cell.rect.left, lineWidth: line.width});
      let x = 0;
      const segments = line.segments.map(segment => {const result = {...segment, x}; x += segment.width; return result;});
      return {...line, ...placement, textAlign: placement.paintAlign, baselineY, segments, fillLayout: null,
        top: Math.max(clip.top, baselineY - line.ascent), bottom: Math.min(clip.top + clip.height, baselineY + line.descent)};
    });
    return {clip, lines, ascent: Math.max(0, ...measured.map(line => line.ascent)), descent: Math.max(0, ...measured.map(line => line.descent))};
  }
  const displayLines = fillLayout ? [cell.displayValue] : getDisplayLines(ctx, caches.textLayout, cell.font, cell.displayValue, maxTextWidth, cell.wrapStyle);
  const { top: topInset } = getCanvasCellVerticalInsets(cell.rect.height, displayLines.length * cell.lineHeight, cell.verticalAlign);
  const { ascent, descent } = getFontVerticalMetrics(ctx, caches.fontMetrics, cell.font, cell.fontSize);
  const textHeight = Math.max(1, ascent + descent);
  const lines = displayLines.map((text, index) => {
    const lineTop = cell.rect.top + topInset + index * cell.lineHeight;
    const baselineY = lineTop + ((cell.lineHeight - textHeight) / 2) + ascent;
    const width = getTextWidth(ctx, caches.textWidths, cell.font, text);
    const {paintAlign: textAlign, anchorX, unclippedLeft, left, right} = getCellTextLineLayout({
      align: cell.textAlign, wrapStyle: cell.wrapStyle, left: rect.left, width: rect.width,
      paddingX: SHEET_CELL_PADDING_X, indent: indentWidth, iconSlot: iconSlotWidth,
      clipLeft, clipRight, isNumeric: cell.isNumeric, canOverflowLeft: cell.textClipRect.left < cell.rect.left, lineWidth: width,
    });
    return { text, segments: undefined, width: fillLayout ? fillLayout.right - fillLayout.beforeLeft : width,
      textAlign, anchorX, unclippedLeft: fillLayout?.beforeLeft ?? unclippedLeft, baselineY, fillLayout,
      top: Math.max(clip.top, baselineY - ascent), bottom: Math.min(clip.top + clip.height, baselineY + descent),
      left: fillLayout?.beforeLeft ?? left, right: fillLayout?.right ?? right };
  });
  return { clip, lines, ascent, descent };
}

/** Per-row spans in, unsnapped layout boundaries out; also usable by centre-across runs. */
export function getCanvasHiddenGridBoundaries(
  layout: GridLayoutMetrics,
  rowSpans: ReadonlyMap<number, readonly CanvasPaintedTextSpan[]>,
): CanvasHiddenGridBoundaries {
  return new Map([...getHiddenGridBoundaries(layout.columnBoundaries, rowSpans)].map(([row, indices]) =>
    [row, new Set([...indices].map(index => layout.columnBoundaries[index]!))]));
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
    if (cell.displayValue === "" && !cell.fill || cell.bounds.topLeft.row !== cell.bounds.bottomRight.row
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
  if (cell.displayValue === "" && cell.fill?.index !== 0) return;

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
    if (line.segments) {
      ctx.textAlign = "left";
      for (const segment of line.segments) {
        ctx.font = segment.font;
        ctx.fillStyle = segment.textColor;
        const x = line.unclippedLeft + segment.x - scrollLeft;
        const y = baselineY - segment.baselineShift;
        ctx.fillText(segment.text, x, y);
        if (segment.strikethrough && segment.width > 0) ctx.fillRect(x, y - segment.ascent * 0.35, segment.width, 1);
        if (segment.underline && segment.width > 0) ctx.fillRect(x, y + Math.max(1, segment.descent * 0.6), segment.width, 1);
      }
      continue;
    }
    if (line.fillLayout) {
      ctx.textAlign = "left";
      for (const [text, x] of [[line.fillLayout.before, line.fillLayout.beforeLeft],
        [line.fillLayout.repeat, line.fillLayout.fillLeft], [line.fillLayout.after, line.fillLayout.afterLeft]] as const) {
        if (text) ctx.fillText(text, x - scrollLeft, baselineY);
      }
    } else {
      ctx.textAlign = textAlign;
      ctx.fillText(line.text, line.anchorX - scrollLeft, baselineY);
    }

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

/** A note is discoverable even when its owning cell has no displayed content. */
export function drawCellNoteIndicator(ctx: GridCanvasContext2D, cell: CanvasCell, scrollLeft: number, scrollTop: number) {
  if (!cell.hasNote) return;
  const size = Math.min(7 * cell.fontSize / 11, cell.rect.width, cell.rect.height);
  const right = cell.rect.left + cell.rect.width - scrollLeft, top = cell.rect.top - scrollTop;
  ctx.save(); ctx.fillStyle = "#dc2626";
  ctx.beginPath(); ctx.moveTo(right-size,top); ctx.lineTo(right,top); ctx.lineTo(right,top+size); ctx.closePath(); ctx.fill(); ctx.restore();
}
