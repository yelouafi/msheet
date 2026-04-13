import { memo, useLayoutEffect, useRef } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "../engine/config";
import { cellKey } from "../engine/core/cell-address";
import { isError } from "../engine/core/errors";
import type { CellData, CellWrapStyle, Worksheet } from "../engine/core/types";
import {
  getBoundsLayoutRect,
  getBoundsSideLayoutRect,
  gridWindowToBounds,
  isBoundsInSelection,
  type GridLayoutMetrics,
  type GridWindow,
} from "../engine/layout";
import {
  expandBoundsToMergedRegions,
  getMergeInfo,
  normalizeBounds,
  type RectBounds,
} from "../engine/merge-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { formatCellDisplay, formatCellValue } from "./cell-display";
import {
  CELL_TEXT_SIZE,
  CELL_LINE_HEIGHT,
  CELL_PADDING_X,
  getCanvasCellFont,
  getCellTextAlign,
  getCellTextDecorations,
  getCellVerticalAlign,
  getCellVerticalInsets,
  getCellWrapStyle,
  type CellVerticalAlign,
} from "./cell-text-layout";
import { coverGridSeamStrokeRect, snapThinStrokeRect } from "./layout/sheet-layout";

const GRID_STROKE_COLOR = "#e5e7eb";
const GRID_STROKE_WIDTH = 1;

interface SheetCanvasProps {
  layout: GridLayoutMetrics;
  viewport: {
    scrollLeft: number;
    scrollTop: number;
    width: number;
    height: number;
  };
  visibleWindow: GridWindow;
}

interface CanvasCell {
  bounds: RectBounds;
  rect: {
    left: number;
    top: number;
    width: number;
    height: number;
  };
  backgroundColor: string | null;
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
  underline: boolean;
  strikethrough: boolean;
}

interface FontVerticalMetrics {
  ascent: number;
  descent: number;
}

function getCellBackgroundColor(
  cell: CellData | undefined,
  isActive: boolean,
  isSelected: boolean,
): string | null {
  if (isActive) return "#fff";
  if (cell?.format?.bgColor) return cell.format.bgColor;
  if (isSelected) return "#e8f0fe";
  return null;
}

function getOverflowTextClipRect(
  sheet: Worksheet,
  layout: GridLayoutMetrics,
  bounds: RectBounds,
  rect: CanvasCell["rect"],
  cell: CellData | undefined,
  selection: ReturnType<typeof useSpreadsheetStore.getState>["selection"],
  wrapStyle: CellWrapStyle,
  locale: string,
  dateOrderPreference: ReturnType<typeof useSpreadsheetStore.getState>["dateOrderPreference"],
  decimalSeparator: string,
  thousandsSeparator: string,
): CanvasCell["textClipRect"] {
  if (wrapStyle !== "overflow") {
    return {
      left: rect.left,
      width: rect.width,
    };
  }

  const textAlign = getCellTextAlign(cell);
  const totalCols = Math.max(0, layout.columnBoundaries.length - 1);
  let clipLeft = rect.left;
  let clipRight = rect.left + rect.width;

  const isBlocked = (col: number): boolean => {
    if (col < 0 || col >= totalCols) return true;

    const merge = getMergeInfo(sheet, { row: bounds.topLeft.row, col });
    if (merge) return true;

    const neighbor = sheet.cells[cellKey(bounds.topLeft.row, col)];
    if (formatCellValue(neighbor, locale, dateOrderPreference, decimalSeparator, thousandsSeparator) !== "") return true;

    const isActive =
      selection.activeCell.row === bounds.topLeft.row &&
      selection.activeCell.col === col;
    const isSelected = isBoundsInSelection({
      topLeft: { row: bounds.topLeft.row, col },
      bottomRight: { row: bounds.topLeft.row, col },
    }, selection);
    return getCellBackgroundColor(neighbor, isActive, isSelected) !== null;
  };

  if (textAlign !== "right") {
    for (let col = bounds.bottomRight.col + 1; col < totalCols; col++) {
      if (isBlocked(col)) break;
      clipRight = layout.columnBoundaries[col + 1] ?? clipRight;
    }
  }

  if (textAlign !== "left") {
    for (let col = bounds.topLeft.col - 1; col >= 0; col--) {
      if (isBlocked(col)) break;
      clipLeft = layout.columnBoundaries[col] ?? clipLeft;
    }
  }

  return {
    left: clipLeft,
    width: Math.max(rect.width, clipRight - clipLeft),
  };
}

function buildCanvasCells(
  sheet: Worksheet | undefined,
  layout: GridLayoutMetrics,
  window: GridWindow,
  selection: ReturnType<typeof useSpreadsheetStore.getState>["selection"],
  activeSheetId: string,
  editingSheetId: string | null,
  editingCell: ReturnType<typeof useSpreadsheetStore.getState>["editingCell"],
  locale: string,
  dateOrderPreference: ReturnType<typeof useSpreadsheetStore.getState>["dateOrderPreference"],
  decimalSeparator: string,
  thousandsSeparator: string,
): CanvasCell[] {
  if (!sheet) return [];

  const visibleBounds = gridWindowToBounds(window);
  const renderBounds = expandBoundsToMergedRegions(sheet, visibleBounds);
  const cells: CanvasCell[] = [];

  for (let row = renderBounds.topLeft.row; row <= renderBounds.bottomRight.row; row++) {
    for (let col = renderBounds.topLeft.col; col <= renderBounds.bottomRight.col; col++) {
      const merge = getMergeInfo(sheet, { row, col });
      if (merge && !merge.isAnchor) continue;

      const bounds = merge
        ? normalizeBounds(merge.region)
        : {
            topLeft: { row, col },
            bottomRight: { row, col },
          };
      const rect = getBoundsLayoutRect(layout, bounds);
      if (!rect) continue;

      const anchor = merge?.anchor ?? { row, col };
      const cell = sheet.cells[cellKey(anchor.row, anchor.col)];
      const isActive =
        selection.activeCell.row === anchor.row &&
        selection.activeCell.col === anchor.col;
      const isSelected = isBoundsInSelection(bounds, selection);
      const isEditing =
        editingSheetId === activeSheetId &&
        editingCell?.row === anchor.row &&
        editingCell?.col === anchor.col;
      const wrapStyle = getCellWrapStyle(cell);
      const textDecorations = getCellTextDecorations(cell);

      const display = isEditing
        ? { text: "" }
        : formatCellDisplay(cell, locale, dateOrderPreference, decimalSeparator, thousandsSeparator);

      cells.push({
        bounds,
        rect,
        backgroundColor: getCellBackgroundColor(cell, isActive, isSelected),
        displayValue: display.text,
        textColor:
          cell?.value && isError(cell.value)
            ? "#cc0000"
            : (display.color ?? cell?.format?.textColor ?? "#000"),
        textAlign: getCellTextAlign(cell),
        verticalAlign: getCellVerticalAlign(cell),
        wrapStyle,
        textClipRect: getOverflowTextClipRect(
          sheet,
          layout,
          bounds,
          rect,
          cell,
          selection,
          wrapStyle,
          locale,
          dateOrderPreference,
          decimalSeparator,
          thousandsSeparator,
        ),
        font: getCanvasCellFont(cell),
        underline: textDecorations.underline,
        strikethrough: textDecorations.strikethrough,
      });
    }
  }

  return cells;
}

function wrapCanvasLine(
  ctx: CanvasRenderingContext2D,
  line: string,
  maxWidth: number,
): string[] {
  if (line === "") return [""];
  if (maxWidth <= 0) return [line];
  if (ctx.measureText(line).width <= maxWidth) return [line];

  const words = line.split(/(\s+)/);
  const wrapped: string[] = [];
  let current = "";

  const pushCurrent = () => {
    if (current !== "") {
      wrapped.push(current);
      current = "";
    }
  };

  for (const word of words) {
    const candidate = current + word;
    if (current !== "" && ctx.measureText(candidate).width > maxWidth) {
      pushCurrent();
    }

    if (ctx.measureText(word).width <= maxWidth) {
      current += word;
      continue;
    }

    for (const char of word) {
      const charCandidate = current + char;
      if (current !== "" && ctx.measureText(charCandidate).width > maxWidth) {
        pushCurrent();
      }
      current += char;
    }
  }

  pushCurrent();
  return wrapped.length > 0 ? wrapped : [line];
}

function getWrappedLines(
  ctx: CanvasRenderingContext2D,
  cache: Map<string, string[]>,
  font: string,
  text: string,
  maxWidth: number,
): string[] {
  const cacheKey = `${font}:${maxWidth}:${text}`;
  const cached = cache.get(cacheKey);
  if (cached) return cached;

  const wrapped = text
    .split(/\r?\n/)
    .flatMap((line) => wrapCanvasLine(ctx, line, maxWidth));

  if (cache.size > 2_000) {
    cache.clear();
  }
  cache.set(cacheKey, wrapped);
  return wrapped;
}

function getPlainLines(text: string): string[] {
  return text.split(/\r?\n/);
}

function getDisplayLines(
  ctx: CanvasRenderingContext2D,
  cache: Map<string, string[]>,
  font: string,
  text: string,
  maxWidth: number,
  wrapStyle: CellWrapStyle,
): string[] {
  return wrapStyle === "wrap"
    ? getWrappedLines(ctx, cache, font, text, maxWidth)
    : getPlainLines(text);
}

function getFontVerticalMetrics(
  ctx: CanvasRenderingContext2D,
  cache: Map<string, FontVerticalMetrics>,
  font: string,
): FontVerticalMetrics {
  const cached = cache.get(font);
  if (cached) return cached;

  const sample = ctx.measureText("Hg");
  const metrics = {
    ascent: sample.fontBoundingBoxAscent || sample.actualBoundingBoxAscent || CELL_TEXT_SIZE,
    descent: sample.fontBoundingBoxDescent || sample.actualBoundingBoxDescent || 0,
  };
  cache.set(font, metrics);
  return metrics;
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
  const blockHeight = lines.length * CELL_LINE_HEIGHT;
  const { top: topInset } = getCellVerticalInsets(cell.rect.height, blockHeight, cell.verticalAlign);
  const startY = top + topInset;
  const { ascent, descent } = getFontVerticalMetrics(ctx, fontMetricsCache, cell.font);
  const textHeight = Math.max(1, ascent + descent);

  for (let index = 0; index < lines.length; index++) {
    const line = lines[index] ?? "";
    const lineTop = startY + (index * CELL_LINE_HEIGHT);
    const baselineY = lineTop + ((CELL_LINE_HEIGHT - textHeight) / 2) + ascent;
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

export const SheetCanvas = memo(function SheetCanvas({
  layout,
  viewport,
  visibleWindow,
}: SheetCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const textLayoutCacheRef = useRef(new Map<string, string[]>());
  const fontMetricsCacheRef = useRef(new Map<string, FontVerticalMetrics>());
  const {
    sheets,
    activeSheetId,
    selection,
    editingCell,
    editingSheetId,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  } = useSpreadsheetStore();
  const sheet = sheets[activeSheetId];

  const surfaceWidth = Math.max(0, viewport.width - ROW_HEADER_WIDTH);
  const surfaceHeight = Math.max(0, viewport.height - COL_HEADER_HEIGHT);
  const cells = buildCanvasCells(
    sheet,
    layout,
    visibleWindow,
    selection,
    activeSheetId,
    editingSheetId,
    editingCell,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  );

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    const ctx = canvas.getContext("2d");
    if (!ctx) return;

    const dpr = globalThis.window?.devicePixelRatio || 1;
    const pixelWidth = Math.max(1, Math.round(surfaceWidth * dpr));
    const pixelHeight = Math.max(1, Math.round(surfaceHeight * dpr));
    if (canvas.width !== pixelWidth) {
      canvas.width = pixelWidth;
    }
    if (canvas.height !== pixelHeight) {
      canvas.height = pixelHeight;
    }

    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, surfaceWidth, surfaceHeight);
    ctx.fillStyle = "#fff";
    ctx.fillRect(0, 0, surfaceWidth, surfaceHeight);

    for (const cell of cells) {
      drawCellBackground(ctx, cell, viewport.scrollLeft, viewport.scrollTop);
    }

    for (const cell of cells) {
      drawCellGrid(ctx, layout, cell, viewport.scrollLeft, viewport.scrollTop);
    }

    for (const cell of cells) {
      drawCellText(
        ctx,
        textLayoutCacheRef.current,
        fontMetricsCacheRef.current,
        cell,
        viewport.scrollLeft,
        viewport.scrollTop,
      );
    }
  }, [
    cells,
    layout,
    surfaceHeight,
    surfaceWidth,
    viewport.scrollLeft,
    viewport.scrollTop,
    visibleWindow,
  ]);

  return (
    <canvas
      ref={canvasRef}
      data-testid="sheet-grid-canvas"
      aria-hidden="true"
      className="absolute z-[1] pointer-events-none"
      style={{
        left: `${viewport.scrollLeft}px`,
        top: `${viewport.scrollTop}px`,
        width: `${surfaceWidth}px`,
        height: `${surfaceHeight}px`,
      }}
    />
  );
});
