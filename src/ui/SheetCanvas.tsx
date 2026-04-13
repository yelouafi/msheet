import { memo, useLayoutEffect, useRef } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "../engine/config";
import { cellKey } from "../engine/core/cell-address";
import { isError } from "../engine/core/errors";
import type { CellData, Worksheet } from "../engine/core/types";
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
import { formatCellValue } from "./cell-display";
import { coverGridSeamStrokeRect, snapThinStrokeRect } from "./layout/sheet-layout";

const GRID_STROKE_COLOR = "#e5e7eb";
const GRID_STROKE_WIDTH = 1;
const CELL_TEXT_SIZE = 13;
const CELL_LINE_HEIGHT = 20;
const CELL_PADDING_X = 4;
const CELL_PADDING_Y = 2;
const CELL_FONT_FAMILY =
  'ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif';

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
  font: string;
}

function getCanvasFont(cell: CellData | undefined): string {
  const style = cell?.format?.italic ? "italic " : "";
  const weight = cell?.format?.bold ? "700 " : "400 ";
  return `${style}${weight}${CELL_TEXT_SIZE}px ${CELL_FONT_FAMILY}`;
}

function getCellAlign(cell: CellData | undefined): "left" | "center" | "right" {
  if (cell?.format?.align) return cell.format.align;
  return typeof cell?.value === "number" ? "right" : "left";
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

function buildCanvasCells(
  sheet: Worksheet | undefined,
  layout: GridLayoutMetrics,
  window: GridWindow,
  selection: ReturnType<typeof useSpreadsheetStore.getState>["selection"],
  activeSheetId: string,
  editingSheetId: string | null,
  editingCell: ReturnType<typeof useSpreadsheetStore.getState>["editingCell"],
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

      cells.push({
        bounds,
        rect,
        backgroundColor: getCellBackgroundColor(cell, isActive, isSelected),
        displayValue: isEditing ? "" : formatCellValue(cell),
        textColor:
          cell?.value && isError(cell.value)
            ? "#cc0000"
            : (cell?.format?.textColor ?? "#000"),
        textAlign: getCellAlign(cell),
        font: getCanvasFont(cell),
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
  window: GridWindow,
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
) {
  const visibleSides = [
    cell.bounds.topLeft.row === window.rowStart ? "top" : null,
    "right",
    "bottom",
    cell.bounds.topLeft.col === window.colStart ? "left" : null,
  ].filter((side): side is "top" | "right" | "bottom" | "left" => side !== null);

  ctx.fillStyle = GRID_STROKE_COLOR;

  for (const side of visibleSides) {
    const rect = getBoundsSideLayoutRect(layout, cell.bounds, side, GRID_STROKE_WIDTH);
    if (!rect) continue;

    const axis = side === "top" || side === "bottom" ? "horizontal" : "vertical";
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
  cell: CanvasCell,
  scrollLeft: number,
  scrollTop: number,
) {
  if (cell.displayValue === "") return;

  const left = cell.rect.left - scrollLeft;
  const top = cell.rect.top - scrollTop;
  const maxTextWidth = Math.max(0, cell.rect.width - (CELL_PADDING_X * 2));

  ctx.save();
  ctx.beginPath();
  ctx.rect(left, top, cell.rect.width, cell.rect.height);
  ctx.clip();

  ctx.font = cell.font;
  ctx.fillStyle = cell.textColor;
  ctx.textBaseline = "alphabetic";
  ctx.textAlign = cell.textAlign;

  const lines = getWrappedLines(ctx, cache, cell.font, cell.displayValue, maxTextWidth);
  const blockHeight = lines.length * CELL_LINE_HEIGHT;
  const startY = top + Math.max(CELL_PADDING_Y, (cell.rect.height - blockHeight) / 2);
  const textX =
    cell.textAlign === "center"
      ? left + (cell.rect.width / 2)
      : cell.textAlign === "right"
        ? left + cell.rect.width - CELL_PADDING_X
        : left + CELL_PADDING_X;

  for (let index = 0; index < lines.length; index++) {
    const line = lines[index] ?? "";
    const metrics = ctx.measureText(line);
    const ascent = metrics.actualBoundingBoxAscent || CELL_TEXT_SIZE;
    const descent = metrics.actualBoundingBoxDescent || 0;
    const textHeight = Math.max(1, ascent + descent);
    const lineTop = startY + (index * CELL_LINE_HEIGHT);
    const baselineY = lineTop + ((CELL_LINE_HEIGHT - textHeight) / 2) + ascent;
    ctx.fillText(line, textX, baselineY);
  }

  ctx.restore();
}

export const SheetCanvas = memo(function SheetCanvas({
  layout,
  viewport,
  visibleWindow,
}: SheetCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const textLayoutCacheRef = useRef(new Map<string, string[]>());
  const { sheets, activeSheetId, selection, editingCell, editingSheetId } = useSpreadsheetStore();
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
      drawCellGrid(ctx, layout, visibleWindow, cell, viewport.scrollLeft, viewport.scrollTop);
    }

    for (const cell of cells) {
      drawCellText(ctx, textLayoutCacheRef.current, cell, viewport.scrollLeft, viewport.scrollTop);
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
