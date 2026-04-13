import { memo, useLayoutEffect, useRef } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "../engine/config";
import { colToLetter } from "../engine/core/cell-address";
import type { GridLayoutMetrics, GridWindow } from "../engine/layout";
import { CELL_FONT_FAMILY } from "./cell-text-layout";
import type { GridViewportState } from "./layout/use-grid-window";
import { coverGridSeamStrokeRect, snapThinStrokeRect } from "./layout/sheet-layout";

const HEADER_BG_COLOR = "#f9fafb";
const HEADER_STROKE_COLOR = "#e5e7eb";
const HEADER_TEXT_COLOR = "#4b5563";
const HEADER_FONT = `500 12px ${CELL_FONT_FAMILY}`;
const THIN_STROKE_WIDTH = 1;

function setCanvasSize(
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
        left: x - (THIN_STROKE_WIDTH / 2),
        top,
        width: THIN_STROKE_WIDTH,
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
        top: y - (THIN_STROKE_WIDTH / 2),
        width,
        height: THIN_STROKE_WIDTH,
      },
      "horizontal",
    ),
    "horizontal",
  );

  ctx.fillRect(rect.left, rect.top, rect.width, rect.height);
}

export const CornerHeaderCanvas = memo(function CornerHeaderCanvas() {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const canvasWidth = ROW_HEADER_WIDTH + THIN_STROKE_WIDTH;
  const canvasHeight = COL_HEADER_HEIGHT + THIN_STROKE_WIDTH;

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    const ctx = setCanvasSize(canvas, canvasWidth, canvasHeight);
    if (!ctx) return;

    ctx.fillStyle = HEADER_BG_COLOR;
    ctx.fillRect(0, 0, ROW_HEADER_WIDTH, COL_HEADER_HEIGHT);

    ctx.fillStyle = HEADER_STROKE_COLOR;
    drawVerticalStroke(ctx, ROW_HEADER_WIDTH, 0, canvasHeight);
    drawHorizontalStroke(ctx, 0, COL_HEADER_HEIGHT, canvasWidth);
  }, [canvasHeight, canvasWidth]);

  return (
    <canvas
      ref={canvasRef}
      data-testid="corner-header-canvas"
      aria-hidden="true"
      className="absolute top-0 left-0 z-30 pointer-events-none"
      style={{
        width: `${canvasWidth}px`,
        height: `${canvasHeight}px`,
      }}
    />
  );
});

export const ColumnHeaderCanvas = memo(function ColumnHeaderCanvas({
  layout,
  viewport,
  visibleWindow,
}: {
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const surfaceWidth = Math.max(0, viewport.width - ROW_HEADER_WIDTH);
  const canvasWidth = surfaceWidth + THIN_STROKE_WIDTH;
  const canvasHeight = COL_HEADER_HEIGHT + THIN_STROKE_WIDTH;

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    const ctx = setCanvasSize(canvas, canvasWidth, canvasHeight);
    if (!ctx) return;

    ctx.fillStyle = HEADER_BG_COLOR;
    ctx.fillRect(0, 0, surfaceWidth, COL_HEADER_HEIGHT);

    ctx.fillStyle = HEADER_STROKE_COLOR;
    drawHorizontalStroke(ctx, 0, COL_HEADER_HEIGHT, canvasWidth);

    for (let col = visibleWindow.colStart; col <= visibleWindow.colEnd; col++) {
      const boundary = (layout.columnBoundaries[col + 1] ?? 0) - viewport.scrollLeft;
      drawVerticalStroke(ctx, boundary, 0, canvasHeight);
    }

    ctx.fillStyle = HEADER_TEXT_COLOR;
    ctx.font = HEADER_FONT;
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";

    for (let col = visibleWindow.colStart; col <= visibleWindow.colEnd; col++) {
      const left = (layout.columnBoundaries[col] ?? 0) - viewport.scrollLeft;
      const right = (layout.columnBoundaries[col + 1] ?? left) - viewport.scrollLeft;

      if (right < 0 || left > surfaceWidth) continue;
      ctx.fillText(colToLetter(col), left + ((right - left) / 2), COL_HEADER_HEIGHT / 2);
    }
  }, [
    canvasHeight,
    canvasWidth,
    layout.columnBoundaries,
    surfaceWidth,
    viewport.scrollLeft,
    visibleWindow.colEnd,
    visibleWindow.colStart,
  ]);

  return (
    <canvas
      ref={canvasRef}
      data-testid="column-header-canvas"
      aria-hidden="true"
      className="absolute top-0 z-[1] pointer-events-none"
      style={{
        left: `${viewport.scrollLeft}px`,
        width: `${canvasWidth}px`,
        height: `${canvasHeight}px`,
      }}
    />
  );
});

export const RowHeaderCanvas = memo(function RowHeaderCanvas({
  layout,
  viewport,
  visibleWindow,
}: {
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const surfaceHeight = Math.max(0, viewport.height - COL_HEADER_HEIGHT);
  const canvasWidth = ROW_HEADER_WIDTH + THIN_STROKE_WIDTH;
  const canvasHeight = surfaceHeight + THIN_STROKE_WIDTH;

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    const ctx = setCanvasSize(canvas, canvasWidth, canvasHeight);
    if (!ctx) return;

    ctx.fillStyle = HEADER_BG_COLOR;
    ctx.fillRect(0, 0, ROW_HEADER_WIDTH, surfaceHeight);

    ctx.fillStyle = HEADER_STROKE_COLOR;
    drawVerticalStroke(ctx, ROW_HEADER_WIDTH, 0, canvasHeight);

    for (let row = visibleWindow.rowStart; row <= visibleWindow.rowEnd; row++) {
      const boundary = (layout.rowBoundaries[row + 1] ?? 0) - viewport.scrollTop;
      drawHorizontalStroke(ctx, 0, boundary, canvasWidth);
    }

    ctx.fillStyle = HEADER_TEXT_COLOR;
    ctx.font = HEADER_FONT;
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";

    for (let row = visibleWindow.rowStart; row <= visibleWindow.rowEnd; row++) {
      const top = (layout.rowBoundaries[row] ?? 0) - viewport.scrollTop;
      const bottom = (layout.rowBoundaries[row + 1] ?? top) - viewport.scrollTop;

      if (bottom < 0 || top > surfaceHeight) continue;
      ctx.fillText(`${row + 1}`, ROW_HEADER_WIDTH / 2, top + ((bottom - top) / 2));
    }
  }, [
    canvasHeight,
    canvasWidth,
    layout.rowBoundaries,
    surfaceHeight,
    viewport.scrollTop,
    visibleWindow.rowEnd,
    visibleWindow.rowStart,
  ]);

  return (
    <canvas
      ref={canvasRef}
      data-testid="row-header-canvas"
      aria-hidden="true"
      className="absolute left-0 z-[1] pointer-events-none"
      style={{
        top: `${viewport.scrollTop}px`,
        width: `${canvasWidth}px`,
        height: `${canvasHeight}px`,
      }}
    />
  );
});
