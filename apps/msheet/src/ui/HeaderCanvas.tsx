import { memo, useLayoutEffect, useRef } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import {
  HEADER_THIN_STROKE_WIDTH,
  paintColumnHeaderCanvas,
  paintCornerHeaderCanvas,
  paintRowHeaderCanvas,
} from "./header-canvas-paint";
import { useHeaderCanvasSelection } from "./use-header-canvas-store-bridge";

export const CornerHeaderCanvas = memo(function CornerHeaderCanvas() {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const canvasWidth = ROW_HEADER_WIDTH + HEADER_THIN_STROKE_WIDTH;
  const canvasHeight = COL_HEADER_HEIGHT + HEADER_THIN_STROKE_WIDTH;

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    paintCornerHeaderCanvas({
      canvas,
      canvasHeight,
      canvasWidth,
    });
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
  const selection = useHeaderCanvasSelection();
  const surfaceWidth = Math.max(0, viewport.width - ROW_HEADER_WIDTH);
  const canvasWidth = surfaceWidth + HEADER_THIN_STROKE_WIDTH;
  const canvasHeight = COL_HEADER_HEIGHT + HEADER_THIN_STROKE_WIDTH;

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    paintColumnHeaderCanvas({
      canvas,
      canvasHeight,
      canvasWidth,
      layout,
      selection,
      surfaceWidth,
      viewport,
      visibleWindow,
    });
  }, [
    canvasHeight,
    canvasWidth,
    layout,
    layout.columnBoundaries,
    selection,
    surfaceWidth,
    viewport,
    viewport.scrollLeft,
    visibleWindow,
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
  const selection = useHeaderCanvasSelection();
  const surfaceHeight = Math.max(0, viewport.height - COL_HEADER_HEIGHT);
  const canvasWidth = ROW_HEADER_WIDTH + HEADER_THIN_STROKE_WIDTH;
  const canvasHeight = surfaceHeight + HEADER_THIN_STROKE_WIDTH;

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    paintRowHeaderCanvas({
      canvas,
      canvasHeight,
      canvasWidth,
      layout,
      selection,
      surfaceHeight,
      viewport,
      visibleWindow,
    });
  }, [
    canvasHeight,
    canvasWidth,
    layout,
    layout.rowBoundaries,
    selection,
    surfaceHeight,
    viewport,
    viewport.scrollTop,
    visibleWindow,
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
