import { memo, useLayoutEffect, useMemo, useRef } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import { buildCanvasCells } from "./sheet-canvas-cell-model";
import {
  paintSheetCanvas,
  type SheetCanvasPaintCaches,
} from "./sheet-canvas-paint";
import { getCanvasTableRegions } from "./sheet-canvas-table-style";
import { useSheetCanvasStoreBridge } from "./use-sheet-canvas-store-bridge";

interface SheetCanvasProps {
  layout: GridLayoutMetrics;
  viewport: {
    scrollLeft: number;
    scrollTop: number;
    width: number;
    height: number;
  };
  visibleWindow: GridWindow;
  fontVersion: number;
}

export const SheetCanvas = memo(function SheetCanvas({
  layout,
  viewport,
  visibleWindow,
  fontVersion,
}: SheetCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const paintCachesRef = useRef<SheetCanvasPaintCaches>({
    textLayout: new Map(),
    fontMetrics: new Map(),
  });
  const lastFontVersionRef = useRef<number | null>(null);
  const {
    activeCell,
    cellReader,
    displaySettings,
    renderKey,
    tables,
  } = useSheetCanvasStoreBridge();

  const surfaceWidth = Math.max(0, viewport.width - ROW_HEADER_WIDTH);
  const surfaceHeight = Math.max(0, viewport.height - COL_HEADER_HEIGHT);
  const cells = useMemo(
    () => buildCanvasCells(
      layout,
      visibleWindow,
      displaySettings,
      cellReader,
      tables,
    ),
    [cellReader, displaySettings, layout, renderKey, tables, visibleWindow],
  );
  const tableRegions = useMemo(
    () => getCanvasTableRegions(tables, activeCell),
    [activeCell, tables],
  );

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    const ctx = canvas.getContext("2d");
    if (!ctx) return;

    if (lastFontVersionRef.current !== fontVersion) {
      paintCachesRef.current.textLayout.clear();
      paintCachesRef.current.fontMetrics.clear();
      lastFontVersionRef.current = fontVersion;
    }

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
    paintSheetCanvas(
      ctx,
      layout,
      cells,
      tableRegions,
      {
        scrollLeft: viewport.scrollLeft,
        scrollTop: viewport.scrollTop,
        width: surfaceWidth,
        height: surfaceHeight,
      },
      paintCachesRef.current,
    );
  }, [
    cells,
    layout,
    tableRegions,
    surfaceHeight,
    surfaceWidth,
    fontVersion,
    viewport.scrollLeft,
    viewport.scrollTop,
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
