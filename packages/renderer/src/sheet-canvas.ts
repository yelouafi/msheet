import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  prepareGridCanvasContext,
  type GridCanvasContext2D,
  type GridCanvasSurface,
} from "./canvas";
import {
  drawCellBackground,
  drawCellDataBar,
  drawCellCheckbox,
  drawCellGrid,
  drawCellText,
  type SheetCanvasCellPaintCaches,
} from "./sheet-canvas-cell-paint";
import { drawCanvasTableBorders } from "./sheet-canvas-table-paint";
import type {
  CanvasCell,
  CanvasTableRegion,
} from "./sheet-canvas-types";

export type SheetCanvasPaintCaches = SheetCanvasCellPaintCaches;

export interface SheetCanvasPaintViewport {
  height: number;
  scrollLeft: number;
  scrollTop: number;
  width: number;
}

export interface SheetCanvasPaintInput {
  caches: SheetCanvasPaintCaches;
  canvas: GridCanvasSurface;
  cells: readonly CanvasCell[];
  layout: GridLayoutMetrics;
  pixelRatio?: number;
  tables: readonly CanvasTableRegion[];
  viewport: SheetCanvasPaintViewport;
}

export function createSheetCanvasPaintCaches(): SheetCanvasPaintCaches {
  return {
    fontMetrics: new Map(),
    textLayout: new Map(),
    textWidths: new Map(),
  };
}

export function paintSheetCanvas({
  caches,
  canvas,
  cells,
  layout,
  pixelRatio = 1,
  tables,
  viewport,
}: SheetCanvasPaintInput) {
  const ctx = prepareGridCanvasContext({
    canvas,
    height: viewport.height,
    pixelRatio,
    width: viewport.width,
  });
  if (!ctx) return;

  paintSheetCanvasContext(
    ctx,
    layout,
    cells,
    tables,
    viewport,
    caches,
    pixelRatio,
  );
}

export function paintSheetCanvasContext(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  cells: readonly CanvasCell[],
  tables: readonly CanvasTableRegion[],
  viewport: SheetCanvasPaintViewport,
  caches: SheetCanvasPaintCaches,
  pixelRatio: number = 1,
) {
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, viewport.width, viewport.height);

  const { scrollLeft, scrollTop } = viewport;

  for (const cell of cells) {
    if (cell.backgroundPaintLayer !== "under-grid") continue;
    drawCellBackground(ctx, cell, scrollLeft, scrollTop);
  }

  for (const cell of cells) {
    drawCellGrid(ctx, layout, cell, scrollLeft, scrollTop, pixelRatio);
  }

  for (const cell of cells) {
    if (cell.backgroundPaintLayer !== "over-grid") continue;
    drawCellBackground(ctx, cell, scrollLeft, scrollTop);
  }

  for (const cell of cells) {
    drawCellDataBar(ctx, cell, scrollLeft, scrollTop);
  }

  for (const cell of cells) {
    drawCellText(
      ctx,
      caches.textLayout,
      caches.fontMetrics,
      caches.textWidths,
      cell,
      scrollLeft,
      scrollTop,
    );
  }

  for (const cell of cells) {
    drawCellCheckbox(ctx, cell, scrollLeft, scrollTop);
  }

  drawCanvasTableBorders(ctx, layout, tables, scrollLeft, scrollTop);
}
