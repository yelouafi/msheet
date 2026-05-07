import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CanvasCell } from "./sheet-canvas-cell-model";
import type { CanvasTableRegion } from "./sheet-canvas-table-style";
import {
  drawCellBackground,
  drawCellDataBar,
  drawCellGrid,
  drawCellText,
  type SheetCanvasCellPaintCaches,
} from "./sheet-canvas-cell-paint";
import { drawCanvasTableBorders } from "./sheet-canvas-table-paint";

export type SheetCanvasPaintCaches = SheetCanvasCellPaintCaches;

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
  tables: readonly CanvasTableRegion[],
  viewport: SheetCanvasPaintViewport,
  caches: SheetCanvasPaintCaches,
) {
  ctx.clearRect(0, 0, viewport.width, viewport.height);
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, viewport.width, viewport.height);

  const { scrollLeft, scrollTop } = viewport;

  for (const cell of cells) {
    if (cell.backgroundPaintLayer !== "under-grid") continue;
    drawCellBackground(ctx, cell, scrollLeft, scrollTop);
  }

  for (const cell of cells) {
    drawCellGrid(ctx, layout, cell, scrollLeft, scrollTop);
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
      cell,
      scrollLeft,
      scrollTop,
    );
  }

  drawCanvasTableBorders(ctx, layout, tables, scrollLeft, scrollTop);
}
