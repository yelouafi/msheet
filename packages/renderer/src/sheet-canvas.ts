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
  drawCellNoteIndicator,
  drawCellGrid,
  drawCellIconSet,
  drawCellLeadingGrid,
  drawCellText,
  getCanvasOverflowHiddenGridBoundaries,
  type CanvasHiddenGridBoundaries,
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
  showGridlines?: boolean;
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
  showGridlines = true,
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
    showGridlines,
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
  showGridlines: boolean = true,
) {
  paintSheetCanvasBackgroundContext(
    ctx,
    layout,
    cells,
    viewport,
    caches,
    pixelRatio,
    showGridlines,
  );
  paintSheetCanvasForegroundContext(
    ctx,
    cells,
    viewport,
    caches,
  );
  paintSheetCanvasTableBordersContext(
    ctx,
    layout,
    tables,
    viewport,
  );
}

export function paintSheetCanvasBackgroundContext(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  cells: readonly CanvasCell[],
  viewport: SheetCanvasPaintViewport,
  caches: SheetCanvasPaintCaches,
  pixelRatio: number = 1,
  showGridlines: boolean = true,
  hiddenBoundaries: CanvasHiddenGridBoundaries = showGridlines
    ? getCanvasOverflowHiddenGridBoundaries(ctx, caches, layout, cells) : new Map(),
) {
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, viewport.width, viewport.height);

  const { scrollLeft, scrollTop } = viewport;

  for (const cell of cells) {
    if (cell.backgroundPaintLayer !== "under-grid") continue;
    drawCellBackground(ctx, cell, scrollLeft, scrollTop);
  }

  if (showGridlines) {
    for (const cell of cells) {
      drawCellGrid(ctx, layout, cell, scrollLeft, scrollTop, pixelRatio, hiddenBoundaries);
    }
  }

  for (const cell of cells) {
    if (cell.backgroundPaintLayer !== "over-grid") continue;
    drawCellBackground(ctx, cell, scrollLeft, scrollTop);
  }
}

export function paintSheetCanvasCellBackgroundsContext(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  cells: readonly CanvasCell[],
  viewport: SheetCanvasPaintViewport,
  caches: SheetCanvasPaintCaches,
  pixelRatio: number = 1,
  showGridlines: boolean = true,
  hiddenBoundaries: CanvasHiddenGridBoundaries = showGridlines
    ? getCanvasOverflowHiddenGridBoundaries(ctx, caches, layout, cells) : new Map(),
) {
  const { scrollLeft, scrollTop } = viewport;

  ctx.fillStyle = "#fff";
  for (const cell of cells) {
    ctx.fillRect(
      cell.rect.left - scrollLeft,
      cell.rect.top - scrollTop,
      cell.rect.width,
      cell.rect.height,
    );
  }

  for (const cell of cells) {
    if (cell.backgroundPaintLayer !== "under-grid") continue;
    drawCellBackground(ctx, cell, scrollLeft, scrollTop);
  }

  if (showGridlines) {
    for (const cell of cells) {
      // Clearing a cell also clears the portion of its centered top/left
      // gridlines that lies inside the cell. Restore only that erased portion
      // so cached neighboring backgrounds remain untouched.
      drawCellLeadingGrid(ctx, layout, cell, scrollLeft, scrollTop, pixelRatio, hiddenBoundaries);
      drawCellGrid(ctx, layout, cell, scrollLeft, scrollTop, pixelRatio, hiddenBoundaries);
    }
  }

  for (const cell of cells) {
    if (cell.backgroundPaintLayer !== "over-grid") continue;
    drawCellBackground(ctx, cell, scrollLeft, scrollTop);
  }
}

export function paintSheetCanvasForegroundContext(
  ctx: GridCanvasContext2D,
  cells: readonly CanvasCell[],
  viewport: SheetCanvasPaintViewport,
  caches: SheetCanvasPaintCaches,
) {
  const { scrollLeft, scrollTop } = viewport;

  for (const cell of cells) {
    drawCellDataBar(ctx, cell, scrollLeft, scrollTop);
    drawCellIconSet(ctx, cell, scrollLeft, scrollTop);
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
    drawCellNoteIndicator(ctx,cell,scrollLeft,scrollTop);
  }
}

export function paintSheetCanvasSelectionContext(
  ctx: GridCanvasContext2D,
  cells: readonly CanvasCell[],
  viewport: SheetCanvasPaintViewport,
) {
  const selectedCells = cells.filter((cell) => cell.selectionBackgroundColor);
  if (selectedCells.length === 0) return;

  ctx.save();
  ctx.globalCompositeOperation = "multiply";
  for (const cell of selectedCells) {
    ctx.fillStyle = cell.selectionBackgroundColor!;
    ctx.fillRect(
      cell.rect.left - viewport.scrollLeft,
      cell.rect.top - viewport.scrollTop,
      cell.rect.width,
      cell.rect.height,
    );
  }
  ctx.restore();
}

export function paintSheetCanvasTableBordersContext(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  tables: readonly CanvasTableRegion[],
  viewport: SheetCanvasPaintViewport,
) {
  const { scrollLeft, scrollTop } = viewport;
  drawCanvasTableBorders(ctx, layout, tables, scrollLeft, scrollTop);
}
