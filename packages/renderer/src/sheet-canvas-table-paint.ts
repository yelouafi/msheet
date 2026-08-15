import {
  getBoundsLayoutRect,
  type GridLayoutMetrics,
} from "@msheet/grid-layout";
import type { GridCanvasContext2D } from "./canvas";
import {
  TABLE_ACTIVE_BORDER,
  TABLE_BORDER,
  TABLE_TOTAL_ROW_SEPARATOR,
  type CanvasTableRegion,
} from "./sheet-canvas-types";

const TABLE_BORDER_WIDTH = 2;
const TABLE_ACTIVE_BORDER_WIDTH = 3;

export function drawCanvasTableBorders(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  tables: readonly CanvasTableRegion[],
  scrollLeft: number,
  scrollTop: number,
) {
  for (const table of tables) {
    const rect = getBoundsLayoutRect(layout, table.bounds);
    if (!rect || rect.width <= 0 || rect.height <= 0) continue;

    drawRectBorder(
      ctx,
      rect.left - scrollLeft,
      rect.top - scrollTop,
      rect.width,
      rect.height,
      table.active ? TABLE_ACTIVE_BORDER : TABLE_BORDER,
      table.active ? TABLE_ACTIVE_BORDER_WIDTH : TABLE_BORDER_WIDTH,
    );

    drawTotalRowSeparator(ctx, layout, table, scrollLeft, scrollTop);
  }
}

function drawTotalRowSeparator(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  table: CanvasTableRegion,
  scrollLeft: number,
  scrollTop: number,
) {
  if (!table.showTotals || table.bounds.bottomRight.row <= table.bounds.topLeft.row) return;

  const left = layout.columnBoundaries[table.bounds.topLeft.col];
  const right = layout.columnBoundaries[table.bounds.bottomRight.col + 1];
  const top = layout.rowBoundaries[table.bounds.bottomRight.row];
  if (left === undefined || right === undefined || top === undefined || right <= left) return;

  const x = left - scrollLeft;
  const y = top - scrollTop;
  const width = right - left;

  ctx.fillStyle = TABLE_TOTAL_ROW_SEPARATOR;
  ctx.fillRect(x, y - 3, width, 1);
  ctx.fillRect(x, y, width, 1);
}

function drawRectBorder(
  ctx: GridCanvasContext2D,
  left: number,
  top: number,
  width: number,
  height: number,
  color: string,
  borderWidth: number,
) {
  ctx.fillStyle = color;
  ctx.fillRect(left, top, width, borderWidth);
  ctx.fillRect(left, top + height - borderWidth, width, borderWidth);
  ctx.fillRect(left, top, borderWidth, height);
  ctx.fillRect(left + width - borderWidth, top, borderWidth, height);
}
