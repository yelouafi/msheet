import {
  getBoundsLayoutRect,
  type GridLayoutMetrics,
} from "./spreadsheet-ui-layout";
import {
  TABLE_ACTIVE_BORDER,
  TABLE_BORDER,
  type CanvasTableRegion,
} from "./sheet-canvas-table-style";

const TABLE_BORDER_WIDTH = 2;
const TABLE_ACTIVE_BORDER_WIDTH = 3;

export function drawCanvasTableBorders(
  ctx: CanvasRenderingContext2D,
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
  }
}

function drawRectBorder(
  ctx: CanvasRenderingContext2D,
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
