import type { GridCanvasContext2D } from "./canvas";
import type {
  GridRootScrollbarAxisModel,
  GridRootScrollbarModel,
} from "./grid-root-scrollbar-model";

export const GRID_ROOT_SCROLLBAR_THUMB_COLOR = "rgba(95, 99, 104, 0.62)";

export interface GridRootScrollbarCanvasPaintInput {
  ctx: GridCanvasContext2D;
  scrollbarModel: GridRootScrollbarModel;
}

export function paintGridRootScrollbarCanvasContext({
  ctx,
  scrollbarModel,
}: GridRootScrollbarCanvasPaintInput) {
  if (scrollbarModel.horizontal) {
    paintGridRootScrollbarAxis(ctx, scrollbarModel.horizontal);
  }
  if (scrollbarModel.vertical) {
    paintGridRootScrollbarAxis(ctx, scrollbarModel.vertical);
  }
}

function paintGridRootScrollbarAxis(
  ctx: GridCanvasContext2D,
  scrollbar: GridRootScrollbarAxisModel,
) {
  ctx.fillStyle = GRID_ROOT_SCROLLBAR_THUMB_COLOR;
  ctx.fillRect(
    scrollbar.thumb.left,
    scrollbar.thumb.top,
    scrollbar.thumb.width,
    scrollbar.thumb.height,
  );
}
