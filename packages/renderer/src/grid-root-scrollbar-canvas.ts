import type { GridCanvasContext2D } from "./canvas";
import type {
  GridRootScrollbarAxisModel,
  GridRootScrollbarModel,
} from "./grid-root-scrollbar-model";

export const GRID_ROOT_SCROLLBAR_TRACK_COLOR = "rgba(95, 99, 104, 0.14)";
export const GRID_ROOT_SCROLLBAR_THUMB_COLOR = "rgba(95, 99, 104, 0.58)";
export const GRID_ROOT_SCROLLBAR_CORNER_COLOR = "rgba(95, 99, 104, 0.18)";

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
  if (scrollbarModel.corner) {
    ctx.fillStyle = GRID_ROOT_SCROLLBAR_CORNER_COLOR;
    ctx.fillRect(
      scrollbarModel.corner.left,
      scrollbarModel.corner.top,
      scrollbarModel.corner.width,
      scrollbarModel.corner.height,
    );
  }
}

function paintGridRootScrollbarAxis(
  ctx: GridCanvasContext2D,
  scrollbar: GridRootScrollbarAxisModel,
) {
  ctx.fillStyle = GRID_ROOT_SCROLLBAR_TRACK_COLOR;
  ctx.fillRect(
    scrollbar.track.left,
    scrollbar.track.top,
    scrollbar.track.width,
    scrollbar.track.height,
  );
  ctx.fillStyle = GRID_ROOT_SCROLLBAR_THUMB_COLOR;
  ctx.fillRect(
    scrollbar.thumb.left,
    scrollbar.thumb.top,
    scrollbar.thumb.width,
    scrollbar.thumb.height,
  );
}
