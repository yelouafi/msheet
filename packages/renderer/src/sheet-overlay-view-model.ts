import type { LayoutRect } from "@msheet/grid-layout";
import {
  getGridOverlayViewportRect,
  type GridOverlayHitTarget,
} from "./grid-hit-testing";
import type { GridRenderTransaction } from "./transaction";

export function getSheetOverlayHostLocalRect(
  renderTransaction: GridRenderTransaction,
  target: GridOverlayHitTarget,
): LayoutRect | null {
  const viewportRect = getGridOverlayViewportRect(renderTransaction, target);
  if (!viewportRect) return null;

  return {
    ...viewportRect,
    left: viewportRect.left - renderTransaction.sheetSurfaceRect.left,
    top: viewportRect.top - renderTransaction.sheetSurfaceRect.top,
  };
}
