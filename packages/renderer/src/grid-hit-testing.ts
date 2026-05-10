import type { CellCoord } from "@msheet/core/types";
import {
  getCellAtSheetPoint,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import {
  getSheetPointFromSurfacePoint,
  type GridRenderTransaction,
  type RenderViewport,
  type SheetPoint,
} from "./transaction";

export interface GridHitTestPoint {
  x: number;
  y: number;
}

export interface GridSheetPointInput {
  point: GridHitTestPoint;
  renderTransaction: GridRenderTransaction;
  viewport?: Pick<RenderViewport, "scrollLeft" | "scrollTop">;
}

export interface GridCellHitTestInput extends GridSheetPointInput {
  clampToGrid?: boolean;
  layout: GridLayoutMetrics;
}

export interface GridOverlayHitTarget {
  rect: LayoutRect;
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX?: boolean;
  stickyY?: boolean;
}

export interface GridOverlayHitTestInput {
  point: GridHitTestPoint;
  renderTransaction: GridRenderTransaction;
  target: GridOverlayHitTarget;
}

export function getSheetPointFromGridPoint({
  point,
  renderTransaction,
  viewport,
}: GridSheetPointInput): SheetPoint {
  return getSheetPointFromSurfacePoint(
    renderTransaction,
    point.x - renderTransaction.sheetSurfaceRect.left,
    point.y - renderTransaction.sheetSurfaceRect.top,
    { viewport },
  );
}

export function getGridCellAtPoint({
  clampToGrid = false,
  layout,
  point,
  renderTransaction,
  viewport,
}: GridCellHitTestInput): CellCoord | null {
  const sheetPoint = getSheetPointFromGridPoint({ point, renderTransaction, viewport });
  return getCellAtSheetPoint(layout, sheetPoint.x, sheetPoint.y, clampToGrid);
}

export function getGridOverlayViewportRect(
  renderTransaction: GridRenderTransaction,
  target: GridOverlayHitTarget,
): LayoutRect | null {
  const stickyX = target.stickyX === true;
  const stickyY = target.stickyY === true;
  const pane = renderTransaction.cellPanes.find((candidate) =>
    candidate.frozenColumns === stickyX && candidate.frozenRows === stickyY
  );
  if (!pane) return null;

  return {
    ...target.rect,
    left: pane.viewportRect.left +
      target.rect.left -
      pane.sheetViewport.left -
      (stickyX ? target.stickyLeftOffset ?? 0 : 0),
    top: pane.viewportRect.top +
      target.rect.top -
      pane.sheetViewport.top -
      (stickyY ? target.stickyTopOffset ?? 0 : 0),
  };
}

export function hitTestGridOverlay({
  point,
  renderTransaction,
  target,
}: GridOverlayHitTestInput): boolean {
  const viewportRect = getGridOverlayViewportRect(renderTransaction, target);
  return !!viewportRect && isPointInsideLayoutRect(point, viewportRect);
}

function isPointInsideLayoutRect(
  point: GridHitTestPoint,
  rect: LayoutRect,
): boolean {
  return (
    point.x >= rect.left &&
    point.x <= rect.left + rect.width &&
    point.y >= rect.top &&
    point.y <= rect.top + rect.height
  );
}
