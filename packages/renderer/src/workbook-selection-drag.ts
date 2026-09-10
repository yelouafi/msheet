import {getCellAtSheetPoint} from "@msheet/grid-layout";
import type { createWorkbookGridFrame } from "./workbook-grid-frame";
import { getGridCellAtPoint, type GridHitTestPoint } from "./grid-hit-testing";
import type { GridViewportState } from "./grid-viewport-state";

/** A bounded clock step; the browser owns scheduling, renderer owns scroll and hit geometry. */
export function getWorkbookSelectionDragStep(frame: ReturnType<typeof createWorkbookGridFrame>, viewport: GridViewportState,
  point: GridHitTestPoint, axis: "row" | "column" | "both", elapsedMs: number) {
  if (![point.x, point.y, elapsedMs].every(Number.isFinite) || elapsedMs < 0) return null;
  const transaction = frame.frame.renderTransaction;
  const pane = transaction.splitPane?.enabled ? transaction.cellPanes.find(pane => pane.splitPaneId === transaction.splitPane!.activePaneId) : undefined;
  const surface = pane?.viewportRect ?? transaction.sheetSurfaceRect;
  const right = Math.min(frame.scrollbarModel.vertical?.track.left ?? Infinity, surface.left + surface.width);
  const bottom = Math.min(frame.scrollbarModel.horizontal?.track.top ?? Infinity, surface.top + surface.height);
  if (right <= surface.left || bottom <= surface.top) return null;
  const step = (position: number, low: number, high: number) => {
    const distance = position < low ? position - low : position >= high ? position - high : 0;
    return distance === 0 ? 0 : Math.sign(distance) * Math.min(1200, 120 + Math.abs(distance) * 12) * Math.min(50, elapsedMs) / 1000;
  };
  const scrollLeft = Math.max(0, Math.min(frame.scrollbarModel.horizontal?.maxScroll ?? 0,
    viewport.scrollLeft + (axis === "row" ? 0 : step(point.x, surface.left, right))));
  const scrollTop = Math.max(0, Math.min(frame.scrollbarModel.vertical?.maxScroll ?? 0,
    viewport.scrollTop + (axis === "column" ? 0 : step(point.y, surface.top, bottom))));
  const scroll = {scrollLeft, scrollTop};
  const clamped = {x: Math.max(surface.left, Math.min(right - 0.01, point.x)), y: Math.max(surface.top, Math.min(bottom - 0.01, point.y))};
  const cell = pane ? getCellAtSheetPoint(frame.frame.layout, scrollLeft + clamped.x - surface.left, scrollTop + clamped.y - surface.top, true) : getGridCellAtPoint({layout: frame.frame.layout, renderTransaction: frame.frame.renderTransaction, viewport: scroll, clampToGrid: true,
    point: clamped});
  return {scroll, cell};
}
