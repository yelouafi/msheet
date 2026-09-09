import {getCellLayoutRect, type GridLayoutMetrics} from "@msheet/grid-layout";
import type {SheetObjectAnchor} from "@msheet/core/types";
import type {GridRenderTransaction} from "./transaction";
import type {GridRootScrollbarModel} from "./grid-root-scrollbar-model";
import {getSheetOverlayHostLocalRect} from "./sheet-overlay-view-model";
export function createWorkbookObjectOverlayHost(revision: number, transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel, zoom: number) {
  const gestureKey = JSON.stringify([revision, zoom, transaction.cellPanes.map(pane => [pane.sheetViewport, pane.viewportRect])]);
  const surface = transaction.sheetSurfaceRect;
  const clipRect = {left: 0, top: 0,
    width: (scrollbars.vertical?.track.left ?? surface.left + surface.width) - surface.left,
    height: (scrollbars.horizontal?.track.top ?? surface.top + surface.height) - surface.top};
  return {gestureKey, clipRect};
}
export function placeWorkbookObject(anchor: SheetObjectAnchor, layout: GridLayoutMetrics, transaction: GridRenderTransaction, clipRect: {width: number; height: number}, zoom: number) {
    const cell = getCellLayoutRect(layout, anchor.cell);
    if (!cell) return null;
    const sheetRect = {left: cell.left + anchor.offsetX * zoom, top: cell.top + anchor.offsetY * zoom,
      width: anchor.width * zoom, height: anchor.height * zoom};
    const rect = getSheetOverlayHostLocalRect(transaction, {rect: sheetRect,
      stickyX: anchor.cell.col < transaction.freeze.frozenColumns, stickyY: anchor.cell.row < transaction.freeze.frozenRows});
    if (!rect || rect.left >= clipRect.width || rect.top >= clipRect.height || rect.left + rect.width <= 0 || rect.top + rect.height <= 0) return null;
  return {rect, sheetRect};
}
