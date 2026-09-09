import {getWorkbookValidationControlReadModel, type WorkbookSessionSnapshot} from "@msheet/session/runtime";
import {getBoundsLayoutRect, type GridLayoutMetrics} from "@msheet/grid-layout";
import {ownData} from "@msheet/core/owned-data";
import {getSheetOverlayPane, type GridRenderTransaction} from "./transaction";
import type {GridRootScrollbarModel} from "./grid-root-scrollbar-model";
import {getWorkbookOverlayPaneRect} from "./workbook-overlay-pane-rect";

export function createWorkbookValidationControlOverlay(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics,
  transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel) {
  const readModel = getWorkbookValidationControlReadModel(snapshot);
  if (!readModel) return null;
  const cell = getBoundsLayoutRect(layout, readModel.bounds);
  if (!cell || cell.width <= 0 || cell.height <= 0) return null;
  const pane = getSheetOverlayPane(transaction, {...cell, left: cell.left + cell.width - 1, width: 1});
  if (!pane) return null;
  const clip = getWorkbookOverlayPaneRect(pane, transaction, scrollbars);
  const width = Math.min(22, cell.width), height = Math.min(24, cell.height), surface = transaction.sheetSurfaceRect;
  const right = (scrollbars.vertical?.track.left ?? surface.left + surface.width) - surface.left;
  const bottom = (scrollbars.horizontal?.track.top ?? surface.top + surface.height) - surface.top;
  const paneRect = {...clip, width: Math.max(0, Math.min(right - clip.left, clip.width + (pane.frozenColumns ? width + 1 : 0)))};
  const buttonRect = {left: cell.left - pane.sheetViewport.left + cell.width + 1,
    top: cell.top - pane.sheetViewport.top + (cell.height - height) / 2, width, height};
  const visibleRect = readModel.kind === "list" ? buttonRect : {
    left: cell.left - pane.sheetViewport.left, top: cell.top - pane.sheetViewport.top, width: cell.width, height: cell.height,
  };
  if (visibleRect.left >= paneRect.width || visibleRect.top >= paneRect.height
    || visibleRect.left + visibleRect.width <= 0 || visibleRect.top + visibleRect.height <= 0) return null;
  const anchor = {left: paneRect.left + Math.min(buttonRect.left, paneRect.width), top: paneRect.top + buttonRect.top};
  const place = (requestedHeight: number) => {
    const width = Math.min(240, right), height = Math.min(requestedHeight, bottom);
    const below = anchor.top + buttonRect.height + 2;
    return {left: Math.max(0, Math.min(anchor.left, right - width)),
      top: Math.max(0, Math.min(below + height > bottom ? anchor.top - height - 2 : below, bottom - height)), width, maxHeight: height};
  };
  return ownData({id: readModel.id, readModel, paneRect, buttonRect,
    menuRect: place(Math.min(256, readModel.options.length * 28 + 8)), messageRect: place(96)});
}
export type WorkbookValidationControlOverlayViewModel = ReturnType<typeof createWorkbookValidationControlOverlay>;
