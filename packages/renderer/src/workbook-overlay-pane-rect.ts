import type { CellRenderPane, GridRenderTransaction } from "./transaction";
import type { GridRootScrollbarModel } from "./grid-root-scrollbar-model";

/** Pane-local overlay clipping also reserves the canvas scrollbar tracks. */
export function getWorkbookOverlayPaneRect(pane: CellRenderPane, transaction: GridRenderTransaction, scrollbars?: GridRootScrollbarModel) {
  const rect = pane.viewportRect;
  const right = Math.min(rect.left + rect.width, scrollbars?.vertical?.track.left ?? Infinity);
  const bottom = Math.min(rect.top + rect.height, scrollbars?.horizontal?.track.top ?? Infinity);
  return {left: rect.left - transaction.sheetSurfaceRect.left, top: rect.top - transaction.sheetSurfaceRect.top,
    width: Math.max(0, right - rect.left), height: Math.max(0, bottom - rect.top)};
}
