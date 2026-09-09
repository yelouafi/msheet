import { getWorkbookTableTotalReadModel, type WorkbookSessionSnapshot } from "@msheet/session/runtime";
import { getCellLayoutRect, type GridLayoutMetrics } from "@msheet/grid-layout";
import { getSheetOverlayPane, type GridRenderTransaction } from "./transaction";
import type { GridRootScrollbarModel } from "./grid-root-scrollbar-model";
import { getWorkbookOverlayPaneRect } from "./workbook-overlay-pane-rect";

export function createWorkbookTableTotalOverlay(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics,
  transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel) {
  const readModel = getWorkbookTableTotalReadModel(snapshot);
  if (!readModel) return null;
  const cell = getCellLayoutRect(layout, readModel.cell);
  if (!cell || cell.width <= 0 || cell.height <= 0) return null;
  const pane = getSheetOverlayPane(transaction, cell);
  if (!pane) return null;
  const clip = getWorkbookOverlayPaneRect(pane, transaction, scrollbars);
  const width = Math.min(22, cell.width), height = Math.min(24, cell.height);
  // The picker sits beside the value, including just outside a frozen column.
  const right = (scrollbars.vertical?.track.left ?? transaction.sheetSurfaceRect.left + transaction.sheetSurfaceRect.width)
    - transaction.sheetSurfaceRect.left;
  const paneRect = {...clip, width: Math.max(0, Math.min(right - clip.left, clip.width + (pane.frozenColumns ? width + 1 : 0)))};
  const buttonRect = {left: cell.left - pane.sheetViewport.left + cell.width + 1,
    top: cell.top - pane.sheetViewport.top + (cell.height - height) / 2, width, height};
  if (buttonRect.left >= paneRect.width || buttonRect.top >= paneRect.height
    || buttonRect.left + width <= 0 || buttonRect.top + height <= 0) return null;
  return {id: readModel.id, readModel, paneRect, buttonRect};
}
export type WorkbookTableTotalOverlayViewModel = ReturnType<typeof createWorkbookTableTotalOverlay>;
