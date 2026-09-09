import { getWorkbookFilterHeadersReadModel, type WorkbookSessionSnapshot } from "@msheet/session/runtime";
import { getCellLayoutRect, type GridLayoutMetrics } from "@msheet/grid-layout";
import { getSheetOverlayPane, type GridRenderTransaction } from "./transaction";
import type { GridRootScrollbarModel } from "./grid-root-scrollbar-model";
import { getWorkbookOverlayPaneRect } from "./workbook-overlay-pane-rect";

export function createWorkbookTableFilterOverlays(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics,
  transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel) {
  return getWorkbookFilterHeadersReadModel(snapshot).flatMap(readModel => {
    const cell = getCellLayoutRect(layout, readModel.cell);
    if (!cell || cell.width <= 0 || cell.height <= 0) return [];
    const pane = getSheetOverlayPane(transaction, cell);
    if (!pane) return [];
    const paneRect = getWorkbookOverlayPaneRect(pane, transaction, scrollbars), size = Math.min(18, cell.width, cell.height);
    const buttonRect = {left: cell.left - pane.sheetViewport.left + cell.width - size - 1,
      top: cell.top - pane.sheetViewport.top + (cell.height - size) / 2, width: size, height: size};
    if (buttonRect.left >= paneRect.width || buttonRect.top >= paneRect.height
      || buttonRect.left + size <= 0 || buttonRect.top + size <= 0) return [];
    return [{id: readModel.id, readModel, paneRect, buttonRect}];
  });
}
export type WorkbookTableFilterOverlayViewModel = ReturnType<typeof createWorkbookTableFilterOverlays>[number];
