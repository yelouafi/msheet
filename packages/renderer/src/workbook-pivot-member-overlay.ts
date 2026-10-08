import {getWorkbookPivotMemberReadModels, type WorkbookSessionSnapshot} from "@msheet/session/runtime";
import {getCellLayoutRect, type GridLayoutMetrics} from "@msheet/grid-layout";
import {ownData} from "@msheet/core/owned-data";
import type {GridRenderTransaction} from "./transaction";
import type {GridRootScrollbarModel} from "./grid-root-scrollbar-model";
import {getWorkbookOverlayPaneRect} from "./workbook-overlay-pane-rect";
export function createWorkbookPivotMemberOverlays(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel) {
  return ownData(transaction.cellPanes.flatMap(pane => {
    const window = pane.window;
    if (window.rowEnd < window.rowStart || window.colEnd < window.colStart) return [];
    const models = getWorkbookPivotMemberReadModels(snapshot, {start: {row: window.rowStart, col: window.colStart}, end: {row: window.rowEnd, col: window.colEnd}});
    const paneRect = getWorkbookOverlayPaneRect(pane, transaction, scrollbars);
    return models.flatMap(model => {
      const cell = getCellLayoutRect(layout, {row: model.row, col: model.col});
      if (!cell || cell.width <= 0 || cell.height <= 0) return [];
      const size = 16, buttonRect = {left: cell.left - pane.sheetViewport.left + 8,
        top: cell.top - pane.sheetViewport.top + (cell.height - size) / 2, width: size, height: size};
      if (buttonRect.left < 0 || buttonRect.top < 0 || buttonRect.left + size > paneRect.width || buttonRect.top + size > paneRect.height) return [];
      return [{id: JSON.stringify([model.pivotId, model.axis, model.memberId, model.row, model.col, pane.id]), paneRect, buttonRect, readModel: model}];
    });
  }));
}
export type WorkbookPivotMemberOverlayViewModel = ReturnType<typeof createWorkbookPivotMemberOverlays>[number];
