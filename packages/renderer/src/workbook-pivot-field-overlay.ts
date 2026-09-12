import {getWorkbookPivotFieldHeaderReadModels, type WorkbookSessionSnapshot} from "@msheet/session/runtime";
import {getCellLayoutRect, type GridLayoutMetrics} from "@msheet/grid-layout";
import {ownData} from "@msheet/core/owned-data";
import type {GridRenderTransaction} from "./transaction";
import type {GridRootScrollbarModel} from "./grid-root-scrollbar-model";
import {getWorkbookOverlayPaneRect} from "./workbook-overlay-pane-rect";
export function createWorkbookPivotFieldOverlays(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel) {
  return ownData(transaction.cellPanes.flatMap(pane => {
    const window = pane.window;
    if (window.rowEnd < window.rowStart || window.colEnd < window.colStart) return [];
    let models: ReturnType<typeof getWorkbookPivotFieldHeaderReadModels>;
    // Optional field controls must not prevent the grid or charts from drawing
    // when inspector metadata is unavailable or exceeds its read budget.
    try {models = getWorkbookPivotFieldHeaderReadModels(snapshot, {start: {row: window.rowStart, col: window.colStart}, end: {row: window.rowEnd, col: window.colEnd}});}
    catch {return [];}
    const paneRect = getWorkbookOverlayPaneRect(pane, transaction, scrollbars);
    return models.flatMap(model => {
      const cell = getCellLayoutRect(layout, {row: model.row, col: model.col});
      if (!cell || cell.width < 26 || cell.height <= 0) return [];
      const height = Math.min(24, cell.height), buttonRect = {left: cell.left - pane.sheetViewport.left + cell.width - 25,
        top: cell.top - pane.sheetViewport.top + (cell.height - height) / 2, width: 24, height};
      if (buttonRect.left < 0 || buttonRect.top < 0 || buttonRect.left + buttonRect.width > paneRect.width || buttonRect.top + height > paneRect.height) return [];
      return [{id: JSON.stringify([model.pivotId, model.axis, model.row, model.col, pane.id]), paneRect, buttonRect, readModel: model}];
    });
  }));
}
export type WorkbookPivotFieldOverlayViewModel = ReturnType<typeof createWorkbookPivotFieldOverlays>[number];
