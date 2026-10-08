import {getWorkbookPivotReportFilterHeaders, type WorkbookSessionSnapshot} from "@msheet/session/runtime";
import {getCellLayoutRect, type GridLayoutMetrics} from "@msheet/grid-layout";
import {ownData} from "@msheet/core/owned-data";
import type {GridRenderTransaction} from "./transaction";
import type {GridRootScrollbarModel} from "./grid-root-scrollbar-model";
import {getWorkbookOverlayPaneRect} from "./workbook-overlay-pane-rect";

export function createWorkbookPivotReportFilterOverlays(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel) {
  return ownData(transaction.cellPanes.flatMap(pane => {
    const window = pane.window;
    if (window.rowEnd < window.rowStart || window.colEnd < window.colStart) return [];
    let headers: ReturnType<typeof getWorkbookPivotReportFilterHeaders>;
    try {headers = getWorkbookPivotReportFilterHeaders(snapshot, {start: {row: window.rowStart, col: window.colStart}, end: {row: window.rowEnd, col: window.colEnd}});}
    catch {return [];}
    const paneRect = getWorkbookOverlayPaneRect(pane, transaction, scrollbars), counts = new Map<string, number>();
    return headers.flatMap(model => {
      const index = counts.get(model.pivotId) ?? 0; counts.set(model.pivotId, index + 1);
      const cell = getCellLayoutRect(layout, {row: model.range.start.row, col: model.range.end.col});
      if (!cell || cell.height <= 0) return [];
      const height = Math.min(24, cell.height), buttonRect = {left: cell.left - pane.sheetViewport.left + cell.width - 25 - index * 26,
        top: cell.top - pane.sheetViewport.top + (cell.height - height) / 2, width: 24, height};
      if (buttonRect.left < 0 || buttonRect.top < 0 || buttonRect.left + 24 > paneRect.width || buttonRect.top + height > paneRect.height) return [];
      return [{id: JSON.stringify([model.pivotId, model.filterId, pane.id]), paneRect, buttonRect, readModel: model}];
    });
  }));
}
export type WorkbookPivotReportFilterOverlayViewModel = ReturnType<typeof createWorkbookPivotReportFilterOverlays>[number];
