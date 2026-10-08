import {getWorkbookActivePivotReport, type WorkbookSessionSnapshot} from "@msheet/session/runtime";
import {getBoundsLayoutRect, type GridLayoutMetrics} from "@msheet/grid-layout";
import {ownData} from "@msheet/core/owned-data";
import type {GridRenderTransaction} from "./transaction";
import type {GridRootScrollbarModel} from "./grid-root-scrollbar-model";
import {getWorkbookOverlayPaneRect} from "./workbook-overlay-pane-rect";

/** Draw the true report edges in each clipped pane, never a border at a seam. */
export function createWorkbookPivotOutline(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel) {
  const report = getWorkbookActivePivotReport(snapshot);
  if (!report?.range) return [];
  const bounds = getBoundsLayoutRect(layout, {topLeft: report.range.start, bottomRight: report.range.end});
  if (!bounds || bounds.width <= 0 || bounds.height <= 0) return [];
  return ownData(transaction.cellPanes.flatMap(pane => {
    const paneRect = getWorkbookOverlayPaneRect(pane, transaction, scrollbars);
    const rect = {...bounds, left: bounds.left - pane.sheetViewport.left, top: bounds.top - pane.sheetViewport.top};
    if (rect.left >= paneRect.width || rect.top >= paneRect.height || rect.left + rect.width <= 0 || rect.top + rect.height <= 0) return [];
    return [{id: JSON.stringify([report.id, pane.id]), paneRect, rect}];
  }));
}
