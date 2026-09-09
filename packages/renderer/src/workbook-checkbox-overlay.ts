import { getWorkbookCellReadModels, type WorkbookSessionSnapshot } from "@msheet/session/runtime";
import { ownData } from "@msheet/core/owned-data";
import { getBoundsLayoutRect, type GridLayoutMetrics } from "@msheet/grid-layout";
import type { GridRenderTransaction } from "./transaction";
import type { GridRootScrollbarModel } from "./grid-root-scrollbar-model";
import { getWorkbookOverlayPaneRect } from "./workbook-overlay-pane-rect";

/** Pane wrappers clip their local buttons; React needs no sheet geometry. */
export function createWorkbookCheckboxOverlays(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, transaction: GridRenderTransaction, scrollbars?: GridRootScrollbarModel) {
  const sheetId = snapshot.activeSheetId;
  return ownData(transaction.cellPanes.flatMap(pane => {
    const window = pane.window;
    if (window.rowEnd < window.rowStart || window.colEnd < window.colStart) return [];
    const models = getWorkbookCellReadModels(snapshot, {topLeft: {row: window.rowStart, col: window.colStart},
      bottomRight: {row: window.rowEnd, col: window.colEnd}}, sheetId);
    const paneRect = getWorkbookOverlayPaneRect(pane, transaction, scrollbars);
    return models.flatMap(model => {
      if (!model.checkbox || model.checkbox.state === "invalid" || model.isEditing || model.hidden) return [];
      const rect = getBoundsLayoutRect(layout, model.bounds);
      if (!rect || rect.width <= 0 || rect.height <= 0) return [];
      const size = Math.max(14, Math.min(18, rect.height - 4));
      const buttonRect = {left: rect.left - pane.sheetViewport.left + (rect.width - size) / 2,
        top: rect.top - pane.sheetViewport.top + (rect.height - size) / 2, width: size, height: size};
      if (buttonRect.left >= paneRect.width || buttonRect.top >= paneRect.height
        || buttonRect.left + size <= 0 || buttonRect.top + size <= 0) return [];
      return [{id: JSON.stringify([sheetId, model.anchor.row, model.anchor.col, pane.id]), kind: "checkbox" as const,
        paneId: pane.id, paneRect, buttonRect, readModel: model.checkbox}];
    });
  }));
}
export type WorkbookCheckboxOverlayViewModel = ReturnType<typeof createWorkbookCheckboxOverlays>[number];
