import { getWorkbookEditorReadModel, type WorkbookSessionSnapshot } from "@msheet/session/runtime";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import { getSheetOverlayPane, type GridRenderTransaction } from "./transaction";
import { createGridCellEditorOverlayViewModel } from "./cell-editor-overlay-view-model";
import type { GridRootScrollbarModel } from "./grid-root-scrollbar-model";
import { getWorkbookOverlayPaneRect } from "./workbook-overlay-pane-rect";

export function createWorkbookEditorOverlay(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, transaction: GridRenderTransaction, scale = 1, scrollbars?: GridRootScrollbarModel) {
  const model = getWorkbookEditorReadModel(snapshot);
  if (!model) return null;
  const source = {sheetId: model.edit.sheetId, editingCell: {...model.edit.cell},
    bounds: {topLeft: {...model.cell.bounds.topLeft}, bottomRight: {...model.cell.bounds.bottomRight}}, cell: model.cell.cell, defaultTextColor: model.cell.defaultTextColor,
    formulaAssist: {...model.formulaAssist, autocomplete: {...model.formulaAssist.autocomplete,
      result: model.formulaAssist.autocomplete.result ? {...model.formulaAssist.autocomplete.result,
        suggestions: model.formulaAssist.autocomplete.result.suggestions.map(item => ({...item}))} : null}}};
  const editor = createGridCellEditorOverlayViewModel({layout, renderTransaction: transaction, source, scale});
  if (!editor) return null;
  const pane = getSheetOverlayPane(transaction, editor.anchorRect);
  if (!pane) return null;
  return {...editor, clipRect: getWorkbookOverlayPaneRect(pane, transaction, scrollbars)};
}
