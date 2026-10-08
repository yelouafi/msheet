import {resolveFormulaDialect} from "@msheet/formula/dialect";
import {resolveMergeAnchor} from "@msheet/core/merges";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookNameBoxReadModel} from "./workbook-name-box";
import {getWorkbookFormulaAssistReadModel} from "./workbook-formula-assist";

/** Formula-bar content follows the edit origin even while reference picking
 * navigates to another sheet. Browser focus and sizing remain host concerns. */
export function getWorkbookFormulaBarReadModel(snapshot: WorkbookSessionSnapshot) {
  const edit = snapshot.editing;
  const sheetId = edit?.sheetId ?? snapshot.activeSheetId;
  const cell = edit?.cell ?? resolveMergeAnchor(snapshot.workbook.sheet(sheetId), snapshot.selection.activeCell);
  return ownData({sheetId, cell, input: edit?.input ?? snapshot.workbook.cellEditorInput(sheetId, cell),
    editing: !!edit, readOnly: edit?.status === "committing", nameBox: getWorkbookNameBoxReadModel(snapshot),
    argumentSeparator: resolveFormulaDialect(snapshot.workbook.settings).argumentSeparator,
    assist: getWorkbookFormulaAssistReadModel(snapshot)});
}
