import { getFormulaInputParts } from "@msheet/formula-language";
import { resolveFormulaDialect } from "@msheet/formula/dialect";
import { ownData } from "@msheet/core/owned-data";
import { getWorkbookCellReadModel } from "./workbook-cell-read-model";
import { getWorkbookFormulaAssistReadModel } from "./workbook-formula-assist";
import { getWorkbookFormulaReferencesReadModel } from "./workbook-formula-references";
import type { WorkbookSessionSnapshot } from "./workbook-session";

/** Text, formatting and formula meaning for the active editor; no placement. */
export function getWorkbookEditorReadModel(snapshot: WorkbookSessionSnapshot) {
  const edit = snapshot.editing;
  if (!edit || edit.sheetId !== snapshot.activeSheetId) return null;
  const sheet = snapshot.workbook.sheets.find(sheet => sheet.id === edit.sheetId && sheet.visibility === "visible");
  if (!sheet || edit.cell.row >= sheet.rows || edit.cell.col >= sheet.columns) return null;
  const cell = getWorkbookCellReadModel(snapshot, edit.cell, edit.sheetId);
  if (cell.hidden) return null;
  const references = getWorkbookFormulaReferencesReadModel(snapshot), assist = getWorkbookFormulaAssistReadModel(snapshot);
  const parts = getFormulaInputParts(edit.input), segments: {text: string; color?: string}[] = [];
  if (parts && references.status === "available" && references.refs.length) {
    segments.push({text: edit.input.slice(0, parts.prefixIndex + 1)});
    let position = 0;
    for (const ref of references.refs) {
      // Multiple named areas share one source occurrence. Color its text once.
      if (ref.start < position) continue;
      if (ref.start > position) segments.push({text: parts.expression.slice(position, ref.start)});
      segments.push({text: parts.expression.slice(ref.start, ref.end), color: ref.color});
      position = ref.end;
    }
    if (position < parts.expression.length) segments.push({text: parts.expression.slice(position)});
  } else segments.push({text: edit.input});
  return ownData({edit, cell, referencesStatus: references.status, assistStatus: assist.status,
    formulaAssist: {argumentSeparator: resolveFormulaDialect(snapshot.workbook.settings).argumentSeparator,
      refTextSegments: segments,
      autocomplete: {activeIndex: assist.status === "available" ? assist.autocompleteIndex : -1,
        result: assist.status === "available" ? assist.result.autocomplete : null},
      signatureHelp: {activeOptionIndex: assist.status === "available" ? assist.signatureOptionIndex : -1,
        result: assist.status === "available" ? assist.result.signature : null}}});
}
export type WorkbookEditorReadModel = NonNullable<ReturnType<typeof getWorkbookEditorReadModel>>;
