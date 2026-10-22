import { isFormulaInput, startFormulaReferenceEdit, serializeSheetName } from "@msheet/formula-language";
import { resolveMergeAnchor } from "@msheet/core/merges";
import type { CellCoord } from "@msheet/core/types";
import type { WorkbookSessionSnapshot } from "./workbook-session";
import { resolveFormulaDialect } from "@msheet/formula/dialect";
import { coordToLabel } from "@msheet/core/cell-address";
import { formatWorkbookReferenceLabel } from "./workbook-reference-pick";

export function canPickWorkbookFormulaReference(snapshot: WorkbookSessionSnapshot): boolean {
  const edit = snapshot.editing;
  if (!edit || edit.status !== "editing" || !isFormulaInput(edit.input)) return false;
  if (edit.reference) return true;
  if (edit.selectionStart !== edit.selectionEnd || edit.selectionEnd !== edit.input.length) return false;
  let quote = "", brackets = 0;
  for (let index = 0; index < edit.input.length; index++) {
    const char = edit.input[index];
    if (quote) {
      if (char === quote) {
        if (edit.input[index + 1] === quote) index++;
        else quote = "";
      }
    } else if (char === '"' || char === "'") quote = char;
    else if (char === "[") brackets++;
    else if (char === "]") brackets = Math.max(0, brackets - 1);
  }
  if (quote || brackets) return false;
  const separator = resolveFormulaDialect(snapshot.workbook.settings).argumentSeparator;
  const last = edit.input.trimEnd().slice(-1);
  return last !== "" && (`=+-*/(&><:${separator}`).includes(last);
}

export function prepareWorkbookReferencePick(snapshot: WorkbookSessionSnapshot, sheetId: string, coord: Readonly<CellCoord>, extend: boolean, axis?: "row" | "column") {
  const edit = snapshot.editing;
  if (!edit || edit.status !== "editing" || !isFormulaInput(edit.input)) return null;
  const sheet = snapshot.workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
  if (!sheet || !Number.isSafeInteger(coord.row) || !Number.isSafeInteger(coord.col) || coord.row < 0 || coord.col < 0
    || coord.row >= sheet.rows || coord.col >= sheet.columns) return null;
  if (axis !== undefined && axis !== "row" && axis !== "column") return null;
  const target = axis ? {...coord} : resolveMergeAnchor(snapshot.workbook.sheet(sheetId), coord);
  const previous = edit.reference;
  const anchor = extend && previous?.sheetId === sheetId && previous.axis === axis && previous.anchor ? previous.anchor : target;
  const prefix = sheetId === edit.sheetId ? "" : `${serializeSheetName(sheet.name)}!`;
  const rangeStart = axis === "row" ? {row: anchor.row, col: 0} : {row: 0, col: anchor.col};
  const rangeEnd = axis === "row" ? {row: target.row, col: sheet.columns - 1} : {row: sheet.rows - 1, col: target.col};
  const label = axis ? `${prefix}${coordToLabel(rangeStart)}:${coordToLabel(rangeEnd)}`
    : formatWorkbookReferenceLabel(snapshot.workbook, {mode: "formula", ownerSheetId: edit.sheetId, sheetId, start: anchor, end: target, editingCell: edit.cell});
  const result = startFormulaReferenceEdit({value: edit.input, label, target: anchor, current: target, sheetId,
    selectionStart: edit.selectionStart, selectionEnd: edit.selectionEnd, activeState: previous});
  return {...result, referenceState: {...result.referenceState, ...(axis ? {axis} : {})}};
}
