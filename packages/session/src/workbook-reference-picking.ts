import { isFormulaInput, buildFormulaRangeReferenceLabel, buildFormulaReferenceLabel, startFormulaReferenceEdit, serializeSheetName,
  type FormulaReferenceLabelContext } from "@msheet/formula-language";
import { resolveMergeAnchor } from "@msheet/core/merges";
import type { CellCoord } from "@msheet/core/types";
import type { WorkbookSessionSnapshot } from "./workbook-session";
import { resolveFormulaDialect } from "@msheet/formula/dialect";
import { coordToLabel } from "@msheet/core/cell-address";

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
  // Formula-language label builders are read-only; their option types predate
  // immutable snapshots. Names and structured references retain their rules.
  const context: FormulaReferenceLabelContext = {editingSheetId: edit.sheetId, editingCell: edit.cell,
    sheets: Object.fromEntries(snapshot.workbook.sheets.map(sheet => [sheet.id, {name: sheet.name}])),
    namedRanges: snapshot.workbook.namedRanges as FormulaReferenceLabelContext["namedRanges"],
    tables: snapshot.workbook.tables as FormulaReferenceLabelContext["tables"]};
  const prefix = sheetId === edit.sheetId ? "" : `${serializeSheetName(sheet.name)}!`;
  const rangeStart = axis === "row" ? {row: anchor.row, col: 0} : {row: 0, col: anchor.col};
  const rangeEnd = axis === "row" ? {row: target.row, col: sheet.columns - 1} : {row: sheet.rows - 1, col: target.col};
  const label = axis ? `${prefix}${coordToLabel(rangeStart)}:${coordToLabel(rangeEnd)}` : anchor.row === target.row && anchor.col === target.col
    ? snapshot.workbook.pivotFormulaReference(sheetId, target, edit.sheetId) ?? buildFormulaReferenceLabel(target, sheetId, context)
    : buildFormulaRangeReferenceLabel(anchor, target, sheetId, context);
  const result = startFormulaReferenceEdit({value: edit.input, label, target: anchor, current: target, sheetId,
    selectionStart: edit.selectionStart, selectionEnd: edit.selectionEnd, activeState: previous});
  return {...result, referenceState: {...result.referenceState, ...(axis ? {axis} : {})}};
}
