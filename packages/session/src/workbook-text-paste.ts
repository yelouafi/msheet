import { ClipboardTextLimitError, parseTSV } from "./clipboard-text";
import { createOwnedArrayBuilder, ownData } from "@msheet/core/owned-data";
import { normalizeBounds } from "@msheet/core/bounds";
import {CalculationLimitError, type WorkbookSnapshot, type CommandRejection} from "@msheet/workbook-runtime";
import type { CellCoord } from "@msheet/core/types";

// Bound transport parsing before allocating a command. Runtime calculation
// budgets independently constrain command preparation and formula evaluation.
export const WORKBOOK_TEXT_PASTE_MAX_LENGTH = 16_000_000;
// Copy is a synchronous read/serialization operation with its own bound.
export const WORKBOOK_TEXT_COPY_MAX_LENGTH = 8_000_000;
export const WORKBOOK_TEXT_PASTE_MAX_FIELDS = 250_000;

export function prepareWorkbookTextPaste(workbook: WorkbookSnapshot, sheetId: string, start: Readonly<CellCoord>, text: string) {
  const reject = (code: string, message: string): CommandRejection => ({status: "rejected", code, message});
  if (typeof text !== "string") return reject("invalidClipboardText", "Expected clipboard text.");
  if (text.length > WORKBOOK_TEXT_PASTE_MAX_LENGTH) return reject("clipboardLimit", "Clipboard text exceeds the paste limit.");
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
  if (!sheet || !Number.isSafeInteger(start.row) || !Number.isSafeInteger(start.col) || start.row < 0 || start.col < 0
    || start.row >= sheet.rows || start.col >= sheet.columns) return reject("invalidPasteTarget", "The paste target is no longer available.");
  let rows: string[][];
  try {rows = parseTSV(text, WORKBOOK_TEXT_PASTE_MAX_FIELDS);}
  catch (error) {
    if (error instanceof ClipboardTextLimitError) return reject("clipboardLimit", error.message);
    throw error;
  }
  if (!rows.length) return {status: "empty" as const};
  let count = 0, columns = 0;
  for (const row of rows) {
    count += row.length; columns = Math.max(columns, row.length);
    if (count > WORKBOOK_TEXT_PASTE_MAX_FIELDS) return reject("clipboardLimit", "Clipboard text contains too many cells.");
  }
  const end = {row: start.row + rows.length - 1, col: start.col + columns - 1};
  for (const merge of Object.values(workbook.sheet(sheetId).merges ?? {})) {
    const bounds = normalizeBounds(merge);
    if (bounds.topLeft.row <= end.row && bounds.bottomRight.row >= start.row
      && bounds.topLeft.col <= end.col && bounds.bottomRight.col >= start.col)
      return reject("mergedPasteTarget", "Text paste overlaps merged cells.");
  }
  const writes = createOwnedArrayBuilder<{row: number; col: number; input: string}>();
  rows.forEach((row, rowOffset) => row.forEach((input, colOffset) =>
    writes.append({row: start.row + rowOffset, col: start.col + colOffset, input})));
  const annotations: {row: number; col: number; hyperlink?: null; note?: null; commentThread?: null}[] = [];
  // Text replacement clears only annotations on fields actually present in the
  // transport. Sparse reads avoid extra commands/permissions for plain cells,
  // and short TSV rows must not clear metadata in their unwritten trailing cells.
  try {
    for (const {row, col, cell} of workbook.cells(sheetId, {start, end: {row: Math.min(end.row, sheet.rows - 1), col: Math.min(end.col, sheet.columns - 1)}})) {
      if (col - start.col >= rows[row - start.row].length || (!cell.hyperlink && !cell.note && !cell.commentThread)) continue;
      annotations.push({row, col, ...(cell.hyperlink ? {hyperlink: null} : {}), ...(cell.note ? {note: null} : {}),
        ...(cell.commentThread ? {commentThread: null} : {})});
    }
  } catch (error) {
    if (error instanceof CalculationLimitError) return reject("clipboardLimit", error.message);
    throw error;
  }
  const edit = {kind: "cells.editMany" as const, sheetId, writes: writes.finish()};
  return ownData({status: "prepared" as const, command: annotations.length
    ? {kind: "workbook.batch" as const, commands: [edit, {kind: "cells.annotate" as const, sheetId, writes: annotations}]} : edit,
    target: {activeSheetId: sheetId, selection: {activeCell: {...start}, ranges: [{start: {...start}, end}]}}});
}
