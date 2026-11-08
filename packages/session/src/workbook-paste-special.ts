import {coordToLabel} from "@msheet/core/cell-address";
import {normalizeBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {SelectionState, CellRange} from "@msheet/core/types";
import type {WorkbookPasteSpecialOptions, WorkbookSnapshot} from "@msheet/workbook-runtime";
import type {WorkbookClipboardSource, WorkbookClipboardReadModel} from "./workbook-clipboard";
import {completeWorkbookPasteRange} from "./workbook-clipboard";
import {WORKBOOK_TEXT_PASTE_MAX_FIELDS} from "./workbook-text-paste";
import {getWholeAxisSelection} from "./workbook-selection-axes";

/** Selection tiling and completion are session semantics. Cut captures are used
 * as copy-time data; Paste Special never gains source-deletion authority. */
export function prepareWorkbookPasteSpecial(workbook: WorkbookSnapshot, source: WorkbookClipboardSource, sheetId: string,
  selection: Immutable<SelectionState>, input: WorkbookPasteSpecialOptions) {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidPasteSpecial", message});
  if (!input || !["values", "formula", "formats", "validation", "column-width"].includes(input.mode)
    || !["none", "add", "subtract", "multiply", "divide"].includes(input.operation)
    || typeof input.skipBlanks !== "boolean" || typeof input.transpose !== "boolean") return reject("Invalid Paste Special options.");
  const options = ownData({...input,
    operation: input.mode === "formats" || input.mode === "validation" || input.mode === "column-width" ? "none" as const : input.operation,
    ...(input.mode === "column-width" ? {skipBlanks: false, transpose: false} : {})});
  const target = resolvePasteTarget(workbook, source.readModel, sheetId, selection, options);
  if (target.status === "rejected") return target;
  const {targetRange, selectedRange} = target;
  return {status: "prepared" as const, command: {kind: "range.pasteSpecial" as const, sources: source.captures, targetSheetId: sheetId, targetRange, options},
    target: {activeSheetId: sheetId, selection: {activeCell: selectedRange.start, ranges: [selectedRange]}}};
}

function resolvePasteTarget(workbook: WorkbookSnapshot, model: WorkbookClipboardReadModel, sheetId: string,
  selection: Immutable<SelectionState>, options: WorkbookPasteSpecialOptions) {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidPasteSpecial", message});
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
  const active = selection.activeCell;
  if (!sheet || active.row >= sheet.rows || active.col >= sheet.columns) return reject("The paste target is no longer available.");
  const rows = options.transpose ? model.cols : model.rows, cols = options.transpose ? model.rows : model.cols;
  let targetRange = {start: {...active}, end: {row: active.row + rows - 1, col: active.col + cols - 1}};
  if (options.mode !== "column-width" && selection.ranges.length === 1) {
    const bounds = normalizeBounds(selection.ranges[0]);
    const targetRows = bounds.bottomRight.row - bounds.topLeft.row + 1, targetCols = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const {rows: wholeRows, columns: wholeColumns} = getWholeAxisSelection([selection.ranges[0]]);
    if (!wholeRows && !wholeColumns && targetRows >= rows && targetCols >= cols && targetRows % rows === 0 && targetCols % cols === 0)
      targetRange = {start: {...bounds.topLeft}, end: {...bounds.bottomRight}};
  }
  if (![targetRange.start.row, targetRange.start.col, targetRange.end.row, targetRange.end.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER - 1))
    return reject("Paste Special exceeds valid worksheet coordinates.");
  if (options.mode !== "column-width" && targetRange.end.row - targetRange.start.row + 1 > WORKBOOK_TEXT_PASTE_MAX_FIELDS / (targetRange.end.col - targetRange.start.col + 1))
    return {status: "rejected" as const, code: "clipboardLimit", message: "Paste Special selection exceeds the paste limit."};
  const selectedRange = completeWorkbookPasteRange(options.mode === "column-width"
    ? {...targetRange, end: {...targetRange.end, row: Math.min(sheet.rows - 1, targetRange.end.row)}} : targetRange,
    options.transpose ? undefined : model.axis);
  return {status: "prepared" as const, targetRange, selectedRange};
}
function rangeLabel(range: Immutable<CellRange>) {
  const start = coordToLabel(range.start), end = coordToLabel(range.end);
  return start === end ? start : `${start}:${end}`;
}

/** UI availability and option normalization; runtime execution remains the
 * authority for protection, generated owners and validation at submission. */
export function getWorkbookPasteSpecialReadModel(snapshot: import("./workbook-session").WorkbookSessionSnapshot,
  draft: WorkbookPasteSpecialOptions = {mode: "values", operation: "none", transpose: false, skipBlanks: false}) {
  const metadata = draft.mode === "formats" || draft.mode === "validation" || draft.mode === "column-width";
  const options = ownData({...draft, operation: metadata ? "none" as const : draft.operation,
    ...(draft.mode === "column-width" ? {skipBlanks: false, transpose: false} : {})});
  // Why Paste Special is unavailable, for menus and tooltips: an edit in progress, or nothing copied from this workbook.
  const disabledReason = snapshot.editing !== null ? "editing" as const : !snapshot.pasteSpecialClipboard ? "emptyClipboard" as const : null;
  const enabled = disabledReason === null;
  const source = snapshot.pasteSpecialClipboard;
  const target = source ? resolvePasteTarget(snapshot.workbook, source, snapshot.activeSheetId, snapshot.selection, options) : null;
  const rangeSummary = source && target?.status === "prepared"
    ? {source: rangeLabel(source.range), target: rangeLabel(target.selectedRange)} : null;
  return ownData({enabled, disabledReason, options, rangeSummary,
    pasteTypeOptions: (["values", "formula", "formats", "validation", "column-width"] as const).map(mode => ({mode, enabled, disabledReason,
      command: {kind: "session.pasteSpecial" as const, options: {mode, operation: "none" as const, transpose: false, skipBlanks: false}}})),
    operationOptions: (["none", "add", "subtract", "multiply", "divide"] as const).map(operation => ({operation, enabled: enabled && !metadata})),
    skipBlanksEnabled: enabled && options.mode !== "column-width", transposeEnabled: enabled && options.mode !== "column-width",
    command: {kind: "session.pasteSpecial" as const, options},
  });
}
