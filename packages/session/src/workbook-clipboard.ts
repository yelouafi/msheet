import {presentCellFormat} from "@msheet/core/cell-format";
import {packCellKey, type CellKey} from "@msheet/core/cell-address";
import {doBoundsIntersect, isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import {resolveWholeArea, resolveWorkbookHeaderActiveCell} from "./workbook-navigation";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {CellCoord, CellRange, SelectionRange, SelectionState} from "@msheet/core/types";
import {
  CalculationLimitError,
  AXIS_PASTE_EDGE_MESSAGE,
  type CommandRejection,
  type WorkbookRangeCopySource,
  type WorkbookSnapshot,
} from "@msheet/workbook-runtime";
import {coalesceSelectionRanges} from "@msheet/core/selection";
import {SpreadsheetError} from "@msheet/core/errors";
import {applySheetZeroDisplay} from "./sheet-zero-display";
import {formatCellDisplay} from "./cell-display";
import {getWholeAxisSelection, toWholeAxisCommandRanges, toRuntimeCellRange} from "./workbook-selection-axes";
import {stringifyTSV} from "./clipboard-text";
import {WORKBOOK_TEXT_PASTE_MAX_FIELDS, WORKBOOK_TEXT_COPY_MAX_LENGTH} from "./workbook-text-paste";
export interface WorkbookClipboardReadModel {
  readonly mode: "copy" | "cut";
  readonly axis?: WorkbookRangeCopySource["axis"];
  readonly sheetId: string;
  readonly range: Immutable<CellRange>;
  readonly ranges: readonly Immutable<CellRange>[];
  readonly rows: number;
  readonly cols: number;
  readonly packed?: true;
  readonly cutRevision?: number;
}
export type WorkbookCopyResult = {readonly status: "copied"; readonly clipboard: WorkbookClipboardReadModel; readonly text: string} | CommandRejection;

export type WorkbookCutResult = {readonly status: "cut"; readonly clipboard: WorkbookClipboardReadModel; readonly text: string} | CommandRejection;

export interface WorkbookClipboardSource {
  readonly readModel: WorkbookClipboardReadModel;
  readonly captures: readonly WorkbookRangeCopySource[];
  readonly cutRevision?: number;
}

/** A transferred hidden lane can move focus outside the paste footprint.
 * As with Hide, select the resolved visible lane in that case. */
export function completeWorkbookClipboardSelection(workbook: WorkbookSnapshot, sheetId: string, selection: Immutable<SelectionState>): Immutable<SelectionState> {
  const sheet = workbook.sheet(sheetId), anchor = resolveWorkbookHeaderActiveCell(sheet, selection.activeCell, "all");
  // Merge anchoring may move back onto a hidden lane. Resolve visibility last,
  // retaining the visible cell within a merge whose anchor is hidden.
  const activeCell = resolveWorkbookHeaderActiveCell({...sheet, merges: {}}, anchor, "all");
  if (selection.ranges.some(range => isCoordInBounds(normalizeBounds(range), activeCell))) return {...selection, activeCell};
  const whole = selection.ranges.length === 1 ? selection.ranges[0].whole : undefined;
  const range = {start: activeCell, end: activeCell};
  return {activeCell, ranges: [whole ? resolveWholeArea(sheet, range, whole) : range]};
}

function clipboardText(workbook: WorkbookSnapshot, source: WorkbookClipboardReadModel, visibleSource?: WorkbookRangeCopySource["visibleSource"]) {
  if (source.rows > WORKBOOK_TEXT_PASTE_MAX_FIELDS / source.cols) throw new RangeError("Clipboard text contains too many cells.");
  const rows = Array.from({length: source.rows}, () => Array<string>(source.cols).fill(""));
  const settings = workbook.settings;
  const blocks: {range: Immutable<CellRange>; rowOffset: number; colOffset: number}[] = [];
  if (visibleSource) {
    let rowOffset = 0;
    for (const row of visibleSource.rows) {
      let colOffset = 0;
      for (const col of visibleSource.cols) {
        blocks.push({range: {start: {row: row.start, col: col.start}, end: {row: row.end, col: col.end}}, rowOffset, colOffset});
        colOffset += col.end - col.start + 1;
      }
      rowOffset += row.end - row.start + 1;
    }
  } else for (const range of source.ranges) blocks.push({range, rowOffset: range.start.row - source.range.start.row, colOffset: range.start.col - source.range.start.col});
  for (const {range, rowOffset, colOffset} of blocks) {
    const formats = new Map<CellKey, ReturnType<WorkbookSnapshot["formats"]>[number]>(workbook.formats(source.sheetId, range).map(entry => [packCellKey(entry.row, entry.col), entry]));
    for (const {row, col, cell} of workbook.cells(source.sheetId, range)) {
      const presentation = formats.get(packCellKey(row, col)), value = cell.value;
      const displayInput = {
        input: cell.input, source: cell.source, format: presentCellFormat(presentation?.format),
        value: value && typeof value === "object" && value.kind === "error" ? new SpreadsheetError(value.type, value.message) : value,
      };
      rows[rowOffset + row - range.start.row][colOffset + col - range.start.col] = presentation?.hidden ? "" : applySheetZeroDisplay(formatCellDisplay(displayInput,
        settings.locale, settings.dateOrderPreference, settings.decimalSeparator, settings.thousandsSeparator, settings.functionLanguage),
        displayInput, workbook.sheet(source.sheetId).showZeros).text;
    }
  }
  let length = source.rows * source.cols - 1;
  for (const row of rows) for (const value of row) {
    let quotes = 0, escaped = false;
    if (value.length + length > WORKBOOK_TEXT_COPY_MAX_LENGTH) throw new RangeError("Clipboard text exceeds the copy limit.");
    for (let i = 0; i < value.length; i++) {
      const char = value[i];
      if (char === '"') quotes++;
      if (char === '"' || char === "\t" || char === "\r" || char === "\n") escaped = true;
    }
    length += value.length + (escaped ? quotes + 2 : source.cols === 1 && value === "" ? 2 : 0);
    if (length > WORKBOOK_TEXT_COPY_MAX_LENGTH) throw new RangeError("Clipboard text exceeds the copy limit.");
  }
  return stringifyTSV(rows);
}
export function captureWorkbookClipboard(workbook: WorkbookSnapshot, sheetId: string, selection: Immutable<SelectionState>, mode: "copy" | "cut" = "copy") {
  return captureSelectionSource(workbook, sheetId, selection, mode, true, true);
}
/** Format painting captures rich source metadata without building browser clipboard text. */
export function captureWorkbookFormatting(workbook: WorkbookSnapshot, sheetId: string, selection: Immutable<SelectionState>) {
  const captured = captureSelectionSource(workbook, sheetId, selection, "copy", false, false);
  if (captured.status === "rejected") return captured;
  return {status: "captured" as const, source: captured.source, readModel: captured.readModel};
}
function captureSelectionSource(workbook: WorkbookSnapshot, sheetId: string, selection: Immutable<SelectionState>, mode: "copy" | "cut", includeText: boolean, visibleCells: boolean) {
  try {
    const axisCapture = includeText;
    const visibleCopy = visibleCells && mode === "copy";
    let work = 0;
    const ranges = coalesceSelectionRanges(selection.ranges, {charge(units) {
      work += units;
      if (work > WORKBOOK_TEXT_PASTE_MAX_FIELDS) throw new RangeError("Clipboard selection exceeds the copy limit.");
    }});
    if (!ranges.length) throw new TypeError("Copy requires a selected range.");
    if (mode === "cut" && ranges.length !== 1) throw new TypeError("Cut requires one contiguous range.");
    if (ranges.length > 1024) throw new RangeError("Clipboard selection contains too many separate regions.");
    const range = {start: {row: Infinity, col: Infinity}, end: {row: 0, col: 0}};
    for (const selected of ranges) {
      range.start.row = Math.min(range.start.row, selected.start.row);
      range.start.col = Math.min(range.start.col, selected.start.col);
      range.end.row = Math.max(range.end.row, selected.end.row);
      range.end.col = Math.max(range.end.col, selected.end.col);
    }
    const rows = range.end.row - range.start.row + 1, cols = range.end.col - range.start.col + 1;
    if (!visibleCopy && rows > WORKBOOK_TEXT_PASTE_MAX_FIELDS / cols) throw new RangeError("Clipboard text contains too many cells.");
    // Generated report cells cannot be removed by authored-cell movement.
    // Preserve Cut's displayed-value fallback for any selection touching a report.
    if (mode === "cut") {
      const bounds = normalizeBounds(range);
      for (const report of workbook.pivotReports()) {
        if (++work > WORKBOOK_TEXT_PASTE_MAX_FIELDS) throw new RangeError("Clipboard selection exceeds the copy limit.");
        if (report.sheetId === sheetId && report.range && doBoundsIntersect(bounds, normalizeBounds(report.range))) {
          mode = "copy";
          break;
        }
      }
    }
    const captureRanges = ranges.map(area => axisCapture && ranges.length === 1 ? toWholeAxisCommandRanges([area])[0] : toRuntimeCellRange(area));
    const captures = visibleCopy ? workbook.captureCopyRanges(sheetId, captureRanges)
      : captureRanges.map(area => workbook.captureRange(sheetId, area));
    const packed = captures.length === 1 && !!captures[0].visibleSource;
    const finiteRanges = packed ? [range] : captures.map(capture => capture.range);
    const finiteRange = packed ? range : captures.length === 1 ? captures[0].range : range;
    const readModel = ownData({mode, sheetId, range: finiteRange, ranges: finiteRanges,
      rows: packed ? captures[0].rows : finiteRange.end.row - finiteRange.start.row + 1,
      cols: packed ? captures[0].cols : finiteRange.end.col - finiteRange.start.col + 1,
      ...(packed ? {packed: true as const} : {}),
      ...(captures[0].axis ? {axis: captures[0].axis} : {}), ...(mode === "cut" ? {cutRevision: workbook.revision} : {})});
    if (readModel.rows > WORKBOOK_TEXT_PASTE_MAX_FIELDS / readModel.cols) throw new RangeError("Clipboard text contains too many cells.");
    const text = includeText ? clipboardText(workbook, readModel, captures[0].visibleSource) : "";
    const source: WorkbookClipboardSource = Object.freeze({readModel, captures: Object.freeze(captures), ...(mode === "cut" ? {cutRevision: workbook.revision} : {})});
    return {status: "captured" as const, source, text, readModel};
  } catch (error) {
    if (error instanceof CalculationLimitError || error instanceof TypeError || error instanceof RangeError)
      return {status: "rejected" as const, code: error instanceof CalculationLimitError || error instanceof RangeError ? "clipboardLimit" : "clipboardSelection", message: error.message};
    throw error;
  }
}
export function prepareWorkbookClipboardPaste(workbook: WorkbookSnapshot, source: WorkbookClipboardSource, sheetId: string, start: Readonly<CellCoord>, insertShift?: "down" | "right", selection?: Immutable<SelectionState>, historyTransparentRevisionBase = workbook.revision) {
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
  const model = source.readModel;
  if (insertShift !== undefined && (insertShift !== "down" && insertShift !== "right" || source.captures.length !== 1))
    return {status: "rejected" as const, code: "invalidInsertClipboard", message: "Cell insertion requires one clipboard range and a down or right shift."};
  if (model.mode === "cut" && !isCurrentCutRevision(source.cutRevision, historyTransparentRevisionBase, workbook.revision))
    return {status: "rejected" as const, code: "staleCutSource", message: "The workbook changed after cutting. Cut the range again before pasting."};
  const axis = source.captures.length === 1 ? source.captures[0].axis : undefined;
  if (axis && selection?.ranges.length === 1) {
    const bounds = normalizeBounds(selection.ranges[0]), whole = getWholeAxisSelection([selection.ranges[0]]);
    if (bounds.topLeft.row !== bounds.bottomRight.row || bounds.topLeft.col !== bounds.bottomRight.col) {
      const matches = axis === "columns" ? whole.columns : axis === "rows" ? whole.rows : whole.rows && whole.columns;
      if (!matches) return {status: "rejected" as const, code: "invalidRangePaste", message: AXIS_PASTE_EDGE_MESSAGE};
      start = bounds.topLeft;
    }
  }
  const end = {row: start.row + model.rows - 1, col: start.col + model.cols - 1};
  if (!sheet || ![start.row, start.col, end.row, end.col].every(n => Number.isSafeInteger(n) && n >= 0 && n < Number.MAX_SAFE_INTEGER - 1)
    || start.row >= sheet.rows || start.col >= sheet.columns)
    return {status: "rejected" as const, code: "invalidPasteTarget", message: "The paste target is no longer available."};
  if (axis && model.mode === "copy" && !insertShift) {
    const bounds = selection?.ranges.length === 1 ? normalizeBounds(selection.ranges[0]) : undefined;
    const whole = bounds ? getWholeAxisSelection(selection?.ranges ?? []) : {rows: false, columns: false};
    const width = bounds ? bounds.bottomRight.col - bounds.topLeft.col + 1 : 0;
    const height = bounds ? bounds.bottomRight.row - bounds.topLeft.row + 1 : 0;
    const tileColumns = axis === "columns" && whole.columns && width % model.cols === 0;
    const tileRows = axis === "rows" && whole.rows && height % model.rows === 0;
    const commands = [];
    const first = bounds && (tileColumns || tileRows) ? bounds.topLeft : start;
    const count = tileColumns ? width / model.cols : tileRows ? height / model.rows : 1;
    if (count > WORKBOOK_TEXT_PASTE_MAX_FIELDS) return {status: "rejected" as const, code: "clipboardLimit", message: "Clipboard selection exceeds the paste limit."};
    for (let index = 0; index < count; index++) commands.push({kind: "range.paste" as const, source: source.captures[0],
      targetSheetId: sheetId, targetStart: {row: first.row + (tileRows ? index * model.rows : 0), col: first.col + (tileColumns ? index * model.cols : 0)}});
    const targetStart = first;
    const targetEnd = {row: first.row + model.rows * (tileRows ? count : 1) - 1,
      col: first.col + model.cols * (tileColumns ? count : 1) - 1};
    return {status: "prepared" as const, command: count === 1 ? commands[0] : {kind: "workbook.batch" as const, commands},
      target: {activeSheetId: sheetId, selection: {activeCell: targetStart, ranges: [completeWorkbookPasteRange({start: targetStart, end: targetEnd}, axis)]}}};
  }
  // Repeat a contiguous copy only for an exact rectangular selection. Cut and
  // insert retain their single-destination semantics.
  if (model.mode === "copy" && !insertShift && source.captures.length === 1 && selection?.ranges.length === 1) {
    const bounds = normalizeBounds(selection.ranges[0]);
    const rows = bounds.bottomRight.row - bounds.topLeft.row + 1;
    const cols = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const {rows: wholeRows, columns: wholeColumns} = getWholeAxisSelection([selection.ranges[0]]);
    if (!wholeRows && !wholeColumns && rows >= model.rows && cols >= model.cols
      && rows % model.rows === 0 && cols % model.cols === 0 && (rows > model.rows || cols > model.cols)) {
      if (rows > WORKBOOK_TEXT_PASTE_MAX_FIELDS / cols)
        return {status: "rejected" as const, code: "clipboardLimit", message: "Clipboard selection exceeds the paste limit."};
      const commands = [];
      for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += model.rows)
        for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += model.cols)
          commands.push({kind: "range.paste" as const, source: source.captures[0], targetSheetId: sheetId, targetStart: {row, col}});
      return {status: "prepared" as const, command: {kind: "workbook.batch" as const, commands},
        target: {activeSheetId: sheetId, selection: {activeCell: bounds.topLeft,
          ranges: [{start: bounds.topLeft, end: bounds.bottomRight}]}}};
    }
  }
  const offset = (cell: Readonly<CellCoord>) => ({row: start.row + cell.row - model.range.start.row,
    col: start.col + cell.col - model.range.start.col});
  const commands = source.captures.map(capture => ({kind: "range.paste" as const, source: capture,
    targetSheetId: sheetId, targetStart: offset(capture.range.start), ...(insertShift ? {targetPlacement: {kind: "insertCells" as const, shift: insertShift}} : {})}));
  return {status: "prepared" as const,
    command: model.mode === "cut" ? {kind: "range.move" as const, sourceSheetId: model.sheetId, sourceRange: model.axis ? toWholeAxisCommandRanges([{...model.range, whole: model.axis}])[0] : model.range, targetSheetId: sheetId, targetStart: start, ...(insertShift ? {targetPlacement: {kind: "insertCells" as const, shift: insertShift}} : {})}
      : commands.length === 1 ? commands[0] : {kind: "range.pasteRegions" as const, sources: source.captures, targetSheetId: sheetId, targetStart: start},
    target: {activeSheetId: sheetId, selection: model.packed ? {activeCell: start, ranges: [{start, end}]}
      : {activeCell: offset(model.ranges[0].start),
        ranges: model.ranges.map(range => completeWorkbookPasteRange({start: offset(range.start), end: offset(range.end)}, model.axis))}}};
}

export type WorkbookInsertCutCommand = {readonly kind: "session.insertCutCells"; readonly shift: "down" | "right"};
export type WorkbookInsertCopiedCommand = {readonly kind: "session.insertCopiedCells"; readonly shift: "down" | "right"};
export function getWorkbookInsertCopiedReadModel(snapshot: WorkbookSessionSnapshot) {
  const source = snapshot.clipboard, sheet = snapshot.workbook.sheet(snapshot.activeSheetId), start = snapshot.selection.activeCell;
  return ownData({options: (["down", "right"] as const).map(shift => ({shift,
    enabled: !snapshot.editing && source?.mode === "copy" && !source.axis && source.ranges.length === 1
      && start.row + source.rows <= sheet.rows && start.col + source.cols <= sheet.columns
      && (!sheet.protection || sheet.protection.permissions[shift === "down" ? "insertRows" : "insertColumns"]),
    command: {kind: "session.insertCopiedCells" as const, shift},
  }))});
}
export function getWorkbookInsertCutReadModel(snapshot: WorkbookSessionSnapshot) {
  const source = snapshot.clipboard, sheet = snapshot.workbook.sheet(snapshot.activeSheetId), start = snapshot.selection.activeCell;
  return ownData({options: (["down", "right"] as const).map(shift => {
    const end = {row: start.row + (source?.rows ?? 1) - 1, col: start.col + (source?.cols ?? 1) - 1};
    const lane = {topLeft: start, bottomRight: shift === "down" ? {row: sheet.rows - 1, col: end.col} : {row: end.row, col: sheet.columns - 1}};
    const enabled = !snapshot.editing && source?.mode === "cut" && !source.axis && isCurrentCutRevision(source.cutRevision, snapshot.historyTransparentRevisionBase, snapshot.workbook.revision)
      && end.row < sheet.rows && end.col < sheet.columns
      && (!sheet.protection || sheet.protection.permissions[shift === "down" ? "insertRows" : "insertColumns"])
      && (source.sheetId !== sheet.id || !doBoundsIntersect(normalizeBounds(source.range), lane));
    return {shift, enabled: !!enabled, command: {kind: "session.insertCutCells" as const, shift}};
  })});
}

/** Paste completions share the capture's intent; the general selection pin owns extents. */
export function completeWorkbookPasteRange(range: Immutable<CellRange>, whole: SelectionRange["whole"]): SelectionRange {
  return {...toRuntimeCellRange(range), ...(whole ? {whole} : {})};
}

// Only an uninterrupted transparent interval preserves the captured cut source.
function isCurrentCutRevision(revision: number | undefined, first: number, current: number): boolean {
  return revision !== undefined && revision >= first && revision <= current;
}
