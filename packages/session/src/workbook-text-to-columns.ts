import {toRuntimeCellRange} from "./workbook-selection-axes";
import {normalizeBounds, doBoundsIntersect} from "@msheet/core/bounds";
import {coordToLabel, labelToCoord, packCellKey, type CellKey} from "@msheet/core/cell-address";
import {ownData} from "@msheet/core/owned-data";
import {isNumericValue} from "@msheet/core/numeric";
import {sniffDelimiter} from "@msheet/core/delimited-text";
import {parseTextToColumnsRow, SpreadsheetTextToColumnsParseError, TextToColumnsLimitError, type SpreadsheetTextToColumnsQuote} from "@msheet/core/text-to-columns";
import {CalculationLimitError, type WorkbookCellSnapshot} from "@msheet/workbook-runtime";
import type {CellRange, CellCoord} from "@msheet/core/types";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export interface WorkbookTextToColumnsInput {
  readonly delimiter: string;
  readonly quote: SpreadsheetTextToColumnsQuote;
  readonly allowOverwrite: boolean;
  readonly destination: {readonly sheetId: string; readonly anchor: string};
}
export interface WorkbookTextToColumnsCommand {
  readonly kind: "session.textToColumns";
  readonly expectedRevision: number;
  readonly source: {readonly sheetId: string; readonly range: CellRange};
  readonly input: WorkbookTextToColumnsInput;
}
export type WorkbookTextToColumnsError = "editing" | "invalidSelection" | "multipleColumns" | "sourceTooLarge" | "emptySource"
  | "invalidDelimiter" | "delimiterMatchesQuote" | "unterminatedQuote" | "invalidDestination" | "destinationTooLarge"
  | "mergedCells" | "spillChildDestination" | "overwriteRequired";
const MAX_ROWS = 10_000, MAX_CELLS = 100_000, MAX_TEXT = 8_000_000;
const label = (range: CellRange) => {
  const bounds = normalizeBounds(range), start = coordToLabel(bounds.topLeft), end = coordToLabel(bounds.bottomRight);
  return start === end ? start : `${start}:${end}`;
};
const hasContent = (cell: WorkbookCellSnapshot | null | undefined) => !!cell && (cell.input !== "" || cell.value !== null);
const inside = (coord: CellCoord, range: CellRange) => {
  const b = normalizeBounds(range);
  return coord.row >= b.topLeft.row && coord.row <= b.bottomRight.row && coord.col >= b.topLeft.col && coord.col <= b.bottomRight.col;
};
const validCoord = (value: CellCoord | undefined) => !!value && [value.row, value.col].every(n => Number.isSafeInteger(n) && n >= 0);

/** Why Text to Columns cannot start from the selection, with the codes its dialog reports; null when it can. */
export function getWorkbookTextToColumnsDisabledReason(snapshot: WorkbookSessionSnapshot):
  Extract<WorkbookTextToColumnsError, "editing" | "invalidSelection" | "multipleColumns" | "sourceTooLarge" | "mergedCells" | "emptySource"> | null {
  if (snapshot.editing) return "editing";
  if (snapshot.selection.ranges.length !== 1) return "invalidSelection";
  const range = snapshot.selection.ranges[0], bounds = normalizeBounds(range);
  if (bounds.topLeft.col !== bounds.bottomRight.col) return "multipleColumns";
  if (bounds.bottomRight.row - bounds.topLeft.row + 1 > MAX_ROWS) return "sourceTooLarge";
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId);
  if (Object.values(sheet.merges).some(merge => doBoundsIntersect(bounds, normalizeBounds(merge)))) return "mergedCells";
  try {return snapshot.workbook.cells(sheet.id, toRuntimeCellRange(range)).some(entry => hasContent(entry.cell)) ? null : "emptySource";}
  catch (error) {if (error instanceof CalculationLimitError) return "sourceTooLarge"; throw error;}
}

export function getWorkbookTextToColumnsAvailability(snapshot: WorkbookSessionSnapshot): boolean {
  return getWorkbookTextToColumnsDisabledReason(snapshot) === null;
}

function plan(snapshot: WorkbookSessionSnapshot, source: WorkbookTextToColumnsCommand["source"], input: WorkbookTextToColumnsInput) {
  const workbook = snapshot.workbook, rows: string[][] = [];
  let width = 0, overwriteCount = 0, overwriteFirstCellLabel: string | null = null, errorRowLabel: string | null = null;
  let destinationRange: CellRange | null = null;
  const writes: {row: number; col: number; input: string}[] = [];
  const finish = (errorCode: WorkbookTextToColumnsError | null) => ({errorCode, errorRowLabel, destinationRange, overwriteCount, overwriteFirstCellLabel, rows, width, writes});
  if (snapshot.editing) return finish("editing");
  if (!source?.range || !validCoord(source.range.start) || !validCoord(source.range.end)) return finish("invalidSelection");
  const sourceSheet = workbook.sheets.find(sheet => sheet.id === source.sheetId);
  const target = workbook.sheets.find(sheet => sheet.id === input?.destination?.sheetId && sheet.visibility === "visible");
  const anchor = typeof input?.destination?.anchor === "string" ? labelToCoord(input.destination.anchor.trim().replace(/\$/g, "")) : null;
  if (!sourceSheet || !target || !validCoord(anchor ?? undefined)) return finish("invalidDestination");
  destinationRange = {start: anchor!, end: anchor!};
  if (typeof input.delimiter !== "string" || Array.from(input.delimiter).length !== 1) return finish("invalidDelimiter");
  if (!["double", "single", "none"].includes(input.quote) || typeof input.allowOverwrite !== "boolean") return finish("invalidSelection");
  const bounds = normalizeBounds(source.range), count = bounds.bottomRight.row - bounds.topLeft.row + 1;
  if (bounds.topLeft.col !== bounds.bottomRight.col) return finish("multipleColumns");
  if (count > MAX_ROWS) return finish("sourceTooLarge");
  if (bounds.bottomRight.row >= sourceSheet.rows || bounds.bottomRight.col >= sourceSheet.columns) return finish("invalidSelection");
  const merged = (sheetId: string, range: CellRange) => Object.values(workbook.sheet(sheetId).merges).some(merge => doBoundsIntersect(normalizeBounds(range), normalizeBounds(merge)));
  if (merged(source.sheetId, source.range)) return finish("mergedCells");
  try {
    let textLength = 0, content = false;
    const entries = workbook.referenceCells([{sheetId: source.sheetId, range: toRuntimeCellRange(source.range)}])[0].cells;
    for (const entry of entries) {
      content ||= hasContent(entry.cell);
      const text = splitText(snapshot, source.sheetId, entry, entry.cell);
      try {
        const fields = parseTextToColumnsRow(text, {...input, maxFields: Math.floor(MAX_CELLS / count), maxLength: MAX_TEXT - textLength});
        textLength += text.length; rows.push(fields); width = Math.max(width, fields.length);
      } catch (error) {
        errorRowLabel = coordToLabel({row: entry.row, col: entry.col});
        if (error instanceof TextToColumnsLimitError) return finish(error.limit === "length" ? "sourceTooLarge" : "destinationTooLarge");
        if (error instanceof SpreadsheetTextToColumnsParseError) return finish(error.code);
        throw error;
      }
    }
    if (!content) return finish("emptySource");
    const end = {row: anchor!.row + count - 1, col: anchor!.col + width - 1};
    destinationRange = {start: anchor!, end};
    if (end.row >= 1_048_576 || end.col >= 16_384 || !validCoord(end)) return finish("destinationTooLarge");
    if (merged(target.id, destinationRange)) return finish("mergedCells");
    const existing = new Map<CellKey, WorkbookCellSnapshot>();
    if (anchor!.row < target.rows && anchor!.col < target.columns) {
      const clipped = {start: anchor!, end: {row: Math.min(end.row, target.rows - 1), col: Math.min(end.col, target.columns - 1)}};
      for (const entry of workbook.cells(target.id, clipped)) existing.set(packCellKey(entry.row, entry.col), entry.cell);
    }
    const pivots = workbook.pivotReports().filter(report => report.sheetId === target.id && report.range);
    let blankSpill = false;
    for (let row = 0; row < count; row++) for (let col = 0; col < width; col++) {
      const coord = {row: anchor!.row + row, col: anchor!.col + col}, value = rows[row][col] ?? "";
      const cell = existing.get(packCellKey(coord.row, coord.col));
      blankSpill ||= value === "" && cell?.spill?.kind === "child";
      if (hasContent(cell) && !(source.sheetId === target.id && inside(coord, source.range))) {
        overwriteCount++; overwriteFirstCellLabel ??= coordToLabel(coord);
      }
      const generated = pivots.some(report => inside(coord, report.range!));
      if (!generated && !cell?.spill && (cell?.input ?? "") === value && (value !== "" || !cell || cell.value === null)) continue;
      writes.push({...coord, input: value});
    }
    return finish(blankSpill ? "spillChildDestination" : overwriteCount > 0 && !input.allowOverwrite ? "overwriteRequired" : null);
  } catch (error) {
    if (error instanceof CalculationLimitError) return finish("sourceTooLarge");
    throw error;
  }
}

// The text a cell splits (see plan()).
const splitText = (snapshot: WorkbookSessionSnapshot, sheetId: string, coord: CellCoord, cell: WorkbookCellSnapshot | null | undefined) =>
  // Captured numbers have no authored input syntax. Use the editor's localized
  // text so committing a field cannot reinterpret a numeric value as text.
  cell && !cell.source && isNumericValue(cell.value) ? snapshot.workbook.cellEditorInput(sheetId, coord)
    : typeof cell?.value === "string" || typeof cell?.value === "boolean" ? String(cell.value) : cell?.input ?? "";
/** The delimiter sniffed from the first 20 source cells, or a comma. */
function sniffSourceDelimiter(snapshot: WorkbookSessionSnapshot, range: CellRange) {
  const {topLeft, bottomRight} = normalizeBounds(range);
  try {
    const sample = snapshot.workbook.cells(snapshot.activeSheetId, {start: topLeft, end: {row: Math.min(bottomRight.row, topLeft.row + 19), col: topLeft.col}});
    return sniffDelimiter(sample.map(entry => splitText(snapshot, snapshot.activeSheetId, entry, entry.cell)).join("\n")) ?? ",";
  } catch (error) {if (error instanceof CalculationLimitError) return ","; throw error;}
}

/** Without a draft delimiter the delimiter is sniffed from the source (comma, semicolon, tab or pipe). */
export function getWorkbookTextToColumnsReadModel(snapshot: WorkbookSessionSnapshot, draft?: Partial<WorkbookTextToColumnsInput>) {
  const source = {sheetId: snapshot.activeSheetId, range: toRuntimeCellRange(snapshot.selection.ranges[0] ?? {start: snapshot.selection.activeCell, end: snapshot.selection.activeCell})};
  const input: WorkbookTextToColumnsInput = {delimiter: draft?.delimiter ?? sniffSourceDelimiter(snapshot, source.range), quote: draft?.quote ?? "double", allowOverwrite: draft?.allowOverwrite ?? false,
    destination: draft?.destination ?? {sheetId: source.sheetId, anchor: coordToLabel(normalizeBounds(source.range).topLeft)}};
  const prepared = plan(snapshot, source, input), errorCode = snapshot.selection.ranges.length !== 1 ? "invalidSelection" : prepared.errorCode;
  const destinationSheet = snapshot.workbook.sheets.find(sheet => sheet.id === input.destination.sheetId);
  return ownData({input, canApply: !errorCode, errorCode, errorRowLabel: prepared.errorRowLabel, sourceRangeLabel: label(source.range),
    destinationRange: prepared.destinationRange, destinationRangeLabel: prepared.destinationRange ? `${destinationSheet?.name ?? input.destination.sheetId}!${label(prepared.destinationRange)}` : "",
    destinationSheets: snapshot.workbook.sheets.filter(sheet => sheet.visibility === "visible").map(sheet => ({id: sheet.id, name: sheet.name})),
    overwriteCount: prepared.overwriteCount, overwriteFirstCellLabel: prepared.overwriteFirstCellLabel,
    preview: {rowCount: prepared.rows.length, columnCount: prepared.width, rows: prepared.rows.slice(0, 8).map(row => row.slice(0, 12)), rowsTruncated: prepared.rows.length > 8, columnsTruncated: prepared.width > 12},
    command: !errorCode ? {kind: "session.textToColumns" as const, expectedRevision: snapshot.workbook.revision, source, input} : null});
}

export function prepareWorkbookTextToColumns(snapshot: WorkbookSessionSnapshot, command: WorkbookTextToColumnsCommand) {
  const prepared = plan(snapshot, command.source, command.input);
  if (prepared.errorCode || !prepared.destinationRange) return {status: "rejected" as const, code: prepared.errorCode ?? "invalidDestination", message: "Text to Columns could not be applied."};
  const range = prepared.destinationRange, sheetId = command.input.destination.sheetId;
  const operation = {kind: "workbook.batch" as const, commands: [
    {kind: "workbook.ensureGrid" as const, rows: range.end.row + 1, cols: range.end.col + 1},
    {kind: "cells.write" as const, sheetId, writes: prepared.writes, expectedRevision: command.expectedRevision},
  ]};
  return ownData({status: "prepared" as const, operation, target: {activeSheetId: sheetId, selection: {activeCell: range.start, ranges: [range]}}});
}
