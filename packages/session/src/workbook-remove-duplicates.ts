import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import {colToLetter, coordToLabel} from "@msheet/core/cell-address";
import {ownData} from "@msheet/core/owned-data";
import {CalculationLimitError, type SingleWorkbookCommand} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import type {CellRange} from "@msheet/core/types";
import {detectWorkbookRangeHeaders} from "./workbook-header-detection";

export const MAX_WORKBOOK_DUPLICATE_CLEANUP_CELLS = 100_000;

/** Dialog draft. Omitted fields take the source's defaults: expand when offered, the header guess, every column.
 * Changing `expand` changes the source, so callers drop the other fields to reset them from the new range. */
export interface WorkbookRemoveDuplicatesInput {
  readonly hasHeaders?: boolean;
  readonly columnIndexes?: readonly number[];
  readonly expand?: boolean;
}
export interface WorkbookRemoveDuplicatesCommand {
  readonly kind: "session.removeDuplicates";
  readonly expectedRevision: number;
  readonly operation: Extract<SingleWorkbookCommand, {kind: "range.removeDuplicates" | "table.removeDuplicates"}>;
}
/** A multi-cell selection strictly inside its current region (Excel's "Expand the selection"), or null. */
const activeTable = (snapshot: WorkbookSessionSnapshot) => {
  const sheetId = snapshot.activeSheetId, active = snapshot.selection.activeCell;
  return Object.values(snapshot.workbook.tables).find(table => {
    if (table.sheetId !== sheetId) return false;
    const b = normalizeBounds(table.range);
    return active.row >= b.topLeft.row && active.row <= b.bottomRight.row && active.col >= b.topLeft.col && active.col <= b.bottomRight.col;
  });
};
function readExpansion(snapshot: WorkbookSessionSnapshot) {
  const ranges = snapshot.selection.ranges, sheetId = snapshot.activeSheetId, workbook = snapshot.workbook;
  if (snapshot.editing || ranges.length !== 1 || activeTable(snapshot)) return null;
  const selected = normalizeBounds(ranges[0]);
  if (selected.topLeft.row === selected.bottomRight.row && selected.topLeft.col === selected.bottomRight.col) return null;
  try {
    const region = workbook.currentRegionWithinCellLimit(sheetId, snapshot.selection.activeCell, MAX_WORKBOOK_DUPLICATE_CLEANUP_CELLS).range;
    if (!region) return null;
    const b = normalizeBounds(region);
    const contains = b.topLeft.row <= selected.topLeft.row && b.topLeft.col <= selected.topLeft.col
      && b.bottomRight.row >= selected.bottomRight.row && b.bottomRight.col >= selected.bottomRight.col;
    const larger = b.topLeft.row !== selected.topLeft.row || b.topLeft.col !== selected.topLeft.col
      || b.bottomRight.row !== selected.bottomRight.row || b.bottomRight.col !== selected.bottomRight.col;
    return contains && larger ? {start: b.topLeft, end: b.bottomRight} : null;
  } catch (error) {if (error instanceof CalculationLimitError) return null; throw error;}
}
/** Semantic source capture. A one-cell selection expands to the current region, as does a larger selection when the
 * draft accepts the offered expansion; an active table contributes its complete body regardless of filtered rows. */
function readSource(snapshot: WorkbookSessionSnapshot, expansion: CellRange | null) {
  const workbook = snapshot.workbook, sheetId = snapshot.activeSheetId, active = snapshot.selection.activeCell, table = activeTable(snapshot);
  let errorCode: "editing" | "invalidSelection" | "sourceTooLarge" | "noDataRows" | "noColumns" | "structuredRange" | null = snapshot.editing ? "editing" : null;
  let range = table?.range ?? expansion ?? snapshot.selection.ranges[0];
  if (!table && snapshot.selection.ranges.length !== 1) errorCode ??= "invalidSelection";
  try {
    if (!errorCode && !table && range && range.start.row === range.end.row && range.start.col === range.end.col) {
      const found = workbook.currentRegionWithinCellLimit(sheetId, active, MAX_WORKBOOK_DUPLICATE_CLEANUP_CELLS);
      if (found.exceededCellLimit) errorCode ??= "sourceTooLarge";
      else range = found.range ?? range;
    }
  } catch (error) {if (error instanceof CalculationLimitError) errorCode ??= "sourceTooLarge"; else throw error;}
  const bounds = normalizeBounds(range), width = bounds.bottomRight.col - bounds.topLeft.col + 1;
  const exceedsAreaLimit = width * (bounds.bottomRight.row - bounds.topLeft.row + 1) > MAX_WORKBOOK_DUPLICATE_CLEANUP_CELLS;
  if (exceedsAreaLimit) errorCode ??= "sourceTooLarge";
  const sheet = workbook.sheet(sheetId);
  if (sheet.protection) errorCode ??= "structuredRange";
  if (!errorCode && (Object.values(sheet.merges).some(merge => doBoundsIntersect(bounds, normalizeBounds(merge)))
    || workbook.pivotReports().some(report => report.sheetId === sheetId && report.range && doBoundsIntersect(bounds, normalizeBounds(report.range)))
    || !table && Object.values(workbook.tables).some(owner => owner.sheetId === sheetId && doBoundsIntersect(bounds, normalizeBounds(owner.range))))) errorCode = "structuredRange";
  if (!errorCode) try {
    if (workbook.cells(sheetId, range).some(entry => entry.cell.spill)) errorCode = "structuredRange";
  } catch (error) {if (error instanceof CalculationLimitError) errorCode = "sourceTooLarge"; else throw error;}
  return {workbook, sheetId, table, bounds, width, errorCode, sourceTooLarge: exceedsAreaLimit || errorCode === "sourceTooLarge"};
}
type Source = ReturnType<typeof readSource> & {guess: boolean};
const sources = new WeakMap<WorkbookSessionSnapshot, {expandTo?: ReturnType<typeof readExpansion>; plain?: Source; expanded?: Source}>();
/** Cache eligibility, expansion and source discovery for the captured immutable session
 * snapshot so toggling comparison columns does not rescan workbook cells. */
export function getWorkbookRemoveDuplicatesReadModel(snapshot: WorkbookSessionSnapshot, draft?: WorkbookRemoveDuplicatesInput) {
  let cached = sources.get(snapshot);
  if (!cached) sources.set(snapshot, cached = {});
  if (cached.expandTo === undefined) cached.expandTo = readExpansion(snapshot);
  const expandTo = cached.expandTo, expand = !!expandTo && draft?.expand !== false, key = expand ? "expanded" : "plain";
  let source = cached[key];
  if (!source) {
    const read = readSource(snapshot, expand ? expandTo : null);
    source = cached[key] = {...read, guess: !read.table && !read.sourceTooLarge
      && detectWorkbookRangeHeaders(read.workbook, read.sheetId, {start: read.bounds.topLeft, end: read.bounds.bottomRight})};
  }
  const {workbook, sheetId, table, bounds, width} = source;
  let errorCode: typeof source.errorCode | "noDataRows" | "noColumns" = source.errorCode;
  const hasHeaders = table ? table.hasHeaders : draft?.hasHeaders ?? (source.guess || source.sourceTooLarge);
  const columns = source.sourceTooLarge ? [] : Array.from({length: width}, (_, index) => ({columnIndex: index,
    columnLabel: colToLetter(bounds.topLeft.col + index), name: table?.columns[index]?.name
      ?? (hasHeaders ? workbook.cell(sheetId, {row: bounds.topLeft.row, col: bounds.topLeft.col + index})?.input.trim() || null : null)}));
  const columnIndexes = draft?.columnIndexes ? [...new Set(draft.columnIndexes.filter(index => Number.isSafeInteger(index) && index >= 0 && index < width))] : columns.map(column => column.columnIndex);
  if (!table && hasHeaders && bounds.topLeft.row === bounds.bottomRight.row) errorCode ??= "noDataRows";
  const enabled = !errorCode;
  if (!columnIndexes.length) errorCode ??= "noColumns";
  const operation = table ? {kind: "table.removeDuplicates" as const, tableId: table.id, columnIndexes}
    : {kind: "range.removeDuplicates" as const, sheetId, range: {start: bounds.topLeft, end: bounds.bottomRight}, hasHeaders, columnIndexes};
  return ownData({enabled, canApply: !errorCode, errorCode, columns, input: {hasHeaders, columnIndexes, expand},
    expandToLabel: expandTo ? `${coordToLabel(expandTo.start)}:${coordToLabel(expandTo.end)}` : null, hasHeadersLocked: !!table,
    sourceRangeLabel: `${coordToLabel(bounds.topLeft)}:${coordToLabel(bounds.bottomRight)}`,
    command: !errorCode ? {kind: "session.removeDuplicates" as const, expectedRevision: workbook.revision, operation} : null});
}
