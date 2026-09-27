import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import {colToLetter, coordToLabel} from "@msheet/core/cell-address";
import {ownData} from "@msheet/core/owned-data";
import {CalculationLimitError, type SingleWorkbookCommand} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export const MAX_WORKBOOK_DUPLICATE_CLEANUP_CELLS = 100_000;

export interface WorkbookRemoveDuplicatesInput {
  readonly hasHeaders: boolean;
  readonly columnIndexes: readonly number[];
}
export interface WorkbookRemoveDuplicatesCommand {
  readonly kind: "session.removeDuplicates";
  readonly expectedRevision: number;
  readonly operation: Extract<SingleWorkbookCommand, {kind: "range.removeDuplicates" | "table.removeDuplicates"}>;
}
/** Semantic source capture. A one-cell selection expands to the current region;
 * an active table contributes its complete body regardless of filtered rows. */
function readSource(snapshot: WorkbookSessionSnapshot) {
  const workbook = snapshot.workbook, sheetId = snapshot.activeSheetId, active = snapshot.selection.activeCell;
  const table = Object.values(workbook.tables).find(table => {
    if (table.sheetId !== sheetId) return false;
    const b = normalizeBounds(table.range);
    return active.row >= b.topLeft.row && active.row <= b.bottomRight.row && active.col >= b.topLeft.col && active.col <= b.bottomRight.col;
  });
  let errorCode: "editing" | "invalidSelection" | "sourceTooLarge" | "noDataRows" | "noColumns" | "structuredRange" | null = snapshot.editing ? "editing" : null;
  let range = table?.range ?? snapshot.selection.ranges[0];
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
const sources = new WeakMap<WorkbookSessionSnapshot, ReturnType<typeof readSource>>();
/** Cache eligibility and source discovery for the captured immutable session
 * snapshot so toggling comparison columns does not rescan workbook cells. */
export function getWorkbookRemoveDuplicatesReadModel(snapshot: WorkbookSessionSnapshot, draft?: WorkbookRemoveDuplicatesInput) {
  let source = sources.get(snapshot);
  if (!source) {source = readSource(snapshot); sources.set(snapshot, source);}
  const {workbook, sheetId, table, bounds, width} = source;
  let errorCode: typeof source.errorCode | "noDataRows" | "noColumns" = source.errorCode;
  const hasHeaders = table ? table.hasHeaders : draft?.hasHeaders ?? true;
  const columns = source.sourceTooLarge ? [] : Array.from({length: width}, (_, index) => ({columnIndex: index,
    columnLabel: colToLetter(bounds.topLeft.col + index), name: table?.columns[index]?.name
      ?? (hasHeaders ? workbook.cell(sheetId, {row: bounds.topLeft.row, col: bounds.topLeft.col + index})?.input.trim() || null : null)}));
  const columnIndexes = draft ? [...new Set(draft.columnIndexes.filter(index => Number.isSafeInteger(index) && index >= 0 && index < width))] : columns.map(column => column.columnIndex);
  if (!table && hasHeaders && bounds.topLeft.row === bounds.bottomRight.row) errorCode ??= "noDataRows";
  const enabled = !errorCode;
  if (!columnIndexes.length) errorCode ??= "noColumns";
  const operation = table ? {kind: "table.removeDuplicates" as const, tableId: table.id, columnIndexes}
    : {kind: "range.removeDuplicates" as const, sheetId, range: {start: bounds.topLeft, end: bounds.bottomRight}, hasHeaders, columnIndexes};
  return ownData({enabled, canApply: !errorCode, errorCode, columns, input: {hasHeaders, columnIndexes}, hasHeadersLocked: !!table,
    sourceRangeLabel: `${coordToLabel(bounds.topLeft)}:${coordToLabel(bounds.bottomRight)}`,
    command: !errorCode ? {kind: "session.removeDuplicates" as const, expectedRevision: workbook.revision, operation} : null});
}
