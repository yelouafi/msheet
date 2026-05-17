import type {
  SpreadsheetTable,
  SpreadsheetTableRemoveDuplicatesResult,
  SpreadsheetTableSortKey,
  SpreadsheetTableSortResult,
  SpreadsheetTableStyleOptions,
} from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function setTableTotalRow(
  tableIdOrName: string,
  showTotals: boolean,
): SpreadsheetTable | null {
  const table = session.setTableTotalRow(tableIdOrName, showTotals);
  if (table) {
    session.dismissClipboardOverlay();
  }
  return table;
}

export function setTableStyleOptions(
  tableIdOrName: string,
  options: Partial<SpreadsheetTableStyleOptions>,
): SpreadsheetTable | null {
  const table = session.setTableStyleOptions(tableIdOrName, options);
  if (table) {
    session.dismissClipboardOverlay();
  }
  return table;
}

export function renameTable(tableIdOrName: string, name: string): boolean {
  const renamed = session.renameTable(tableIdOrName, name);
  if (renamed) {
    session.dismissClipboardOverlay();
  }
  return renamed;
}

export function removeTable(tableIdOrName: string): boolean {
  const removed = session.removeTable(tableIdOrName);
  if (removed) {
    session.dismissClipboardOverlay();
  }
  return removed;
}

export function removeTableDuplicates(
  tableIdOrName: string,
  columnIndexes: readonly number[],
): SpreadsheetTableRemoveDuplicatesResult | null {
  const result = session.removeTableDuplicates(tableIdOrName, columnIndexes);
  if (result && result.removedRowCount > 0) {
    session.dismissClipboardOverlay();
  }
  return result;
}

export function sortTableByColumns(
  tableIdOrName: string,
  sortKeys: readonly SpreadsheetTableSortKey[],
): SpreadsheetTableSortResult | null {
  const result = session.sortTableByColumns(tableIdOrName, sortKeys);
  if (result) {
    session.dismissClipboardOverlay();
  }
  return result;
}
