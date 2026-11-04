import {resolveWorksheetDefaultRowHeight, MIN_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {ownData, type Immutable} from "./internal/owned-data";
import {readDocumentRecord} from "./model/document-record";
import type {CalculationBudget} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";
import type {WorkbookAutomaticRowHeight} from "./row-height-resolver";

export function decodeAutomaticRows(input: unknown, sheets: Immutable<WorkbookState>["document"]["sheets"], budget: CalculationBudget): readonly WorkbookAutomaticRowHeight[] {
  if (input === undefined) return [];
  if (!Array.isArray(input)) throw new TypeError("Expected automatic row heights.");
  budget.charge("maxMaterializedCells", input.length);
  const values = ownData(input);
  const result: WorkbookAutomaticRowHeight[] = [], seen = new Set<string>();
  for (const item of values) {
    const row = readDocumentRecord(item, ["sheetId", "row", "baseSize", "size"]);
    const sheet = typeof row.sheetId === "string" && Object.hasOwn(sheets, row.sheetId) ? sheets[row.sheetId] : undefined;
    if (!sheet || typeof row.row !== "number" || !Number.isSafeInteger(row.row) || row.row < 0 || row.row >= sheet.gridRows
      || typeof row.size !== "number" || !Number.isFinite(row.size) || row.size > Number.MAX_SAFE_INTEGER
      || row.baseSize !== null && (typeof row.baseSize !== "number" || !Number.isFinite(row.baseSize) || row.baseSize < MIN_ROW_HEIGHT || row.baseSize > Number.MAX_SAFE_INTEGER)
      || row.size <= (row.baseSize === null ? resolveWorksheetDefaultRowHeight(sheet) : row.baseSize as number)
      || sheet.rowHeights[row.row] !== row.size || seen.has(`${row.sheetId}:${row.row}`))
      throw new TypeError("Automatic row heights must match unique expanded worksheet dimensions.");
    seen.add(`${row.sheetId}:${row.row}`);
    result.push({sheetId: row.sheetId as string, row: row.row, size: row.size, baseSize: row.baseSize as number | null});
  }
  return ownData(result);
}

export function withAutomaticRows(state: Immutable<WorkbookState>, rows: readonly WorkbookAutomaticRowHeight[]): Immutable<WorkbookState> {
  const previous = state.automaticRows ?? [];
  if (previous.length === rows.length && previous.every((row, index) => {
    const next = rows[index]; return row.sheetId === next.sheetId && row.row === next.row && row.size === next.size && row.baseSize === next.baseSize;
  })) return state;
  return ownData({...state, automaticRows: rows});
}

/** Apply at the owning mutation so subsequent batch members see current minima.
 * Any future command changing a sheet default must remap automaticRows whose
 * baseSize is null so their expansion remains relative to the new default. */
export function mapAutomaticRows(state: Immutable<WorkbookState>, budget: CalculationBudget,
  project: (row: WorkbookAutomaticRowHeight) => WorkbookAutomaticRowHeight | null): Immutable<WorkbookState> {
  if (!state.automaticRows?.length) return state;
  const rows: WorkbookAutomaticRowHeight[] = [];
  for (const row of state.automaticRows) {
    budget.charge("maxMaterializedCells", 1);
    const next = project(row);
    if (next) rows.push(next);
  }
  return withAutomaticRows(state, rows);
}
