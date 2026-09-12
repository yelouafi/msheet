import {createCalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import {prepareSheetDimensions} from "./features/sheet-dimensions";
import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState} from "./model/workbook";
import type {WorkbookResolvedRowHeights} from "./row-height-resolver";
import {MIN_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";

/** Host measurement results never grant arbitrary workbook mutation authority. */
export function prepareResolvedRowHeights(state: Immutable<WorkbookState>, input: WorkbookResolvedRowHeights, limits: CalculationLimits) {
  const result = ownData(input), budget = createCalculationBudget(limits);
  if (!result || !Array.isArray(result.updates) || !Array.isArray(result.automaticRows))
    throw new TypeError("Expected measured row dimensions and provenance.");
  let sheets = state.document.sheets;
  const updated = new Set<string>();
  for (const update of result.updates) {
    budget.charge("maxExpressionSteps", 1);
    if (!update || typeof update.sheetId !== "string" || !Object.hasOwn(sheets, update.sheetId) || updated.has(update.sheetId))
      throw new TypeError("Measured row dimensions require distinct existing worksheets.");
    updated.add(update.sheetId);
    const sheet = sheets[update.sheetId];
    const rowHeights = prepareSheetDimensions(sheet.rowHeights, sheet.gridRows, "row", update.writes, budget);
    if (rowHeights !== sheet.rowHeights) sheets = ownData({...sheets, [update.sheetId]: {...sheet, rowHeights}});
  }
  const seen = new Set<string>();
  for (const row of result.automaticRows) {
    budget.charge("maxMaterializedCells", 1);
    const sheet = row && typeof row.sheetId === "string" && Object.hasOwn(sheets, row.sheetId) ? sheets[row.sheetId] : undefined;
    const key = row && `${row.sheetId}:${row.row}`;
    if (!sheet || !Number.isSafeInteger(row.row) || row.row < 0 || row.row >= sheet.gridRows || seen.has(key)
      || typeof row.size !== "number" || !Number.isFinite(row.size) || row.size < MIN_ROW_HEIGHT || row.size > Number.MAX_SAFE_INTEGER
      || row.baseSize !== null && (typeof row.baseSize !== "number" || !Number.isFinite(row.baseSize) || row.baseSize < MIN_ROW_HEIGHT || row.baseSize > Number.MAX_SAFE_INTEGER)
      || sheet.rowHeights[row.row] !== row.size)
      throw new TypeError("Automatic row provenance must match the prepared dimensions.");
    seen.add(key);
  }
  return {state: sheets === state.document.sheets ? state : ownData({...state, document: {...state.document, sheets}}), automaticRows: result.automaticRows};
}
