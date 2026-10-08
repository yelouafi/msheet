import {decodeAutomaticRows, withAutomaticRows} from "./automatic-row-heights";
import {createCalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import {prepareSheetDimensions} from "./features/sheet-dimensions";
import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState} from "./model/workbook";
import type {WorkbookResolvedRowHeights} from "./row-height-resolver";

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
  const automaticRows = decodeAutomaticRows(result.automaticRows, sheets, budget);
  const dimensions = sheets === state.document.sheets ? state : ownData({...state, document: {...state.document, sheets}});
  return {state: withAutomaticRows(dimensions, automaticRows), automaticRows};
}
