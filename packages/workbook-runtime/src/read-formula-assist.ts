import { getFormulaAutocomplete, getFormulaSignatureHelp, type FormulaAutocompleteOptions, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { CellCoord } from "@msheet/core/types";
import { ownData } from "./internal/owned-data";
import type { WorkbookState } from "./model/workbook";
import type { Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";

/** Formula-language queries use this version's settings, definitions and packs. */
export function readFormulaAssist(state: Immutable<WorkbookState>, registry: FormulaFunctionRegistryReadView,
  sheetId: string, cell: Readonly<CellCoord>, input: string, cursor: number, budget: CalculationBudget) {
  const sheet = state.document.sheets[sheetId];
  if (!sheet || !Number.isSafeInteger(cell.row) || !Number.isSafeInteger(cell.col) || cell.row < 0 || cell.col < 0
    || cell.row >= sheet.gridRows || cell.col >= sheet.gridCols) throw new RangeError("Invalid formula-assist cell.");
  if (typeof input !== "string" || !Number.isSafeInteger(cursor) || cursor < 0 || cursor > input.length) throw new TypeError("Invalid formula-assist input.");
  budget.charge("maxCellReads", input.length);
  const document = state.document;
  const sheetNames: Record<string, string> = Object.create(null);
  for (const [id, sheet] of Object.entries(document.sheets)) { budget.charge("maxCellReads", 1); sheetNames[id] = sheet.name; }
  budget.charge("maxCellReads", Object.keys(document.namedRanges).length);
  for (const table of Object.values(document.tables)) budget.charge("maxCellReads", table.columns.length + 1);
  // These established query helpers are read-only; their legacy option types
  // still describe mutable containers. No references escape in the result.
  const options = {...document.settings, currentSheetId: sheetId, currentCell: {...cell}, sheetNames,
    namedRanges: document.namedRanges as FormulaAutocompleteOptions["namedRanges"],
    tables: document.tables as FormulaAutocompleteOptions["tables"], functionRegistry: registry};
  return ownData({autocomplete: getFormulaAutocomplete(input, cursor, options), signature: getFormulaSignatureHelp(input, cursor, options)});
}
export type WorkbookFormulaAssist = ReturnType<typeof readFormulaAssist>;
