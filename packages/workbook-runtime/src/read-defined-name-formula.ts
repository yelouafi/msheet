import type {CellCoord} from "@msheet/core/types";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {createNameFormulaReader} from "./features/name-formula-reader";
import {ownData, type Immutable} from "./internal/owned-data";
import type {CalculationBudget} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";

/** Resolve one exact named formula at any caller, including callers with no
 * stored cell. Keep references live; do not evaluate or cache their values. */
export function readDefinedNameFormula(state: Immutable<WorkbookState>, key: string,
  sheetId: string, cell: Readonly<CellCoord>, registry: FormulaFunctionRegistryReadView,
  budget: CalculationBudget) {
  if (typeof key !== "string") throw new TypeError("Expected a defined-name identity.");
  if (!Object.hasOwn(state.document.namedRanges, key)) return null;
  const definition = state.document.namedRanges[key];
  if (definition.refersTo === undefined) return null;
  const referenceSheetId = definition.scope?.kind === "worksheet" ? definition.scope.sheetId : sheetId;
  if (definition.referenceError || !Object.hasOwn(state.document.sheets, definition.sheetId)) return ownData({input: "=#REF!", referenceSheetId});
  // Live structured references stay structured so later table growth and
  // column edits retain their meaning. Historical conversion is resolved by
  // the same binding reader used during calculation.
  const input = createNameFormulaReader(budget, registry).resolve(definition, {sheetId, cell})!;
  return ownData({input, referenceSheetId});
}
