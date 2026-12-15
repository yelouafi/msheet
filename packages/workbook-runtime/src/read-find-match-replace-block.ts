import {isProtectedCellEditable} from "./features/cell-command-protection";
import {selectCandidateCellLayer} from "./features/candidate-cell";
import {hasStoredCell} from "./internal/cell-store";
import type {Immutable} from "./internal/owned-data";
import type {CalculationBudget} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";
import type {WorkbookFindMatch} from "./read-find-cells";

/** Pivot ownership takes precedence over protection, including blank region cells.
 * Protection uses the same authored/axis formats and editable grants as writes. */
export function readFindMatchReplaceBlock(state: Immutable<WorkbookState>, match: Pick<WorkbookFindMatch, "sheetId" | "row" | "col">,
  budget: CalculationBudget): "pivot" | "protected" | undefined {
  if (!Object.hasOwn(state.document.sheets, match.sheetId)) throw new RangeError("Find match worksheet does not exist.");
  if (isPivotOwnedFindMatch(state, match, budget)) return "pivot";
  const sheet = state.document.sheets[match.sheetId];
  if (sheet.protection && !isProtectedCellEditable(sheet.protection, sheet.cells, match.row, match.col, budget,
    {rowFormats: sheet.rowFormats, columnFormats: sheet.columnFormats})) return "protected";
  return undefined;
}

/** Pivot-only ownership check for Replace All proposals, with no protection reads. */
export function isPivotOwnedFindMatch(state: Immutable<WorkbookState>, match: Pick<WorkbookFindMatch, "sheetId" | "row" | "col">,
  budget: CalculationBudget): boolean {
  const generated = state.calculation.generated[match.sheetId];
  const layer = selectCandidateCellLayer(hasStoredCell(generated?.cells ?? null, match.row, match.col), generated?.regions,
    match.row, match.col, budget, undefined, false, false);
  return layer === "generated" || layer === "regionBlank";
}
