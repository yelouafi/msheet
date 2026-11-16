import {selectCandidateCellLayer} from "./features/candidate-cell";
import {hasStoredCell} from "./internal/cell-store";
import type {Immutable} from "./internal/owned-data";
import type {CalculationBudget} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";
import type {WorkbookFindMatch} from "./read-find-cells";

/** Generated content and blank coordinates inside its region share write ownership.
 * No candidate read; retain the layer policy's dependency charge per region. */
export function isGeneratedOwnedFindMatch(state: Immutable<WorkbookState>, match: Pick<WorkbookFindMatch, "sheetId" | "row" | "col">,
  budget: CalculationBudget): boolean {
  const generated = state.calculation.generated[match.sheetId];
  const layer = selectCandidateCellLayer(hasStoredCell(generated?.cells ?? null, match.row, match.col), generated?.regions,
    match.row, match.col, budget, undefined, false, false);
  return layer === "generated" || layer === "regionBlank";
}
