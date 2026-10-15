import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import type { SpreadsheetTable } from "@msheet/core/types";
import { ownData, type Immutable } from "./internal/owned-data";
import type { AuthoredPivot, AuthoredSheet, PivotSource } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import { decodeDocumentPivotCalculations } from "./features/document-pivot-calculations";
import { validateDocumentPivotPlacements } from "./features/document-pivot-placements";
import { preparePivotProjection } from "./features/pivot-projection";

/** Private reconstruction composition: decode the saved Pivot results as
 * retained inputs, check that their reports fit the worksheets, and project
 * their generated regions. Whether a result still agrees with its source is
 * not decided here but after the formulas are recalculated, against the
 * recalculated cells (see reconstruct-document-pivot-agreement). A saved
 * output that differs from its recomputation from the retained snapshot is
 * replaced by the recomputation and listed in `disagreeing`. */
export function reconstructDocumentPivots(input: {
  readonly results: unknown;
  readonly owners: Readonly<Record<string, Immutable<AuthoredPivot>>>;
  readonly sources: Readonly<Record<string, Immutable<PivotSource>>>;
  readonly sheets: Readonly<Record<string, Immutable<AuthoredSheet>>>;
  readonly tables: Readonly<Record<string, Immutable<SpreadsheetTable>>>;
  readonly locale: string;
}, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend, inputsOnly = false) {
  const disagreeing = new Set<string>();
  const pivots = decodeDocumentPivotCalculations(input.results, input.owners, input.sources, input.locale, budget, numericBackend, disagreeing, inputsOnly);
  // Saved worksheet results are a cache that recalculation replaces, so they cannot block a report's place.
  validateDocumentPivotPlacements({...input, calculatedCells: {}, calculations: pivots}, budget);
  const owners = Object.values(input.owners);
  budget.charge("maxMaterializedCells", owners.length);
  const generated = preparePivotProjection(owners.map(owner => ({id: owner.id, sheetId: owner.sheetId,
    anchor: owner.anchor, layout: pivots[owner.id].layout})), {}, budget);
  return ownData({pivots, generated, disagreeing: [...disagreeing]});
}
