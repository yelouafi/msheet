import type { AreaReference } from "../model/area-reference";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import type { CalculationBudget } from "../model/calculation-limits";
import { projectStructuralGeneratedReferenceRanges } from "./structural-generated-reference-ranges";

/** Transform a decoded reference. Generated membership follows its retained owner;
 * authored membership follows the splice. Later consumers choose traversal order. */
export function projectStructuralAreaReference(reference: Immutable<AreaReference>, targetSheetId: string,
  axis: "row" | "col", splice: AxisSplice, regions: readonly GeneratedReferenceRegion[], budget: CalculationBudget): Immutable<AreaReference> | null {
  if (reference.sheetId !== targetSheetId) return reference;
  const areas = [];
  for (const area of reference.areas) {
    budget.charge("maxCellReads", 1);
    const projected = projectStructuralGeneratedReferenceRanges(area, regions, axis, splice, budget);
    budget.charge("maxMaterializedCells", projected.length);
    for (const piece of projected) areas.push(piece);
  }
  return areas.length ? ownData({sheetId: reference.sheetId, areas: unionRuleRanges(areas, budget)}) : null;
}
