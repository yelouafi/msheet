import { getNamedRangeScope } from "@msheet/core/named-ranges";
import type { CellCoord, NamedRange } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { projectStructuralFormulaInstance } from "./structural-formula-instance";

/** Exact single-use name projection. A scoped name resolves references on its
 * scope sheet, while its caller coordinate still moves with the caller sheet.
 * Persisted multi-caller programs and lifecycle ownership remain root work. */
export function projectStructuralNameInstance(name: Immutable<NamedRange>, caller: {readonly sheetId: string; readonly cell: Immutable<CellCoord>},
  sheets: Readonly<Record<string, {readonly id: string; readonly name: string}>>, targetId: string,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (name.refersTo === undefined || name.referenceError) throw new TypeError("Expected a valid formula-name definition.");
  const scope = getNamedRangeScope(name);
  const host = sheets[scope.kind === "worksheet" ? scope.sheetId : caller.sheetId], target = sheets[targetId];
  if (!host || !target || !sheets[caller.sheetId]) throw new TypeError("Missing named-formula worksheet owner.");
  return projectStructuralFormulaInstance({formula: name.refersTo, anchor: name.baseCell ?? name.start,
    cell: caller.cell, cellSheetId: caller.sheetId, host, target}, axis, splice, budget);
}
