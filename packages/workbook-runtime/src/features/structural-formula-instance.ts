import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { rewriteStructuralGeneratedFormulaReferences } from "./structural-generated-formula-references";
import type { CellCoord } from "@msheet/core/types";
import { translateFormulaReferences } from "@msheet/formula-language";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { rewriteStructuralFormulaReferences } from "./structural-formula-references";

/** Exact projection for one pre-existing rule cell. Instantiate the old formula
 * first: transforming its anchor template first can corrupt other instances.
 * Rule identity, population, inserted-cell coverage and compact segmentation
 * belong to the caller; this projection never splits a semantic rule. */
export function projectStructuralFormulaInstance(input: {
  readonly generatedRegions?: readonly GeneratedReferenceRegion[];
  readonly formula: string; readonly anchor: Immutable<CellCoord>; readonly cell: Immutable<CellCoord>;
  readonly host: {readonly id: string; readonly name: string};
  /** Physical owner of cell when the formula resolves unqualified references
   * on another sheet (for example a worksheet-scoped name). */
  readonly cellSheetId?: string;
  readonly target: {readonly id: string; readonly name: string};
}, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  for (const point of [input.anchor, input.cell]) {
    if (![point.row, point.col].every(n => Number.isSafeInteger(n) && n >= 0 && n < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid relative formula coordinate.");
  }
  const destination = (input.cellSheetId ?? input.host.id) === input.target.id ? splice.mapIndex(input.cell[axis]) : input.cell[axis];
  if (destination === null) return null;
  budget.charge("maxExpressionSteps", input.formula.length);
  const instantiated = translateFormulaReferences(input.formula, input.cell.row - input.anchor.row, input.cell.col - input.anchor.col);
  const formula = input.generatedRegions ? rewriteStructuralGeneratedFormulaReferences(instantiated, input.host.name, input.target.name, input.generatedRegions, axis, splice, budget)
    : rewriteStructuralFormulaReferences(instantiated, input.host.name, input.target.name, axis, splice, budget);
  budget.charge("maxMaterializedCells", 1);
  return ownData({cell: {...input.cell, [axis]: destination}, formula});
}
