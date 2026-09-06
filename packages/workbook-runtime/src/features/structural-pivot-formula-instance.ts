import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { rewriteStructuralGeneratedFormulaReferences } from "./structural-generated-formula-references";
import type { CellCoord } from "@msheet/core/types";
import { translateFormulaReferences } from "@msheet/formula-language";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { projectStructuralPivotAnchor } from "./structural-pivot-anchors";
import { rewriteStructuralFormulaReferences } from "./structural-formula-references";

/** Project a retained generated caller at a report offset. Its existence and
 * movement follow the report origin, independently of worksheet row survival.
 * Captured generated regions override worksheet reference movement. Refreshed
 * report membership is settled separately by the semantic scope participant. */
export function projectStructuralPivotFormulaInstance(input: {
  readonly generatedRegions?: readonly GeneratedReferenceRegion[];
  readonly formula: string;
  readonly formulaAnchor: Immutable<CellCoord>;
  readonly reportAnchor: Immutable<CellCoord>;
  readonly offset: Immutable<CellCoord>;
  readonly host: {readonly id: string; readonly name: string};
  readonly target: {readonly id: string; readonly name: string};
}, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  const moved = input.host.id === input.target.id ? projectStructuralPivotAnchor(input.reportAnchor, axis, splice) : input.reportAnchor;
  const source = {row: input.reportAnchor.row + input.offset.row, col: input.reportAnchor.col + input.offset.col};
  const cell = {row: moved.row + input.offset.row, col: moved.col + input.offset.col};
  for (const point of [input.formulaAnchor, input.reportAnchor, input.offset, source, cell]) {
    if (![point.row, point.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid Pivot formula coordinate.");
  }
  budget.charge("maxExpressionSteps", input.formula.length);
  const instantiated = translateFormulaReferences(input.formula, source.row - input.formulaAnchor.row, source.col - input.formulaAnchor.col);
  const formula = input.generatedRegions ? rewriteStructuralGeneratedFormulaReferences(instantiated, input.host.name, input.target.name, input.generatedRegions, axis, splice, budget)
    : rewriteStructuralFormulaReferences(instantiated, input.host.name, input.target.name, axis, splice, budget);
  budget.charge("maxMaterializedCells", 1);
  return ownData({cell, formula});
}
