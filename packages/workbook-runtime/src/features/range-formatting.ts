import type { CellRange } from "@msheet/core/types";
import { prepareRangeTargets } from "./range-targets";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { prepareAuthoredFormatPatch, type CellFormattingPatch } from "../model/authored-cell-format";

/** Materialize a local range union within the command budget. Root dispatch
 * applies ordinary formatting protection and generated-cell ownership checks. */
export function prepareRangeFormatting(ranges: readonly Immutable<CellRange>[], format: CellFormattingPatch,
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget,
  merges: Readonly<Record<string, Immutable<CellRange>>> = {}) {
  prepareAuthoredFormatPatch(format);
  const patch = ownData(format);
  return ownData(prepareRangeTargets(ranges, grid, budget, merges).map(target => {
    budget.charge("maxMaterializedCells", 1);
    return {...target, format: patch};
  }));
}
