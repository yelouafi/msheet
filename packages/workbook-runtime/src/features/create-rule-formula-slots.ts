import type {CellCoord, CellRange} from "@msheet/core/types";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {unionRuleRanges} from "../internal/row-range-permutation";
/** Capture the original formula basis before clipping or moving coverage. */
export function createRuleFormulaSlots(formulas: readonly string[], ranges: readonly Immutable<CellRange>[], anchor: Readonly<CellCoord>,
  host: {readonly id: string; readonly name: string}, budget: CalculationBudget) {
  if (!formulas.length) return undefined;
  budget.charge("maxMaterializedCells", ranges.length);
  const coverage = unionRuleRanges(ranges.map(range => ({start: {...range.start}, end: {...range.end}})), budget);
  return ownData([...new Set(formulas)].map(formula => {
    budget.charge("maxMaterializedCells", coverage.length + 1);
    return {formula, bindings: coverage.map(range => ({range,
      basis: {formula, anchor, host: {id: host.id, name: host.name}, target: {id: host.id, name: host.name}}, transforms: []}))};
  }));
}
