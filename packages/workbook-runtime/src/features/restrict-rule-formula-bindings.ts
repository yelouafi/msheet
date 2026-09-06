import type { CellRange, SelectionRange } from "@msheet/core/types";
import type { RuleFormulaBindingSlot, StructuralFormulaBinding } from "../model/rule-formula-binding";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";

/** Narrow coverage without moving cells or rewriting their formula programs. */
export function restrictRuleFormulaBindings(slots: readonly Immutable<RuleFormulaBindingSlot>[],
  coverage: readonly Immutable<CellRange>[], budget: CalculationBudget) {
  budget.charge("maxMaterializedCells", coverage.length + slots.length);
  const ranges = unionRuleRanges(coverage.map(range => ({start: {...range.start}, end: {...range.end}})), budget);
  const result: RuleFormulaBindingSlot[] = [];
  for (const slot of slots) {
    const bindings: Immutable<StructuralFormulaBinding>[] = [];
    for (const binding of slot.bindings) for (const range of ranges) {
      budget.charge("maxDependencyEdges", 1);
      const start = {row: Math.max(range.start.row, binding.range.start.row), col: Math.max(range.start.col, binding.range.start.col)};
      const end = {row: Math.min(range.end.row, binding.range.end.row), col: Math.min(range.end.col, binding.range.end.col)};
      if (start.row > end.row || start.col > end.col) continue;
      budget.charge("maxMaterializedCells", 1);
      bindings.push(ownData({...binding, range: {start, end} satisfies SelectionRange}));
    }
    result.push({formula: slot.formula, bindings});
  }
  return ownData(result);
}
