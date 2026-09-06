import type { CellCoord, CellRange, SelectionRange } from "@msheet/core/types";
import type { RuleFormulaBindingSlot } from "../model/rule-formula-binding";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";
import { restrictRuleFormulaBindings } from "./restrict-rule-formula-bindings";
import { unionRuleRanges } from "../internal/row-range-permutation";

/** Keep the coordinate basis of surviving cells. Newly covered cells and new
 * operands use the currently authored formula and anchor. No cell enumeration. */
export function updateRuleFormulaSlots(previous: readonly Immutable<RuleFormulaBindingSlot>[], formulas: readonly string[],
  host: {readonly id: string; readonly name: string}, anchor: Immutable<CellCoord>, coverage: readonly Immutable<CellRange>[], budget: CalculationBudget) {
  budget.charge("maxMaterializedCells", previous.length + formulas.length + coverage.length);
  const existing = new Map(previous.map(slot => [slot.formula, slot]));
  const ranges = unionRuleRanges(coverage.map(range => ({start: {...range.start}, end: {...range.end}})), budget);
  const slots: Immutable<RuleFormulaBindingSlot>[] = [];
  for (const formula of formulas) {
    budget.charge("maxExpressionSteps", formula.length);
    const retained = existing.get(formula);
    const preserved = retained ? restrictRuleFormulaBindings([retained], ranges, budget)[0].bindings : [];
    let uncovered: SelectionRange[] = ranges;
    for (const binding of preserved) {
      const next: SelectionRange[] = [];
      for (const piece of uncovered) {
        budget.charge("maxDependencyEdges", 1);
        const top = Math.max(piece.start.row, binding.range.start.row), bottom = Math.min(piece.end.row, binding.range.end.row);
        const left = Math.max(piece.start.col, binding.range.start.col), right = Math.min(piece.end.col, binding.range.end.col);
        if (top > bottom || left > right) {next.push(piece); continue;}
        const emit = (r1: number, c1: number, r2: number, c2: number) => {
          if (r1 > r2 || c1 > c2) return;
          budget.charge("maxMaterializedCells", 1);
          next.push({start: {row: r1, col: c1}, end: {row: r2, col: c2}});
        };
        emit(piece.start.row, piece.start.col, top - 1, piece.end.col);
        emit(bottom + 1, piece.start.col, piece.end.row, piece.end.col);
        emit(top, piece.start.col, bottom, left - 1);
        emit(top, right + 1, bottom, piece.end.col);
      }
      uncovered = next;
    }
    budget.charge("maxMaterializedCells", uncovered.length + preserved.length + 1);
    slots.push(ownData({formula, bindings: [...preserved, ...uncovered.map(range => ({range, basis: {formula, anchor, host, target: host}, transforms: []}))]}));
  }
  return slots.length ? ownData(slots) : undefined;
}
