import type { CellRange } from "@msheet/core/types";
import { normalizeBounds, doBoundsIntersect } from "@msheet/core/bounds";
import type { AuthoredDataValidationRule } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";
import { restrictRuleFormulaBindings } from "./restrict-rule-formula-bindings";

/** Subtract coverage while preserving the coordinate basis of surviving formulas. */
export function prepareDataValidationClear(current: readonly Immutable<AuthoredDataValidationRule>[],
  ranges: readonly Immutable<CellRange>[], budget: CalculationBudget) {
  budget.charge("maxMaterializedCells", ranges.length);
  const cuts = ranges.map(normalizeBounds), result: Immutable<AuthoredDataValidationRule>[] = [];
  let changed = false;
  for (const rule of current) {
    budget.charge("maxMaterializedCells", 1 + rule.ranges.length);
    let pieces = rule.ranges.map(normalizeBounds), touched = false;
    for (const cut of cuts) {
      const next: typeof pieces = [];
      for (const piece of pieces) {
        budget.charge("maxDependencyEdges", 1);
        if (!doBoundsIntersect(piece, cut)) {next.push(piece); continue;}
        touched = true;
        const top = Math.max(piece.topLeft.row, cut.topLeft.row), bottom = Math.min(piece.bottomRight.row, cut.bottomRight.row);
        const left = Math.max(piece.topLeft.col, cut.topLeft.col), right = Math.min(piece.bottomRight.col, cut.bottomRight.col);
        const emit = (r1: number, c1: number, r2: number, c2: number) => {
          if (r1 > r2 || c1 > c2) return;
          budget.charge("maxMaterializedCells", 1);
          next.push({topLeft: {row: r1, col: c1}, bottomRight: {row: r2, col: c2}});
        };
        emit(piece.topLeft.row, piece.topLeft.col, top - 1, piece.bottomRight.col);
        emit(bottom + 1, piece.topLeft.col, piece.bottomRight.row, piece.bottomRight.col);
        emit(top, piece.topLeft.col, bottom, left - 1);
        emit(top, right + 1, bottom, piece.bottomRight.col);
      }
      pieces = next;
    }
    if (!touched) {result.push(rule); continue;}
    changed = true;
    if (!pieces.length) continue;
    budget.charge("maxMaterializedCells", pieces.length);
    const retained = pieces.map(piece => ({start: piece.topLeft, end: piece.bottomRight}));
    const formulaBindings = rule.formulaBindings === undefined ? undefined : restrictRuleFormulaBindings(rule.formulaBindings, retained, budget);
    const condition = rule.condition.kind === "number" && (rule.condition.operand.kind === "formula" || rule.condition.operand2?.kind === "formula")
      ? {...rule.condition, formulaAnchor: rule.condition.formulaAnchor ?? normalizeBounds(rule.ranges[0]).topLeft} : rule.condition;
    result.push(ownData({...rule, ranges: retained, condition, ...(formulaBindings === undefined ? {} : {formulaBindings})}));
  }
  return changed ? ownData(result) : current;
}
