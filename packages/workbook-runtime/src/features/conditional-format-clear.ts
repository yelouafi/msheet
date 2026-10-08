import type { CellRange, ConditionalFormatCondition } from "@msheet/core/types";
import {rewriteConditionalFormatConditionFormulas} from "@msheet/core/conditional-format-formulas";
import {translateFormulaReferences} from "@msheet/formula-language";
import {detachData} from "../internal/detach-data";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { projectConditionalFormatFormulaLabels } from "./project-conditional-format-formula-labels";
import type { AuthoredConditionalFormatRule as ConditionalFormatRule } from "../model/workbook";
import { restrictRuleFormulaBindings } from "./restrict-rule-formula-bindings";
import { normalizeBounds } from "@msheet/core/bounds";
import type { CalculationBudget } from "../model/calculation-limits";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";

type Rect = ReturnType<typeof normalizeBounds>;
function overlap(a: Rect, b: Rect) {
  return a.topLeft.row <= b.bottomRight.row && b.topLeft.row <= a.bottomRight.row
    && a.topLeft.col <= b.bottomRight.col && b.topLeft.col <= a.bottomRight.col;
}

/** Clear rectangular coverage without visiting cells. A semantic Pivot scope is
 * indivisible: touching its materialized coverage removes the whole rule. */
export function prepareConditionalFormatClear(current: readonly Immutable<ConditionalFormatRule>[],
  ranges: readonly Immutable<CellRange>[], grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget,
  registry?: FormulaFunctionRegistryReadView) {
  if (!Array.isArray(ranges)) throw new TypeError("Expected conditional-format clear ranges.");
  budget.charge("maxMaterializedCells", ranges.length);
  const cuts = ranges.map(range => {
    if (!range || range.sheet !== undefined || ![range.start, range.end].every(coord => coord
      && Number.isSafeInteger(coord.row) && Number.isSafeInteger(coord.col) && coord.row >= 0 && coord.col >= 0
      && coord.row < grid.rows && coord.col < grid.cols)) throw new TypeError("Clear ranges must be inside the worksheet.");
    return normalizeBounds(range);
  });
  if (!cuts.length) return current;
  const result: Immutable<ConditionalFormatRule>[] = [];
  for (const rule of current) {
    budget.charge("maxMaterializedCells", 1 + rule.ranges.length);
    let pieces = rule.ranges.map(range => normalizeBounds(range)), touched = false;
    for (const cut of cuts) {
      const next: Rect[] = [];
      for (const piece of pieces) {
        budget.charge("maxDependencyEdges", 1);
        if (!overlap(piece, cut)) {next.push(piece); continue;}
        touched = true;
        if (rule.scope) break;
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
      if (rule.scope && touched) break;
      pieces = next;
    }
    if (!touched) {result.push(rule); continue;}
    if (rule.scope || !pieces.length) continue;
    // Legacy coverage may have no anchor; pin its original basis before slicing.
    let formulaAnchor = rule.formulaAnchor ?? normalizeBounds(rule.ranges[0]).topLeft;
    const retained = pieces.map(piece => ({start: piece.topLeft, end: piece.bottomRight}));
    const formulaBindings = rule.formulaBindings === undefined ? undefined : restrictRuleFormulaBindings(rule.formulaBindings, retained, budget);
    const threshold = rule.condition.type === "colorScale" || rule.condition.type === "dataBar" || rule.condition.type === "iconSet";
    let condition = rule.condition;
    if (formulaBindings || threshold) {
      budget.charge("maxCellReads", retained.length);
      if (!retained.some(range => formulaAnchor.row >= range.start.row && formulaAnchor.row <= range.end.row
        && formulaAnchor.col >= range.start.col && formulaAnchor.col <= range.end.col)) {
        const previous = formulaAnchor;
        formulaAnchor = retained[0].start;
        // Threshold formulas are evaluated once at the rule anchor, unlike
        // scalar formulas evaluated at each covered cell. Rebase an ordinary
        // threshold to surviving coverage just as retained programs are projected
        // below; otherwise a cleared cell continues to control its population.
        if (!formulaBindings) condition = rewriteConditionalFormatConditionFormulas(detachData<ConditionalFormatCondition>(condition), formula => {
          budget.charge("maxExpressionSteps", formula.length);
          return translateFormulaReferences(formula, formulaAnchor.row - previous.row, formulaAnchor.col - previous.col);
        });
      }
    }
    result.push(ownData({...rule, condition, formulaAnchor, ranges: retained, ...(formulaBindings === undefined ? {}
      : projectConditionalFormatFormulaLabels(rule.condition, formulaBindings, formulaAnchor, budget, registry))}));
  }
  return equalData(result, current) ? current : ownData(result);
}
