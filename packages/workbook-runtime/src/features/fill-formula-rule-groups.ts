import {requireFiniteRuleEnumeration} from "./rule-enumeration-limit";
import { MAX_ROWS, MAX_COLS } from "@msheet/core/cell-address";
import type {CellCoord, SelectionRange} from "@msheet/core/types";
import {rewriteFormulaReferenceCoordinates, translateFormulaReferences, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {RuleFormulaBindingSlot, StructuralFormulaBinding} from "../model/rule-formula-binding";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {unionRuleRanges} from "../internal/row-range-permutation";
import {readStructuralFormulaBinding} from "./structural-formula-bindings";

/** Formula-only owners can be edited as one template only when translation is
 * reversible between their pieces. Statistical rules use a different contract:
 * their entire copied coverage must remain one population. */
export function groupFilledFormulaRule(slot: Immutable<RuleFormulaBindingSlot>, budget: CalculationBudget,
  registry?: FormulaFunctionRegistryReadView) {
  const groups: {anchor: Immutable<CellCoord>; formula: string; ranges: Immutable<SelectionRange>[]}[] = [];
  const add = (binding: Immutable<StructuralFormulaBinding>, range: Immutable<SelectionRange>) => {
    const anchor = range.start, formula = readStructuralFormulaBinding(binding, anchor, budget, registry);
    for (const group of groups) {
      budget.charge("maxExpressionSteps", formula.length + group.formula.length);
      if (translateFormulaReferences(formula, group.anchor.row - anchor.row, group.anchor.col - anchor.col) !== group.formula
        || translateFormulaReferences(group.formula, anchor.row - group.anchor.row, anchor.col - group.anchor.col) !== formula) continue;
      budget.charge("maxMaterializedCells", 1); group.ranges.push(range); return;
    }
    budget.charge("maxMaterializedCells", 1); groups.push({anchor, formula, ranges: [range]});
  };
  for (const binding of slot.bindings) {
    budget.charge("maxCellReads", 1);
    const step = binding.transforms[0];
    if (binding.transforms.length > 1 || step && step.kind !== "copy" && step.kind !== "translate") {
      requireFiniteRuleEnumeration(binding.range);
      // Arbitrary retained histories can contain earlier reference tombstones.
      // Resolve them exactly rather than infer their interior from corner values.
      for (let row = binding.range.start.row; row <= binding.range.end.row; row++)
        for (let col = binding.range.start.col; col <= binding.range.end.col; col++) {
          budget.charge("maxCellReads", 1);
          add(binding, {start: {row, col}, end: {row, col}});
        }
      continue;
    }
    const cuts = {row: new Set([binding.range.start.row, binding.range.end.row + 1]),
      col: new Set([binding.range.start.col, binding.range.end.col + 1])};
    const addCut = (axis: "row" | "col", value: number) => {
      if (!Number.isSafeInteger(value) || value <= binding.range.start[axis] || value > binding.range.end[axis] || cuts[axis].has(value)) return;
      budget.charge("maxMaterializedCells", 1); cuts[axis].add(value);
    };
    budget.charge("maxExpressionSteps", binding.basis.formula.length);
    rewriteFormulaReferenceCoordinates(binding.basis.formula, {hostSheetName: (binding.basis.referenceHost ?? binding.basis.host).name, targetSheetName: null,
      mapRange(start, end, anchors) {
        budget.charge("maxDependencyEdges", 1);
        for (const [point, flags] of [[start, anchors.start], [end, anchors.end]] as const)
          for (const axis of ["row", "col"] as const) {
            if (axis === "row" ? flags.absRow : flags.absCol) continue;
            const lower = binding.basis.anchor[axis] - point[axis];
            addCut(axis, lower); addCut(axis, (axis === "row" ? MAX_ROWS : MAX_COLS) + lower);
            // A repeated block first instantiates its source, then translates.
            // Source-side errors must stay broken even if the destination fits.
            if (step?.kind === "translate" && step.axis === axis) {
              const displacement = step.destinationStart - step.sourceStart;
              addCut(axis, lower + displacement); addCut(axis, (axis === "row" ? MAX_ROWS : MAX_COLS) + lower + displacement);
            }
          }
        return {start, end};
      }});
    const rows = [...cuts.row].sort((a, b) => a - b), cols = [...cuts.col].sort((a, b) => a - b);
    for (let row = 0; row + 1 < rows.length; row++) for (let col = 0; col + 1 < cols.length; col++) {
      budget.charge("maxMaterializedCells", 1);
      add(binding, {start: {row: rows[row], col: cols[col]}, end: {row: rows[row + 1] - 1, col: cols[col + 1] - 1}});
    }
  }
  return ownData(groups.map(group => ({...group, ranges: unionRuleRanges(group.ranges, budget)})));
}
