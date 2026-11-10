import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type { SelectionRange } from "@msheet/core/types";
import { CellShift } from "../internal/cell-shift";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import type { RuleFormulaBindingSlot } from "../model/rule-formula-binding";
import type { CalculationBudget } from "../model/calculation-limits";
import { extendCellShiftFormulaBindings, prepareCellShiftFormulaBindings } from "./cell-shift-formula-bindings";
import { prepareCellShiftRuleRanges } from "./cell-shift-rule-ranges";
import { constantFormulaText } from "./constant-formula-text";
import { readStructuralFormulaBinding } from "./structural-formula-bindings";
import { validateCellShiftFormulaReferences } from "./cell-shift-formula-references";

/** All operands retain one logical coverage and historical caller basis. */
export function prepareCellShiftRuleBindings(input: {
  readonly ranges: readonly Immutable<SelectionRange>[];
  readonly formulaBindings?: readonly Immutable<RuleFormulaBindingSlot>[];
}, formulas: readonly string[], anchor: {readonly row: number; readonly col: number},
  host: {readonly id: string; readonly name: string}, target: {readonly id: string; readonly name: string},
  shift: CellShift, budget: CalculationBudget) {
  const coverageShift = new CellShift(shift.kind, shift.axis, shift.axis === "row" ? MAX_ROWS : MAX_COLS,
    shift.index, shift.count, shift.orthogonalStart, shift.orthogonalEnd);
  const slots: Immutable<RuleFormulaBindingSlot>[] = [];
  for (const formula of formulas) {
    budget.charge("maxDependencyEdges", input.formulaBindings?.length ?? 0);
    const previous = input.formulaBindings?.find(slot => slot.formula === formula);
    if (input.formulaBindings && !previous) throw new TypeError("Missing cell shift rule formula slot.");
    if (!previous) budget.charge("maxMaterializedCells", input.ranges.length);
    const current = previous?.bindings ?? input.ranges.map(range => ({range, basis: {formula, anchor, host, target}, transforms: []}));
    for (const binding of current) {
      budget.charge("maxCellReads", 1);
      if (host.id === target.id && coverageShift.mapRange(binding.range) === null) continue;
      // Constant text has one reference instance per historical binding. A
      // removed owner needs no reference preflight; surviving owners do, even
      // when their coverage contains no currently materialized cells.
      if (constantFormulaText(binding.basis.formula, budget)) {
        const resolved = readStructuralFormulaBinding(binding, binding.range.start, budget);
        validateCellShiftFormulaReferences(resolved, host.name, target.name, shift, budget);
      }
    }
    const bindings = previous ? extendCellShiftFormulaBindings(previous.bindings, target, coverageShift, budget)
      : prepareCellShiftFormulaBindings({formula, anchor, host, target}, input.ranges, coverageShift, budget);
    budget.charge("maxMaterializedCells", 1); slots.push({formula, bindings});
  }
  const ranges = slots.length ? unionRuleRanges(slots[0].bindings.map(binding => {
    budget.charge("maxMaterializedCells", 1); return binding.range;
  }), budget) : host.id === target.id ? prepareCellShiftRuleRanges(input.ranges, shift, budget) : input.ranges;
  return ownData({ranges, slots});
}
