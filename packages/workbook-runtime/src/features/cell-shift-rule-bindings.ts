import {constantFormulaText} from "./constant-formula-text";
import {readStructuralFormulaBinding} from "./structural-formula-bindings";
import {validateCellShiftFormulaReferences} from "./cell-shift-formula-references";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {canonicalizeCellShiftRuleFormulaBindings} from "./canonical-rule-formula-bindings";
import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type { SelectionRange } from "@msheet/core/types";
import { CellShift } from "../internal/cell-shift";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import type { RuleFormulaBindingSlot } from "../model/rule-formula-binding";
import type { CalculationBudget } from "../model/calculation-limits";
import { extendCellShiftFormulaBindings, prepareCellShiftFormulaBindings } from "./cell-shift-formula-bindings";
import { prepareCellShiftRuleRanges } from "./cell-shift-rule-ranges";

/** All operands retain one logical coverage and historical caller basis. */
export function prepareCellShiftRuleBindings(input: {
  readonly ranges: readonly Immutable<SelectionRange>[];
  readonly formulaBindings?: readonly Immutable<RuleFormulaBindingSlot>[];
}, formulas: readonly string[], anchor: {readonly row: number; readonly col: number},
  host: {readonly id: string; readonly name: string}, target: {readonly id: string; readonly name: string},
  shift: CellShift, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const coverageShift = new CellShift(shift.kind, shift.axis, shift.axis === "row" ? MAX_ROWS : MAX_COLS,
    shift.index, shift.count, shift.orthogonalStart, shift.orthogonalEnd);
  const slots: Immutable<RuleFormulaBindingSlot>[] = [];
  for (const formula of formulas) {
    budget.charge("maxDependencyEdges", input.formulaBindings?.length ?? 0);
    const previous = input.formulaBindings?.find(slot => slot.formula === formula);
    if (input.formulaBindings && !previous) throw new TypeError("Missing cell shift rule formula slot.");
    if (!previous) budget.charge("maxMaterializedCells", input.ranges.length);
    if (coverageShift.kind === "delete") for (const binding of previous?.bindings ?? input.ranges.map(range => ({range, basis: {formula, anchor, host, target}, transforms: []}))) {
      budget.charge("maxCellReads", 1);
      if (host.id === target.id && coverageShift.mapRange(binding.range) === null) continue;
      if (constantFormulaText(binding.basis.formula, budget))
        validateCellShiftFormulaReferences(readStructuralFormulaBinding(binding, binding.range.start, budget, registry), host.name, target.name, coverageShift, budget);
    }
    const bindings = previous ? extendCellShiftFormulaBindings(previous.bindings, target, coverageShift, budget)
      : prepareCellShiftFormulaBindings({formula, anchor, host, target}, input.ranges, coverageShift, budget);
    budget.charge("maxMaterializedCells", 1); slots.push({formula, bindings: canonicalizeCellShiftRuleFormulaBindings(bindings, host, budget, registry)});
  }
  const ranges = slots.length ? unionRuleRanges(slots[0].bindings.map(binding => {
    budget.charge("maxMaterializedCells", 1); return binding.range;
  }), budget) : host.id === target.id ? prepareCellShiftRuleRanges(input.ranges, shift, budget) : input.ranges;
  return ownData({ranges, slots});
}
