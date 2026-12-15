import {validationFormulaBasis} from "./validation-formula-basis";
import type {CellCoord, DataValidationCondition} from "@msheet/core/types";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {RuleFormulaBindingSlot} from "../model/rule-formula-binding";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {readStructuralFormulaBinding} from "./structural-formula-bindings";

/** Formula text also identifies its retained program. Relabel both together,
 * keeping coincident operands distinct when their other cells differ. */
export function projectValidationSlots(condition: Immutable<DataValidationCondition>, slots: readonly Immutable<RuleFormulaBindingSlot>[],
  project: (slot: Immutable<RuleFormulaBindingSlot>) => string, budget: CalculationBudget) {
  const labels = new Map<string, string>(), used = new Set<string>();
  const formulaBindings = slots.map(slot => {
    let formula = project(slot);
    while (used.has(formula)) {
      budget.charge("maxExpressionSteps", formula.length + 2);
      formula = `=(${formula.slice(1)})`;
    }
    budget.charge("maxMaterializedCells", 1);
    used.add(formula); labels.set(slot.formula, formula);
    return {...slot, formula};
  });
  return ownData({formulaBindings, condition: validationFormulaBasis(condition).rebuild(({formula}) => {
    const label = labels.get(formula);
    if (label === undefined) throw new TypeError("Missing validation formula slot.");
    return label;
  })});
}

export function projectValidationFormulaLabels(condition: Immutable<DataValidationCondition>, slots: readonly Immutable<RuleFormulaBindingSlot>[],
  anchor: Immutable<CellCoord>, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const projected = projectValidationSlots(condition, slots, slot => {
    budget.charge("maxCellReads", slot.bindings.length);
    const bindings = slot.bindings.filter(({range}) => anchor.row >= range.start.row && anchor.row <= range.end.row
      && anchor.col >= range.start.col && anchor.col <= range.end.col);
    if (bindings.length !== 1) throw new TypeError("Expected one validation formula binding at its anchor.");
    return readStructuralFormulaBinding(bindings[0], anchor, budget, registry);
  }, budget);
  return ownData({...projected, condition: validationFormulaBasis(projected.condition).rebuild(undefined, anchor)});
}
