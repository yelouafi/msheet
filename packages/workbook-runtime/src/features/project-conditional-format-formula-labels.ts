import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {CellCoord, ConditionalFormatCondition} from "@msheet/core/types";
import type {RuleFormulaBindingSlot} from "../model/rule-formula-binding";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {readStructuralFormulaBinding} from "./structural-formula-bindings";
import {projectConditionalFormatSlots} from "./project-conditional-format-slots";

/** Refresh the editable formula at the current anchor without rebasing any
 * surviving cell's program. Slot projection keeps coincident programs distinct. */
export function projectConditionalFormatFormulaLabels(condition: Immutable<ConditionalFormatCondition>,
  slots: readonly Immutable<RuleFormulaBindingSlot>[], anchor: Immutable<CellCoord>, budget: CalculationBudget,
  registry?: FormulaFunctionRegistryReadView) {
  const projected = projectConditionalFormatSlots(condition, slots, slot => {
    budget.charge("maxCellReads", slot.bindings.length);
    const bindings = slot.bindings.filter(({range}) => anchor.row >= range.start.row && anchor.row <= range.end.row
      && anchor.col >= range.start.col && anchor.col <= range.end.col);
    if (bindings.length !== 1) throw new TypeError("Expected one conditional-format formula binding at its anchor.");
    return readStructuralFormulaBinding(bindings[0], anchor, budget, registry);
  }, budget);
  return ownData({condition: projected.condition, formulaBindings: projected.slots});
}
