import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {ConditionalFormatCondition} from "@msheet/core/types";
import type {PivotRuleFormulas} from "../model/pivot-rule-formulas";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {readPivotThresholdFormulaProgram} from "./pivot-formula-program";
import {projectConditionalFormatSlots} from "./project-conditional-format-slots";

/** Project the authored template at its own anchor, independently of current
 * measure membership. Keep each generated caller's program intact. */
export function projectPivotRuleFormulaLabels(condition: Immutable<ConditionalFormatCondition>,
  formulas: Immutable<PivotRuleFormulas>, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const projected = projectConditionalFormatSlots(condition, formulas.slots,
    slot => readPivotThresholdFormulaProgram(slot.program, budget, registry).formula, budget);
  return ownData({condition: projected.condition, pivotFormulas: {...formulas, slots: projected.slots}});
}
