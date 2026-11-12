import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type { ConditionalFormatCondition, DataValidationCondition, SelectionRange } from "@msheet/core/types";
import { rewriteConditionalFormatConditionFormulas } from "@msheet/core/conditional-format-formulas";
import { detachData } from "../internal/detach-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { RuleFormulaBindingSlot } from "../model/rule-formula-binding";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentFormulaBindings } from "./document-formula-binding";
import { validationListFormula } from "./validation-list-formula";

/** Conditions are already decoded domain data. Equal formula text shares a slot
 * because every operand in a rule uses the same formula coordinate anchor. */
export function collectRuleFormulas(condition: {readonly family: "conditionalFormat"; readonly value: Immutable<ConditionalFormatCondition>}
  | {readonly family: "validation"; readonly value: Immutable<DataValidationCondition>}, budget: CalculationBudget) {
  const formulas = new Set<string>();
  const add = (formula: string) => {
    budget.charge("maxExpressionSteps", formula.length + 1);
    if (!formulas.has(formula)) { budget.charge("maxMaterializedCells", 1); formulas.add(formula); }
    return formula;
  };
  if (condition.family === "conditionalFormat") {
    if (condition.value.type === "iconSet") budget.charge("maxMaterializedCells", condition.value.thresholds.length);
    rewriteConditionalFormatConditionFormulas(detachData<ConditionalFormatCondition>(condition.value), add);
  } else {
    const value = condition.value;
    if (value.kind === "customFormula") add(value.formula);
    else if (value.kind === "list") {
      const formula = validationListFormula(value);
      if (formula !== undefined) add(formula);
    }
    else if (value.kind === "number") {
      if (value.operand.kind === "formula") add(value.operand.formula);
      if (value.operand2?.kind === "formula") add(value.operand2.formula);
    }
  }
  return ownData([...formulas]);
}

/** Attached slots are all-or-nothing for a rule. Missing, duplicated or stale
 * formulas must not silently fall back to the pre-edit template at evaluation. */
export function decodeDocumentRuleFormulaSlots(input: unknown, formulas: readonly string[], hostId: string,
  coverage: readonly Immutable<SelectionRange>[], _grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget, allowDeferred = false) {
  if (!Array.isArray(input) || Object.getPrototypeOf(input) !== Array.prototype) throw new TypeError("Invalid rule formula slots.");
  budget.charge("maxMaterializedCells", input.length + formulas.length);
  const expected = new Set(formulas), seen = new Set<string>(), slots: RuleFormulaBindingSlot[] = [];
  for (let i = 0; i < input.length; i++) {
    const field = Object.getOwnPropertyDescriptor(input, String(i));
    if (!field || !("value" in field)) throw new TypeError("Invalid rule formula slot entry.");
    const slot = record(field.value, ["formula", "bindings"]);
    if (typeof slot.formula !== "string" || !expected.has(slot.formula) || seen.has(slot.formula)) throw new TypeError("Unexpected or duplicate rule formula slot.");
    budget.charge("maxExpressionSteps", slot.formula.length);
    seen.add(slot.formula);
    slots.push({formula: slot.formula, bindings: decodeDocumentFormulaBindings(slot.bindings, hostId, coverage, {rows: MAX_ROWS, cols: MAX_COLS}, budget, allowDeferred)});
  }
  if (seen.size !== expected.size) throw new TypeError("Missing rule formula slot.");
  return ownData(slots);
}
