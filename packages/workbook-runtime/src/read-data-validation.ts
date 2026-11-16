import type {CellCoord} from "@msheet/core/types";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {selectDataValidationRule, type ValidationSourceError} from "./features/data-validation-check";
import {validationListFormula} from "./features/validation-formula-basis";
import {createRuleFormulaBindingReader} from "./features/rule-formula-binding-reader";
import {createCandidateValidationListReader} from "./create-candidate-validation-list-reader";
import {createCandidateValidationFormulaReader} from "./create-candidate-validation-formula-reader";
import {ownData, type Immutable} from "./internal/owned-data";
import type {AuthoredDataValidationRule, WorkbookState} from "./model/workbook";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";

/** Resolve editor/dropdown data from the same retained version and historical
 * name bindings used by write validation. Resource failures propagate atomically. */
export function readDataValidation(state: Immutable<WorkbookState>, sheetId: string, cell: Readonly<CellCoord>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget): {
    readonly rule: Immutable<AuthoredDataValidationRule>;
    readonly list?: {readonly values: readonly string[]; readonly error?: ValidationSourceError};
  } | null {
  const rule = selectDataValidationRule(state.document.sheets[sheetId].dataValidationRules ?? [], cell, budget);
  if (!rule) return null;
  if (rule.condition.kind !== "list") return ownData({rule});
  let formulaReader: ReturnType<typeof createCandidateValidationFormulaReader> | undefined;
  const formula = validationListFormula(rule.condition);
  let boundFormula: string | undefined;
  if (formula !== undefined && rule.formulaBindings !== undefined) {
    budget.charge("maxMaterializedCells", rule.formulaBindings.length + 1);
    const bindings = createRuleFormulaBindingReader(rule.formulaBindings.map(slot => ({...slot, sheetId, ruleId: rule.id})), budget, registry);
    boundFormula = bindings.resolve({sheetId, ruleId: rule.id, formula, cell});
  }
  const boundName = boundFormula !== undefined && rule.condition.source.kind === "namedRange"
    ? {name: rule.condition.source.name, formula: boundFormula} : undefined;
  const list = createCandidateValidationListReader(state, sheetId, budget, (name, capturedFormula) => {
    formulaReader ??= createCandidateValidationFormulaReader(state, registry, limits, budget);
    return capturedFormula === undefined ? formulaReader.resolveListName(name, sheetId, cell, rule.id)
      : formulaReader.resolveListFormula(capturedFormula, sheetId, cell, rule.id);
  }, boundName)(rule.condition.source);
  return ownData({rule, list});
}
