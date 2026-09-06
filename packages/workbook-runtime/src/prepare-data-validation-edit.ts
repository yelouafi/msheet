import { normalizeBounds } from "@msheet/core/bounds";
import { updateRuleFormulaSlots } from "./features/update-rule-formula-slots";
import { collectRuleFormulas } from "./features/document-rule-formula-slots";
import type { WorkbookCommand } from "./commands";
import type { Preparation } from "./internal/command-coordinator";
import { ownData, type Immutable } from "./internal/owned-data";
import { equalData } from "./internal/equal-data";
import type { WorkbookState } from "./model/workbook";
import { CalculationLimitError, type CalculationBudget } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { decodeDocumentDataValidation } from "./features/document-data-validation";
import { validateDocumentValidationSources } from "./features/document-validation-sources";

/** Root owns rule identity and ordered publication. Feature validation receives
 * only complete rule data, target geometry and explicit source owners. */
export function prepareDataValidationEdit(state: Immutable<WorkbookState>,
  command: Immutable<Extract<WorkbookCommand, {kind: "dataValidation.create" | "dataValidation.update" | "dataValidation.remove"}>>,
  budget: CalculationBudget): Preparation<WorkbookState> {
  const document = state.document;
  if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
    return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
  const sheet = document.sheets[command.sheetId], current = sheet.dataValidationRules ?? [];
  try {
    budget.charge("maxMaterializedCells", current.length + 1);
    let rules: typeof current;
    let nextRule = state.identities.nextRule;
    if (command.kind === "dataValidation.remove") {
      if (!Array.isArray(command.ruleIds) || command.ruleIds.some(id => typeof id !== "string" || !id.trim()))
        throw new TypeError("Expected validation rule IDs.");
      budget.charge("maxMaterializedCells", command.ruleIds.length);
      const remove = new Set(command.ruleIds), existing = new Set(current.map(rule => rule.id));
      for (const id of remove) if (!existing.has(id)) throw new TypeError("Validation rule does not exist on this worksheet.");
      if (!remove.size) return {status: "unchanged"};
      rules = current.filter(rule => !remove.has(rule.id));
    } else {
      const existing = command.kind === "dataValidation.update" ? current.find(rule => rule.id === command.ruleId) : undefined;
      if (command.kind === "dataValidation.update" && !existing) throw new TypeError("Validation rule does not exist on this worksheet.");
      if (!existing && (!Number.isSafeInteger(nextRule) || nextRule < 1 || nextRule >= Number.MAX_SAFE_INTEGER))
        return {status: "rejected", code: "identityExhausted", message: "Validation identity allocation is exhausted."};
      const id = existing?.id ?? `rule-${nextRule}`;
      if (!existing) for (const owner of Object.values(document.sheets)) {
        const ids = [...(owner.dataValidationRules ?? []), ...(owner.conditionalFormats ?? [])];
        budget.charge("maxDependencyEdges", ids.length);
        if (ids.some(rule => rule.id === id)) throw new TypeError("Validation identity already exists.");
      }
      const definition = readDocumentRecord(command.definition,
        ["ranges", "condition", "presentation", "invalidBehavior", "allowBlank", "inputMessage", "errorMessage"]);
      const [rule] = decodeDocumentDataValidation([{...definition, id}], {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
      validateDocumentValidationSources([rule], document.sheets, budget);
      const anchor = (condition: typeof rule.condition, ranges: typeof rule.ranges) =>
        (condition.kind === "number" || condition.kind === "customFormula" ? condition.formulaAnchor : undefined)
          ?? normalizeBounds(ranges[0]).topLeft;
      const nextAnchor = anchor(rule.condition, rule.ranges);
      const formulaBindings = existing?.formulaBindings
        && equalData(anchor(existing.condition, existing.ranges), nextAnchor)
        ? updateRuleFormulaSlots(existing.formulaBindings, collectRuleFormulas({family: "validation", value: rule.condition}, budget),
          {id: sheet.id, name: sheet.name}, nextAnchor, rule.ranges, budget) : undefined;
      const updated = formulaBindings === undefined ? rule : {...rule, formulaBindings};
      if (existing && equalData(updated, existing)) return {status: "unchanged"};
      rules = existing ? current.map(item => item.id === id ? updated : item) : [...current, updated];
      if (!existing) nextRule++;
    }
    return {status: "prepared", state: ownData({...state, identities: {...state.identities, nextRule},
      document: {...document, sheets: {...document.sheets, [sheet.id]: {...sheet, dataValidationRules: rules}}}})};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidDataValidation", message: error.message};
    throw error;
  }
}
