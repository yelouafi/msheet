import {isCellCoordinate} from "@msheet/core/cell-address";
import { prepareDataValidationClear } from "./features/data-validation-clear";
import {parse, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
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
  command: Immutable<Extract<WorkbookCommand, {kind: "dataValidation.apply" | "dataValidation.create" | "dataValidation.update" | "dataValidation.remove" | "dataValidation.clearRanges"}>>,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget): Preparation<WorkbookState> {
  const document = state.document;
  if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
    return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
  const sheet = document.sheets[command.sheetId], current = sheet.dataValidationRules ?? [];
  try {
    budget.charge("maxMaterializedCells", current.length + 1);
    let rules: typeof current;
    let nextRule = state.identities.nextRule;
    if (command.kind === "dataValidation.clearRanges") {
      if (!Array.isArray(command.ranges)) throw new TypeError("Expected validation clear ranges.");
      budget.charge("maxMaterializedCells", command.ranges.length);
      for (const range of command.ranges) {
        if (!range || range.sheet !== undefined || ![range.start, range.end].every(coord => coord
          && Number.isSafeInteger(coord.row) && Number.isSafeInteger(coord.col) && coord.row >= 0 && coord.col >= 0
          && isCellCoordinate(coord.row, coord.col)))
          throw new TypeError("Clear ranges must be inside the worksheet.");
      }
      rules = prepareDataValidationClear(current, command.ranges, budget);
      if (rules === current) return {status: "unchanged"};
    } else if (command.kind === "dataValidation.remove") {
      if (!Array.isArray(command.ruleIds) || command.ruleIds.some(id => typeof id !== "string" || !id.trim()))
        throw new TypeError("Expected validation rule IDs.");
      budget.charge("maxMaterializedCells", command.ruleIds.length);
      const remove = new Set(command.ruleIds), existing = new Set(current.map(rule => rule.id));
      for (const id of remove) if (!existing.has(id)) throw new TypeError("Validation rule does not exist on this worksheet.");
      if (!remove.size) return {status: "unchanged"};
      rules = current.filter(rule => !remove.has(rule.id));
    } else {
      const source = command.kind === "dataValidation.apply" && command.sourceRuleId !== undefined
        ? current.find(rule => rule.id === command.sourceRuleId) : undefined;
      if (command.kind === "dataValidation.apply" && command.sourceRuleId !== undefined && !source)
        throw new TypeError("Validation source rule does not exist on this worksheet.");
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
      if (rule.condition.kind === "list" && rule.condition.source.kind === "literal" && !rule.condition.source.values.length)
        throw new TypeError("A literal validation list requires at least one value.");
      if (rule.condition.kind === "number" || rule.condition.kind === "customFormula") {
        for (const formula of collectRuleFormulas({family: "validation", value: rule.condition}, budget)) {
          // Authoring requires valid syntax, without evaluating the formula or
          // resolving its references. Imported document decoding stays lossless.
          budget.charge("maxMaterializedCells", formula.length + 1);
          try {parse(tokenize(formula.slice(1), {decimalSeparator: "."}), {functionRegistry: registry});}
          catch {throw new TypeError("Invalid validation formula syntax.");}
        }
      }
      validateDocumentValidationSources([rule], document.sheets, budget);
      const anchor = (condition: typeof rule.condition, ranges: typeof rule.ranges) =>
        (condition.kind === "number" || condition.kind === "customFormula" ? condition.formulaAnchor : undefined)
          ?? normalizeBounds(ranges[0]).topLeft;
      const nextAnchor = anchor(rule.condition, rule.ranges);
      const bindingSource = existing ?? source;
      const formulaBindings = bindingSource?.formulaBindings
        && ((bindingSource.condition.kind === "list" && rule.condition.kind === "list")
          || equalData(anchor(bindingSource.condition, bindingSource.ranges), nextAnchor))
        ? updateRuleFormulaSlots(bindingSource.formulaBindings, collectRuleFormulas({family: "validation", value: rule.condition}, budget),
          {id: sheet.id, name: sheet.name}, nextAnchor, rule.ranges, budget) : undefined;
      const updated = formulaBindings === undefined ? rule : {...rule, formulaBindings};
      if (existing && equalData(updated, existing)) return {status: "unchanged"};
      rules = existing ? current.map(item => item.id === id ? updated : item)
        : [...(command.kind === "dataValidation.apply" ? prepareDataValidationClear(current, rule.ranges, budget) : current), updated];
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
