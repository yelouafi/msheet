import {unionRuleRanges} from "./internal/row-range-permutation";
import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import { updatePivotRuleFormulas } from "./features/update-pivot-rule-formulas";
import { updateRuleFormulaSlots } from "./features/update-rule-formula-slots";
import { collectRuleFormulas } from "./features/document-rule-formula-slots";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { WorkbookCommand } from "./commands";
import { prepareConditionalFormatDefinition } from "./features/conditional-format-definition";
import type { Preparation } from "./internal/command-coordinator";
import { equalData } from "./internal/equal-data";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";

/** Root owns provisional IDs and owner lookup; definition validation is scoped. */
export function prepareConditionalFormatEdit(state: Immutable<WorkbookState>,
  command: Immutable<Extract<WorkbookCommand, {kind: "conditionalFormat.create" | "conditionalFormat.update"}>>,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget): Preparation<WorkbookState> {
  const document = state.document;
  if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
    return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
  const sheet = document.sheets[command.sheetId], current = sheet.conditionalFormats ?? [];
  try {
    budget.charge("maxMaterializedCells", current.length + 1);
    const existing = command.kind === "conditionalFormat.update" ? current.find(rule => rule.id === command.ruleId) : undefined;
    if (command.kind === "conditionalFormat.update" && !existing) throw new TypeError("Conditional-format rule does not exist on this worksheet.");
    const nextRule = state.identities.nextRule;
    if (!existing && (!Number.isSafeInteger(nextRule) || nextRule < 1 || nextRule >= Number.MAX_SAFE_INTEGER))
      return {status: "rejected", code: "identityExhausted", message: "Conditional-format identity allocation is exhausted."};
    const id = existing?.id ?? `rule-${nextRule}`;
    if (!existing) {
      for (const owner of Object.values(document.sheets)) {
        budget.charge("maxDependencyEdges", owner.conditionalFormats?.length ?? 0);
        if (owner.conditionalFormats?.some(rule => rule.id === id)) throw new TypeError("Conditional-format identity already exists.");
      }
    }
    if (command.kind === "conditionalFormat.create" && command.position !== undefined && command.position !== "first" && command.position !== "last")
      throw new TypeError("Invalid conditional-format insertion position.");
    const prepend = command.kind === "conditionalFormat.create" && command.position === "first";
    const priority = prepend ? 0 : existing?.priority ?? current.reduce((max, rule) => Math.max(max, rule.priority + 1), 0);
    // Coverage and relative-formula basis have independent lifetimes. Replacing
    // styling/conditions must not implicitly rebase a rule after range clearing.
    const input = existing?.formulaAnchor && command.definition && command.definition.formulaAnchor === undefined
      ? {...command.definition, formulaAnchor: existing.formulaAnchor} : command.definition;
    const definition = prepareConditionalFormatDefinition(input, {id, priority},
      input.scope ? {rows: sheet.gridRows, cols: sheet.gridCols} : {rows: MAX_ROWS, cols: MAX_COLS}, registry, budget,
      existing && equalData(existing.scope, input.scope) ? existing.formulaAnchor : undefined);
    if (definition.scope) {
      const pivot = document.pivotTables[definition.scope.pivotTableId];
      if (!pivot || pivot.sheetId !== sheet.id) throw new TypeError("Conditional-format Pivot does not belong to this worksheet.");
      budget.charge("maxDependencyEdges", pivot.definition.measures.length);
      if (!pivot.definition.measures.some(measure => measure.id === definition.scope!.measureId))
        throw new TypeError("Conditional-format Pivot measure does not exist.");
      if (command.definition.ranges.length) throw new TypeError("Pivot-scoped coverage is derived; supply an empty range list.");
    }
    const formulaBindings = existing?.formulaBindings
      && equalData(existing.formulaAnchor, definition.formulaAnchor) && equalData(existing.scope, definition.scope)
      ? updateRuleFormulaSlots(existing.formulaBindings, collectRuleFormulas({family: "conditionalFormat", value: definition.condition}, budget),
        {id: sheet.id, name: sheet.name}, definition.formulaAnchor!, definition.ranges, budget) : undefined;
    const pivotFormulas = existing?.pivotFormulas && existing.scope && definition.scope && definition.formulaAnchor
      ? updatePivotRuleFormulas({formulas: existing.pivotFormulas,
        definition: {scope: existing.scope, condition: existing.condition, formulaAnchor: existing.formulaAnchor!},
        placement: {sheetId: sheet.id, sheetName: sheet.name, anchor: document.pivotTables[existing.scope.pivotTableId].anchor}},
        {definition: {scope: definition.scope, condition: definition.condition, formulaAnchor: definition.formulaAnchor},
          placement: {sheetId: sheet.id, sheetName: sheet.name, anchor: document.pivotTables[definition.scope.pivotTableId].anchor}}, budget) : undefined;
    const updated = {...definition, ...(existing ? {ranges: unionRuleRanges(definition.ranges, budget)} : {}), ...(formulaBindings === undefined ? {} : {formulaBindings}), ...(pivotFormulas === undefined ? {} : {pivotFormulas})};
    // Derived scope coverage may already be present in the current version.
    const comparable = updated.scope && existing ? {...updated, ranges: existing.ranges} : updated;
    if (existing && equalData(existing, comparable)) return {status: "unchanged"};
    const conditionalFormats = existing ? current.map(rule => rule.id === id ? updated : rule) : prepend ? [updated, ...[...current].sort((left, right) => left.priority - right.priority).map((rule, index) => ({...rule, priority: index + 1}))] : [...current, updated];
    return {status: "prepared", state: ownData({...state,
      identities: existing ? state.identities : {...state.identities, nextRule: nextRule + 1},
      document: {...document, sheets: {...document.sheets, [sheet.id]: {...sheet, conditionalFormats}}},
    })};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidConditionalFormat", message: error.message};
    throw error;
  }
}
