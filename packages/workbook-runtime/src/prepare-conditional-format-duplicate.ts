import type {WorkbookCommand} from "./commands";
import type {Preparation} from "./internal/command-coordinator";
import {ownData, type Immutable} from "./internal/owned-data";
import {CalculationLimitError, type CalculationBudget} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";

/** Duplicate a validated owner without reparsing its historical formula programs.
 * Only identity and order change; captured ranges, bindings and Pivot basis remain exact. */
export function prepareConditionalFormatDuplicate(state: Immutable<WorkbookState>,
  command: Immutable<Extract<WorkbookCommand, {kind: "conditionalFormat.duplicate"}>>,
  budget: CalculationBudget): Preparation<WorkbookState> {
  const document = state.document;
  if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
    return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
  const sheet = document.sheets[command.sheetId], current = sheet.conditionalFormats ?? [];
  try {
    budget.charge("maxMaterializedCells", current.length + 1);
    const index = current.findIndex(rule => rule.id === command.ruleId);
    if (index < 0) throw new TypeError("Conditional-format rule does not exist on this worksheet.");
    const nextRule = state.identities.nextRule;
    if (!Number.isSafeInteger(nextRule) || nextRule < 1 || nextRule >= Number.MAX_SAFE_INTEGER)
      return {status: "rejected", code: "identityExhausted", message: "Conditional-format identity allocation is exhausted."};
    const id = `rule-${nextRule}`;
    for (const owner of Object.values(document.sheets)) {
      budget.charge("maxDependencyEdges", owner.conditionalFormats?.length ?? 0);
      if (owner.conditionalFormats?.some(rule => rule.id === id)) throw new TypeError("Conditional-format identity already exists.");
    }
    const conditionalFormats = [...current];
    conditionalFormats.splice(index + 1, 0, {...current[index], id});
    return {status: "prepared", state: ownData({...state,
      identities: {...state.identities, nextRule: nextRule + 1},
      document: {...document, sheets: {...document.sheets, [sheet.id]: {...sheet,
        conditionalFormats: conditionalFormats.map((rule, priority) => rule.priority === priority ? rule : {...rule, priority}),
      }}},
    })};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidConditionalFormat", message: error.message};
    throw error;
  }
}
