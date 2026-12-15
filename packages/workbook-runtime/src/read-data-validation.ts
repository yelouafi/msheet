import {createRuleCellListReader} from "./create-rule-cell-list-reader";
import type {CellCoord} from "@msheet/core/types";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {selectDataValidationRule, type ValidationSourceError} from "./features/data-validation-check";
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
  const list = createRuleCellListReader(state, registry, limits, budget)(rule, sheetId, cell);
  return ownData({rule, list});
}
