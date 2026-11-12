import type { CellCoord, DataValidationRule, DataValidationListSource } from "@msheet/core/types";
import { numericToCanonicalString } from "@msheet/core/numeric";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CellContent } from "../model/workbook";
import type { StoredValue } from "../model/value";
import type { CalculationBudget } from "../model/calculation-limits";

export type ValidationSourceError = "missingSheet" | "missingNamedRange" | "invalidRange" | "deletedRange" | "empty" | "unresolved";
export interface ValidationQueries {
  resolveList(source: Immutable<Exclude<DataValidationListSource, {kind: "literal"}>>): {
    readonly values: readonly string[]; readonly error?: ValidationSourceError;
  };
  evaluateOperand(formula: string): number | null;
  evaluateCustom(formula: string): boolean | "error";
}

/** Later authored rules take precedence. Query ports are read-only and scoped
 * to the prospective candidate by root orchestration, never a mutable context. */
export function selectDataValidationRule<Rule extends Immutable<DataValidationRule>>(rules: readonly Rule[], coord: Immutable<CellCoord>, budget: CalculationBudget) {
  for (let index = rules.length - 1; index >= 0; index--) {
    const rule = rules[index];
    budget.charge("maxCellReads", 1);
    for (const range of rule.ranges) {
      budget.charge("maxCellReads", 1);
      if (coord.row >= Math.min(range.start.row, range.end.row) && coord.row <= Math.max(range.start.row, range.end.row)
        && coord.col >= Math.min(range.start.col, range.end.col) && coord.col <= Math.max(range.start.col, range.end.col)) return rule;
    }
  }
  return undefined;
}

/** Decide validity from already parsed content and calculated value. Resource
 * failures propagate; only an explicit custom-formula error disables that rule. */
export function checkDataValidation(rule: Immutable<DataValidationRule>,
  candidate: {readonly input: string; readonly content: Immutable<CellContent>; readonly value: Immutable<StoredValue>},
  locale: string, queries: ValidationQueries, budget: CalculationBudget) {
  let valid = false, sourceError: ValidationSourceError | undefined;
  let allowedValues: readonly string[] | undefined;
  const normalize = (text: string) => {budget.charge("maxCellReads", text.length + 1); return text.trim().toLocaleLowerCase(locale);};
  const condition = rule.condition, value = candidate.value, input = candidate.input;
  if (condition.kind === "boolean") {
    const text = normalize(input);
    valid = input === "" ? rule.allowBlank : candidate.content.kind === "literal"
      && (typeof value === "boolean" || text === "true" || text === "false");
  } else if (condition.kind === "list") {
    const resolved = condition.source.kind === "literal" ? {values: condition.source.values} : queries.resolveList(condition.source);
    sourceError = "error" in resolved ? resolved.error : undefined;
    const expected = normalize(input);
    let hasValues = false, matches = false;
    for (const item of resolved.values) {
      const text = normalize(item);
      if (!text) continue;
      hasValues = true; matches ||= text === expected;
    }
    sourceError ??= hasValues ? undefined : "empty";
    valid = input === "" ? rule.allowBlank : !sourceError && matches;
    if (!valid && !sourceError && rule.invalidBehavior !== "allow") {
      budget.charge("maxMaterializedCells", resolved.values.length);
      allowedValues = resolved.values;
    }
  } else if (condition.kind === "customFormula") {
    if (input === "" && rule.allowBlank) valid = true;
    else {budget.charge("maxDependencyEdges", 1); const result = queries.evaluateCustom(condition.formula); valid = result === "error" || result;}
  } else {
    const blank = input === "" || candidate.content.kind === "formula" && condition.mode !== "textLength" && (value === null || value === "");
    let numeric: number | undefined;
    if (condition.mode === "textLength") {
      const text = typeof value === "string" ? value : typeof value === "boolean" ? value ? "TRUE" : "FALSE"
        : value && typeof value === "object" && value.kind === "number" ? numericToCanonicalString(value) : undefined;
      if (text !== undefined) {
        budget.charge("maxCellReads", text.length + 1); numeric = 0;
        for (const _point of text) numeric++;
      }
    } else {
      const source = candidate.content.kind === "formula" ? "formula" : candidate.content.source?.kind;
      const accepts = source === undefined || source === "number" || source === "formula" || source === "temporal" && (condition.mode === "date" || condition.mode === "time");
      if (accepts && value && typeof value === "object" && value.kind === "number") numeric = value.value;
    }
    if (blank) valid = rule.allowBlank;
    else if (numeric !== undefined && Number.isFinite(numeric) && (condition.mode !== "wholeNumber" || Number.isInteger(numeric))) {
      const resolve = (operand: typeof condition.operand) => {
        budget.charge("maxDependencyEdges", 1);
        const result = operand.kind === "literal" ? operand.value : queries.evaluateOperand(operand.formula);
        return result !== null && Number.isFinite(result) && (condition.mode !== "textLength" || Number.isInteger(result) && result >= 0) ? result : null;
      };
      const first = resolve(condition.operand), second = condition.operand2 ? resolve(condition.operand2) : null;
      if (first !== null) switch (condition.operator) {
        case "equal": valid = numeric === first; break;
        case "notEqual": valid = numeric !== first; break;
        case "greaterThan": valid = numeric > first; break;
        case "lessThan": valid = numeric < first; break;
        case "greaterThanOrEqual": valid = numeric >= first; break;
        case "lessThanOrEqual": valid = numeric <= first; break;
        case "between": valid = second !== null && numeric >= Math.min(first, second) && numeric <= Math.max(first, second); break;
        case "notBetween": valid = second !== null && (numeric < Math.min(first, second) || numeric > Math.max(first, second)); break;
      }
    }
  }
  return ownData({valid, ruleId: rule.id, ...(valid ? {} : {behavior: rule.invalidBehavior,
    ...(rule.errorMessage ? {message: rule.errorMessage} : {})}), ...(sourceError ? {sourceError} : {}),
    ...(allowedValues ? {allowedValues} : {})});
}
