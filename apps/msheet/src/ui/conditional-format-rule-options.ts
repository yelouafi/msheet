import type {
  ConditionalFormatCellValueOperator,
  ConditionalFormatDateOperator,
  ConditionalFormatTextOperator,
} from "./spreadsheet-ui-session";

export type RulePickerGroupId =
  | "special"
  | "visual"
  | "rankedAverage"
  | "number"
  | "text"
  | "date"
  | "formula";

export type ConditionalFormatConditionOption =
  | ConditionalFormatCellValueOperator
  | ConditionalFormatDateOperator
  | "textContains"
  | "textDoesNotContain"
  | "textBeginsWith"
  | "textEndsWith"
  | "textEqualTo"
  | "blank"
  | "nonBlank"
  | "error"
  | "nonError"
  | "duplicateValues"
  | "uniqueValues"
  | "colorScale"
  | "dataBar"
  | "iconSet"
  | "topRankedValues"
  | "bottomRankedValues"
  | "aboveAverage"
  | "belowAverage"
  | "atOrAboveAverage"
  | "atOrBelowAverage"
  | "customFormula";

export const CELL_VALUE_OPERATOR_OPTIONS: ConditionalFormatCellValueOperator[] = [
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "equalTo",
  "notEqualTo",
  "between",
  "notBetween",
];

export const TEXT_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "textContains",
  "textDoesNotContain",
  "textBeginsWith",
  "textEndsWith",
  "textEqualTo",
];

export const BLANK_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "blank",
  "nonBlank",
];

export const ERROR_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "error",
  "nonError",
];

export const DUPLICATE_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "duplicateValues",
  "uniqueValues",
];

export const COLOR_SCALE_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "colorScale",
];

export const DATA_BAR_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "dataBar",
];

export const ICON_SET_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "iconSet",
];

export const RANKED_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "topRankedValues",
  "bottomRankedValues",
];

export const AVERAGE_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "aboveAverage",
  "belowAverage",
  "atOrAboveAverage",
  "atOrBelowAverage",
];

export const FORMULA_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "customFormula",
];

export const DATE_OPERATOR_OPTIONS: ConditionalFormatDateOperator[] = [
  "dateIs",
  "dateBefore",
  "dateOnOrBefore",
  "dateAfter",
  "dateOnOrAfter",
  "today",
  "yesterday",
  "tomorrow",
  "last7Days",
  "lastWeek",
  "thisWeek",
  "nextWeek",
  "lastMonth",
  "thisMonth",
  "nextMonth",
];

export function getRulePickerGroupIdForOperator(
  operator: ConditionalFormatConditionOption,
): RulePickerGroupId {
  if (CELL_VALUE_OPERATOR_OPTIONS.includes(operator as ConditionalFormatCellValueOperator)) {
    return "number";
  }
  if (TEXT_OPERATOR_OPTIONS.includes(operator)) return "text";
  if (DATE_OPERATOR_OPTIONS.includes(operator as ConditionalFormatDateOperator)) return "date";
  if (BLANK_OPERATOR_OPTIONS.includes(operator)) return "special";
  if (ERROR_OPERATOR_OPTIONS.includes(operator)) return "special";
  if (DUPLICATE_OPERATOR_OPTIONS.includes(operator)) return "special";
  if (RANKED_OPERATOR_OPTIONS.includes(operator)) return "rankedAverage";
  if (AVERAGE_OPERATOR_OPTIONS.includes(operator)) return "rankedAverage";
  if (COLOR_SCALE_OPERATOR_OPTIONS.includes(operator)) return "visual";
  if (DATA_BAR_OPERATOR_OPTIONS.includes(operator)) return "visual";
  if (ICON_SET_OPERATOR_OPTIONS.includes(operator)) return "visual";
  return "formula";
}

export function isTwoValueOperator(
  operator: ConditionalFormatCellValueOperator,
): operator is "between" | "notBetween" {
  return operator === "between" || operator === "notBetween";
}

export function isCellValueOperator(
  operator: ConditionalFormatConditionOption,
): operator is ConditionalFormatCellValueOperator {
  return CELL_VALUE_OPERATOR_OPTIONS.includes(operator as ConditionalFormatCellValueOperator);
}

export function isTextOperator(operator: ConditionalFormatConditionOption): boolean {
  return TEXT_OPERATOR_OPTIONS.includes(operator);
}

export function isFormulaOperator(operator: ConditionalFormatConditionOption): boolean {
  return FORMULA_OPERATOR_OPTIONS.includes(operator);
}

export function isRankedValueOperator(operator: ConditionalFormatConditionOption): boolean {
  return RANKED_OPERATOR_OPTIONS.includes(operator);
}

export function isDateOperator(
  operator: ConditionalFormatConditionOption,
): operator is ConditionalFormatDateOperator {
  return DATE_OPERATOR_OPTIONS.includes(operator as ConditionalFormatDateOperator);
}

export function isRelativeDateOperator(
  operator: ConditionalFormatDateOperator,
): operator is
  | "today"
  | "yesterday"
  | "tomorrow"
  | "last7Days"
  | "lastWeek"
  | "thisWeek"
  | "nextWeek"
  | "lastMonth"
  | "thisMonth"
  | "nextMonth" {
  return operator === "today"
    || operator === "yesterday"
    || operator === "tomorrow"
    || operator === "last7Days"
    || operator === "lastWeek"
    || operator === "thisWeek"
    || operator === "nextWeek"
    || operator === "lastMonth"
    || operator === "thisMonth"
    || operator === "nextMonth";
}

export function mapTextConditionOption(
  operator: ConditionalFormatConditionOption,
): ConditionalFormatTextOperator | null {
  switch (operator) {
    case "textContains":
      return "contains";
    case "textDoesNotContain":
      return "notContains";
    case "textBeginsWith":
      return "beginsWith";
    case "textEndsWith":
      return "endsWith";
    case "textEqualTo":
      return "equalTo";
    default:
      return null;
  }
}

export function mapTextOperatorToConditionOption(
  operator: ConditionalFormatTextOperator,
): ConditionalFormatConditionOption {
  switch (operator) {
    case "contains":
      return "textContains";
    case "notContains":
      return "textDoesNotContain";
    case "beginsWith":
      return "textBeginsWith";
    case "endsWith":
      return "textEndsWith";
    case "equalTo":
      return "textEqualTo";
  }
}
