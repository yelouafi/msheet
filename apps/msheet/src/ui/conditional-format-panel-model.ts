import {
  buildDateSerial,
  getSerialDateParts,
  type CellFormat,
  type ConditionalFormatCellValueOperator,
  type ConditionalFormatColorScaleStop,
  type ConditionalFormatDateOperator,
  type ConditionalFormatFormulaOperand,
  type ConditionalFormatNumberOperand,
  type ConditionalFormatRule,
  type ConditionalFormatTextOperator,
  type ConditionalFormatTextOperand,
} from "./spreadsheet-ui-session";
import {
  formatConditionalFormatRanges,
  isConditionalFormulaOperandInput,
  isValidConditionalFormulaOperandInput,
  localizeConditionalFormulaForUi as localizeConditionalFormulaForUiFromSession,
  normalizeConditionalFormulaInputForUi as normalizeConditionalFormulaInputForUiFromSession,
} from "../store/conditional-format-helpers";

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
  | "topRankedValues"
  | "bottomRankedValues"
  | "aboveAverage"
  | "belowAverage"
  | "atOrAboveAverage"
  | "atOrBelowAverage"
  | "customFormula";

export type ConditionalFormatReferenceTarget =
  | "applyRange"
  | "threshold"
  | "threshold2"
  | "textValue"
  | "dateValue"
  | "formulaValue"
  | "minStopValue"
  | "midStopValue"
  | "maxStopValue";

export type ColorScaleStopType = ConditionalFormatColorScaleStop["type"];

export const DEFAULT_FILL_COLOR = "#fce8e6";
export const DEFAULT_TEXT_COLOR = "#a50e0e";
export const DEFAULT_COLOR_SCALE_MIN_COLOR = "#f8696b";
export const DEFAULT_COLOR_SCALE_MID_COLOR = "#ffeb84";
export const DEFAULT_COLOR_SCALE_MAX_COLOR = "#63be7b";
export const DEFAULT_DATA_BAR_COLOR = "#4f86f7";
export const DEFAULT_DATA_BAR_NEGATIVE_COLOR = "#ea4335";
export const DEFAULT_DATA_BAR_AXIS_COLOR = "#6b7280";
export const EMPTY_RULES: ConditionalFormatRule[] = [];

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

export const MIN_COLOR_SCALE_STOP_OPTIONS: ColorScaleStopType[] = [
  "min",
  "number",
  "percent",
  "percentile",
  "formula",
];

export const MID_COLOR_SCALE_STOP_OPTIONS: ColorScaleStopType[] = [
  "mid",
  "number",
  "percent",
  "percentile",
  "formula",
];

export const MAX_COLOR_SCALE_STOP_OPTIONS: ColorScaleStopType[] = [
  "max",
  "number",
  "percent",
  "percentile",
  "formula",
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
  return "formula";
}

const REGULAR_RULE_UI_STYLE_KEYS = new Set<string>([
  "bgColor",
  "textColor",
  "bold",
  "italic",
  "underline",
  "strikethrough",
  "fontFamily",
  "fontSize",
  "align",
  "verticalAlign",
  "wrapStyle",
  "displayFormat",
  "displayFormatSource",
]);

export function hasPreservedRegularStyleOutput(format: Partial<CellFormat> | undefined): boolean {
  return Object.entries(format ?? {}).some(([key, value]) => (
    value !== undefined && !REGULAR_RULE_UI_STYLE_KEYS.has(key)
  ));
}

export function hasExplicitFalseTextStyle(format: Partial<CellFormat> | undefined): boolean {
  return format?.bold === false
    || format?.italic === false
    || format?.underline === false
    || format?.strikethrough === false;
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

export function formatRuleRanges(
  rule: ConditionalFormatRule,
  separator: string,
): string {
  return formatConditionalFormatRanges(rule.ranges, separator);
}

function padDatePart(value: number): string {
  return String(value).padStart(2, "0");
}

export function dateInputValueFromDate(date: Date): string {
  return `${date.getFullYear()}-${padDatePart(date.getMonth() + 1)}-${padDatePart(date.getDate())}`;
}

export function dateInputValueFromSerial(serial: number): string {
  const { year, month, day } = getSerialDateParts(serial);
  return `${year}-${padDatePart(month)}-${padDatePart(day)}`;
}

export function parseDateInputValue(value: string): number | null {
  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return null;

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const serial = buildDateSerial(year, month, day);
  const parts = getSerialDateParts(serial);
  return parts.year === year && parts.month === month && parts.day === day
    ? serial
    : null;
}

export function isFormulaOperand(operand: unknown): operand is ConditionalFormatFormulaOperand {
  return (
    typeof operand === "object"
    && operand !== null
    && (operand as { kind?: unknown }).kind === "formula"
    && typeof (operand as { formula?: unknown }).formula === "string"
  );
}

export function isFormulaOperandInput(value: string): boolean {
  return isConditionalFormulaOperandInput(value);
}

export function normalizeConditionalFormulaInputForUi(value: string): string | null {
  return normalizeConditionalFormulaInputForUiFromSession(value);
}

export function isValidFormulaOperandInput(value: string): boolean {
  return isValidConditionalFormulaOperandInput(value);
}

export function isValidNumberOperandInput(value: string): boolean {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) return isValidFormulaOperandInput(trimmed);
  return trimmed.length > 0 && Number.isFinite(Number(trimmed));
}

export function isValidTextOperandInput(value: string): boolean {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) return isValidFormulaOperandInput(trimmed);
  return trimmed.length > 0;
}

export function isValidDateOperandInput(value: string): boolean {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) return isValidFormulaOperandInput(trimmed);
  return parseDateInputValue(trimmed) !== null;
}

export function isValidRankedValueInput(value: string, mode: "count" | "percent"): boolean {
  const numericValue = Number(value.trim());
  if (!Number.isFinite(numericValue)) return false;
  return mode === "count"
    ? Number.isInteger(numericValue) && numericValue >= 1
    : numericValue > 0 && numericValue <= 100;
}

export function shouldShowOperandError(value: string, invalid: boolean): boolean {
  const trimmed = value.trim();
  return invalid && trimmed.length > 0 && trimmed !== "=" && trimmed !== "+";
}

export function localizeConditionalFormulaForUi(formula: string): string {
  return localizeConditionalFormulaForUiFromSession(formula);
}

export function formatNumberOperandForInput(
  operand: ConditionalFormatNumberOperand,
): string {
  return isFormulaOperand(operand)
    ? localizeConditionalFormulaForUi(operand.formula)
    : String(operand);
}

export function formatTextOperandForInput(
  operand: ConditionalFormatTextOperand,
): string {
  return isFormulaOperand(operand)
    ? localizeConditionalFormulaForUi(operand.formula)
    : operand;
}

export function formatDateOperandForInput(
  operand: ConditionalFormatNumberOperand,
): string {
  return isFormulaOperand(operand)
    ? localizeConditionalFormulaForUi(operand.formula)
    : dateInputValueFromSerial(operand);
}

export function getColorScaleStopType(
  stop: ConditionalFormatColorScaleStop | undefined,
  fallback: Extract<ColorScaleStopType, "min" | "mid" | "max">,
): ColorScaleStopType {
  return stop?.type ?? fallback;
}

export function formatColorScaleStopValue(
  stop: ConditionalFormatColorScaleStop | undefined,
): string {
  if (!stop) return "";
  switch (stop.type) {
    case "min":
    case "mid":
    case "max":
      return "";
    case "number":
    case "percent":
    case "percentile":
      return String(stop.value);
    case "formula":
      return localizeConditionalFormulaForUi(stop.value.formula);
  }
}

export function colorScaleStopNeedsValue(stopType: ColorScaleStopType): boolean {
  return stopType === "number"
    || stopType === "percent"
    || stopType === "percentile"
    || stopType === "formula";
}

export function isValidColorScaleStopInput(
  stopType: ColorScaleStopType,
  value: string,
): boolean {
  const trimmed = value.trim();
  switch (stopType) {
    case "min":
    case "mid":
    case "max":
      return true;
    case "number":
      return trimmed.length > 0 && Number.isFinite(Number(trimmed));
    case "percent":
    case "percentile":
    {
      const numeric = Number(trimmed);
      return trimmed.length > 0
        && Number.isFinite(numeric)
        && numeric >= 0
        && numeric <= 100;
    }
    case "formula":
      return isValidFormulaOperandInput(trimmed);
  }
}
