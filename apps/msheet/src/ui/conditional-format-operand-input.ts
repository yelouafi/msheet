import {
  buildDateSerial,
  getSerialDateParts,
  type ConditionalFormatFormulaOperand,
  type ConditionalFormatNumberOperand,
  type ConditionalFormatTextOperand,
} from "./spreadsheet-ui-session";
import {
  isConditionalFormulaOperandInput,
  isValidConditionalFormulaOperandInput,
  localizeConditionalFormulaForUi as localizeConditionalFormulaForUiFromSession,
  normalizeConditionalFormulaInputForUi as normalizeConditionalFormulaInputForUiFromSession,
} from "../store/conditional-format-helpers";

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
