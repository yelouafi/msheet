import {
  buildDateSerial,
  getSerialEntryDateParts,
  type ConditionalFormatFormulaOperand,
  type ConditionalFormatNumberOperand,
  type ConditionalFormatTextOperand,
} from "./spreadsheet-ui-session";
import type { ConditionalFormatFormulaInputService } from "./conditional-format-session-bridge";

function padDatePart(value: number): string {
  return String(value).padStart(2, "0");
}

export function dateInputValueFromDate(date: Date): string {
  return `${date.getFullYear()}-${padDatePart(date.getMonth() + 1)}-${padDatePart(date.getDate())}`;
}

export function dateInputValueFromSerial(serial: number): string {
  const { year, month, day } = getSerialEntryDateParts(serial);
  return `${year}-${padDatePart(month)}-${padDatePart(day)}`;
}

export function parseDateInputValue(value: string): number | null {
  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return null;

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  if (year < 100) return null;
  const serial = buildDateSerial(year, month, day);
  const parts = getSerialEntryDateParts(serial);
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

export function isFormulaOperandInput(
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): boolean {
  return formulaInput.isFormulaOperandInput(value);
}

export function normalizeConditionalFormulaInputForUi(
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): string | null {
  return formulaInput.normalizeFormulaInputForUi(value);
}

export function isValidFormulaOperandInput(
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): boolean {
  return formulaInput.isValidFormulaOperandInput(value);
}

export function isValidNumberOperandInput(
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): boolean {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed, formulaInput)) return isValidFormulaOperandInput(trimmed, formulaInput);
  return trimmed.length > 0 && Number.isFinite(Number(trimmed));
}

export function isValidTextOperandInput(
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): boolean {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed, formulaInput)) return isValidFormulaOperandInput(trimmed, formulaInput);
  return trimmed.length > 0;
}

export function isValidDateOperandInput(
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): boolean {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed, formulaInput)) return isValidFormulaOperandInput(trimmed, formulaInput);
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

export function localizeConditionalFormulaForUi(
  formula: string,
  formulaInput: ConditionalFormatFormulaInputService,
): string {
  return formulaInput.localizeFormulaForUi(formula);
}

export function formatNumberOperandForInput(
  operand: ConditionalFormatNumberOperand,
  formulaInput: ConditionalFormatFormulaInputService,
): string {
  return isFormulaOperand(operand)
    ? localizeConditionalFormulaForUi(operand.formula, formulaInput)
    : String(operand);
}

export function formatTextOperandForInput(
  operand: ConditionalFormatTextOperand,
  formulaInput: ConditionalFormatFormulaInputService,
): string {
  return isFormulaOperand(operand)
    ? localizeConditionalFormulaForUi(operand.formula, formulaInput)
    : operand;
}

export function formatDateOperandForInput(
  operand: ConditionalFormatNumberOperand,
  formulaInput: ConditionalFormatFormulaInputService,
): string {
  return isFormulaOperand(operand)
    ? localizeConditionalFormulaForUi(operand.formula, formulaInput)
    : dateInputValueFromSerial(operand);
}
