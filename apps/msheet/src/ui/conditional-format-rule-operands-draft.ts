import type {
  ConditionalFormatFormulaOperand,
  ConditionalFormatNumberOperand,
  ConditionalFormatTextOperand,
} from "./spreadsheet-ui-session";
import {
  isFormulaOperandInput,
  normalizeConditionalFormulaInputForUi,
  parseDateInputValue,
} from "./conditional-format-operand-input";

export function buildFormulaOperand(value: string): ConditionalFormatFormulaOperand | null {
  const formula = normalizeConditionalFormulaInputForUi(value);
  return formula ? { kind: "formula", formula } : null;
}

export function buildNumberOperand(value: string): ConditionalFormatNumberOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) {
    return buildFormulaOperand(trimmed);
  }
  const numericValue = Number(trimmed);
  return trimmed.length > 0 && Number.isFinite(numericValue) ? numericValue : null;
}

export function buildTextOperand(value: string): ConditionalFormatTextOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) {
    return buildFormulaOperand(trimmed);
  }
  return trimmed.length > 0 ? trimmed : null;
}

export function buildDateOperand(value: string): ConditionalFormatNumberOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) {
    return buildFormulaOperand(trimmed);
  }
  return parseDateInputValue(trimmed);
}
