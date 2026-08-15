import type {
  ConditionalFormatFormulaOperand,
  ConditionalFormatNumberOperand,
  ConditionalFormatTextOperand,
} from "./spreadsheet-ui-session";
import type { ConditionalFormatFormulaInputService } from "./conditional-format-session-bridge";
import {
  isFormulaOperandInput,
  normalizeConditionalFormulaInputForUi,
  parseDateInputValue,
} from "./conditional-format-operand-input";

export function buildFormulaOperand(
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): ConditionalFormatFormulaOperand | null {
  const formula = normalizeConditionalFormulaInputForUi(value, formulaInput);
  return formula ? { kind: "formula", formula } : null;
}

export function buildNumberOperand(
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): ConditionalFormatNumberOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed, formulaInput)) {
    return buildFormulaOperand(trimmed, formulaInput);
  }
  const numericValue = Number(trimmed);
  return trimmed.length > 0 && Number.isFinite(numericValue) ? numericValue : null;
}

export function buildTextOperand(
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): ConditionalFormatTextOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed, formulaInput)) {
    return buildFormulaOperand(trimmed, formulaInput);
  }
  return trimmed.length > 0 ? trimmed : null;
}

export function buildDateOperand(
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): ConditionalFormatNumberOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed, formulaInput)) {
    return buildFormulaOperand(trimmed, formulaInput);
  }
  return parseDateInputValue(trimmed);
}
