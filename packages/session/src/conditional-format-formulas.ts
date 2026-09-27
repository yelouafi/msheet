import type { CellCoord } from "@msheet/core/types";
import {
  normalizeFormulaReferenceSelection,
  startFormulaReferenceEdit,
  type FormulaReferenceEditState,
} from "@msheet/formula-language";

export interface ConditionalFormulaReferenceEditInput {
  value: string;
  label: string;
  selectionStart: number;
  selectionEnd: number;
  target: CellCoord;
  current: CellCoord;
  sheetId: string;
  activeState?: FormulaReferenceEditState | null;
  replaceNonFormulaValue?: boolean;
}

export interface ConditionalFormulaReferenceEditOutput {
  value: string;
  cursor: number;
  referenceState: FormulaReferenceEditState;
}

export function startConditionalFormulaReferenceEdit(
  input: ConditionalFormulaReferenceEditInput,
): ConditionalFormulaReferenceEditOutput {
  const selection = normalizeFormulaReferenceSelection(input.value, {
    start: input.selectionStart,
    end: input.selectionEnd,
  });
  const edit = startFormulaReferenceEdit({
    value: input.value,
    label: input.label,
    selectionStart: selection.start,
    selectionEnd: selection.end,
    target: input.target,
    current: input.current,
    sheetId: input.sheetId,
    activeState: input.activeState,
    ensureFormulaPrefix: true,
    replaceNonFormulaValue: input.replaceNonFormulaValue,
  });

  return {
    value: edit.value,
    cursor: edit.cursor,
    referenceState: edit.referenceState,
  };
}
