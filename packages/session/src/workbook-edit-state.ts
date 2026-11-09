import type { Immutable } from "@msheet/core/owned-data";
import type { FormulaReferenceEditState } from "@msheet/formula-language";
export interface WorkbookEditReadModel {
  readonly sheetId: string;
  readonly cell: {readonly row: number; readonly col: number};
  readonly input: string;
  /** UTF-16 offsets matching host text controls. */
  readonly selectionStart: number;
  readonly selectionEnd: number;
  readonly autocompleteIndex: number;
  readonly signatureOptionIndex: number;
  readonly autocompleteDismissed: boolean;
  readonly reference: Immutable<FormulaReferenceEditState & {readonly axis?: "row" | "column" | "all"}> | null;
  readonly status: "editing" | "committing";
  readonly rejectionCode?: string;
}

export function normalizeWorkbookEditSelection(input: string, start: number, end: number) {
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end)) throw new TypeError("Expected integer editor offsets.");
  const left = Math.max(0, Math.min(input.length, start)), right = Math.max(0, Math.min(input.length, end));
  return {selectionStart: Math.min(left, right), selectionEnd: Math.max(left, right)};
}
