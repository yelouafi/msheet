import type {
  ConditionalFormatRule,
  FormulaRef,
  FormulaReferenceEditInput,
  FormulaReferenceEditOutput,
  SelectionRange,
} from "./spreadsheet-ui-session";

export type ConditionalFormatRange = Pick<SelectionRange, "start" | "end">;

export interface ConditionalFormatFormulaInputService {
  isFormulaOperandInput: (value: string) => boolean;
  isValidFormulaOperandInput: (value: string) => boolean;
  localizeFormulaForUi: (formula: string) => string;
  normalizeFormulaInputForUi: (value: string) => string | null;
}

export interface ConditionalFormatSessionBridge extends ConditionalFormatFormulaInputService {
  formatFormulaReferenceRanges: (
    ranges: ConditionalFormatRange[],
    refSheetId: string,
    separator?: string,
    editingSheetId?: string | null,
  ) => string;
  formatRanges: (
    ranges: ConditionalFormatRange[],
    separator?: string,
  ) => string;
  getFormulaHighlightRefs: (input: string) => FormulaRef[];
  getRangeHighlightRefs: (ranges: SelectionRange[] | null) => FormulaRef[];
  parseRangeText: (text: string, separator?: string) => SelectionRange[] | null;
  rulesIntersectRanges: (
    rules: ConditionalFormatRule[],
    ranges: SelectionRange[],
  ) => boolean;
  startFormulaReferenceEdit: (
    input: FormulaReferenceEditInput,
  ) => FormulaReferenceEditOutput;
}
