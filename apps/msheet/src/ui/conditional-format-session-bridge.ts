import type {
  ConditionalFormatRuleReadView,
  ConditionalFormatPivotScope,
  SelectionRange,
  WorkbookConditionalFormatReferenceDraft,
  ConditionalFormatPivotScopeReadModel,
} from "./spreadsheet-ui-session";

export type ConditionalFormatRange = Pick<SelectionRange, "start" | "end">;

export interface ConditionalFormatFormulaInputService {
  isFormulaOperandInput: (value: string) => boolean;
  isValidFormulaOperandInput: (value: string) => boolean;
  localizeFormulaForUi: (formula: string) => string;
  normalizeFormulaInputForUi: (value: string) => string | null;
}

export interface ConditionalFormatSessionBridge extends ConditionalFormatFormulaInputService {
  formatRanges: (
    ranges: readonly ConditionalFormatRange[],
    separator?: string,
  ) => string;
  parseRangeText: (text: string, separator?: string) => SelectionRange[] | null;
  rulesIntersectRanges: (
    rules: readonly ConditionalFormatRuleReadView[],
    ranges: readonly SelectionRange[],
  ) => boolean;
  getPivotScopeReadModel: (
    scope: ConditionalFormatPivotScope,
  ) => ConditionalFormatPivotScopeReadModel | null;
  setReferenceHighlight: (draft: WorkbookConditionalFormatReferenceDraft | null) => void;
}
