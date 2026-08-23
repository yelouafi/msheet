import type {
  ConditionalFormatRuleReadView,
  ConditionalFormatPivotScope,
  FormulaReferenceEditInput,
  FormulaReferenceEditOutput,
  SelectionRange,
  SpreadsheetReferenceHighlightCommand,
  SpreadsheetReferenceHighlightSource,
  SpreadsheetConditionalFormatPivotScopeReadModel,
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
    ranges: readonly ConditionalFormatRange[],
    refSheetId: string,
    separator?: string,
    editingSheetId?: string | null,
  ) => string;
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
  ) => SpreadsheetConditionalFormatPivotScopeReadModel | null;
  createSetReferenceHighlightCommand: (
    source: SpreadsheetReferenceHighlightSource,
  ) => SpreadsheetReferenceHighlightCommand;
  clearReferenceHighlightCommand: SpreadsheetReferenceHighlightCommand;
  dispatchReferenceHighlightCommand: (
    command: SpreadsheetReferenceHighlightCommand,
  ) => boolean;
  startFormulaReferenceEdit: (
    input: FormulaReferenceEditInput,
  ) => FormulaReferenceEditOutput;
}
