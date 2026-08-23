import {
  useMemo,
} from "react";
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
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";
import type { ConditionalFormatSessionBridge } from "./conditional-format-session-bridge";

type ConditionalFormatRange = Pick<SelectionRange, "start" | "end">;

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function formatConditionalFormatRanges(
  ranges: readonly ConditionalFormatRange[],
  separator?: string,
): string {
  return getSession().conditionalFormats.formatRanges(ranges, separator);
}

function parseConditionalFormatRangeText(
  text: string,
  separator?: string,
): SelectionRange[] | null {
  return getSession().conditionalFormats.parseRangeText(text, separator);
}

function conditionalFormatRulesIntersectRanges(
  rules: readonly ConditionalFormatRuleReadView[],
  ranges: readonly SelectionRange[],
): boolean {
  return getSession().conditionalFormats.rulesIntersectRanges(rules, ranges);
}

function getConditionalFormatPivotScopeReadModel(
  scope: ConditionalFormatPivotScope,
): SpreadsheetConditionalFormatPivotScopeReadModel | null {
  return getSession().conditionalFormats.getPivotScopeReadModel(scope);
}

function formatConditionalFormulaReferenceRanges(
  ranges: readonly ConditionalFormatRange[],
  refSheetId: string,
  separator?: string,
  editingSheetId?: string | null,
): string {
  return getSession().conditionalFormats.formatFormulaReferenceRanges(
    ranges,
    refSheetId,
    separator,
    editingSheetId,
  );
}

function isConditionalFormulaOperandInput(value: string): boolean {
  return getSession().conditionalFormats.isFormulaOperandInput(value);
}

function normalizeConditionalFormulaInputForUi(value: string): string | null {
  return getSession().conditionalFormats.normalizeFormulaInputForUi(value);
}

function isValidConditionalFormulaOperandInput(value: string): boolean {
  return getSession().conditionalFormats.isValidFormulaOperandInput(value);
}

function localizeConditionalFormulaForUi(formula: string): string {
  return getSession().conditionalFormats.localizeFormulaForUi(formula);
}

function startConditionalFormulaReferenceEdit(
  input: FormulaReferenceEditInput,
): FormulaReferenceEditOutput {
  return getSession().conditionalFormats.startFormulaReferenceEdit(input);
}

function createSetConditionalFormatReferenceHighlightCommand(
  source: SpreadsheetReferenceHighlightSource,
): SpreadsheetReferenceHighlightCommand {
  return {
    kind: "setReferenceHighlightSource",
    source,
  };
}

function dispatchConditionalFormatReferenceHighlightCommand(
  command: SpreadsheetReferenceHighlightCommand,
): boolean {
  return getSession().referenceHighlights.dispatch(command);
}

export function useConditionalFormatSessionModel(): ConditionalFormatSessionBridge {
  return useMemo(
    () => ({
      formatFormulaReferenceRanges: formatConditionalFormulaReferenceRanges,
      formatRanges: formatConditionalFormatRanges,
      isFormulaOperandInput: isConditionalFormulaOperandInput,
      isValidFormulaOperandInput: isValidConditionalFormulaOperandInput,
      localizeFormulaForUi: localizeConditionalFormulaForUi,
      normalizeFormulaInputForUi: normalizeConditionalFormulaInputForUi,
      parseRangeText: parseConditionalFormatRangeText,
      rulesIntersectRanges: conditionalFormatRulesIntersectRanges,
      getPivotScopeReadModel: getConditionalFormatPivotScopeReadModel,
      createSetReferenceHighlightCommand: createSetConditionalFormatReferenceHighlightCommand,
      clearReferenceHighlightCommand: {
        kind: "clearReferenceHighlightSource",
        sourceKind: "conditionalFormat",
      },
      dispatchReferenceHighlightCommand: dispatchConditionalFormatReferenceHighlightCommand,
      startFormulaReferenceEdit: startConditionalFormulaReferenceEdit,
    }),
    [],
  );
}
