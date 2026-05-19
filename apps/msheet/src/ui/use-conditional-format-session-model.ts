import {
  useMemo,
} from "react";
import type {
  ConditionalFormatRule,
  FormulaReferenceEditInput,
  FormulaReferenceEditOutput,
  SelectionRange,
  SpreadsheetReferenceHighlightCommand,
  SpreadsheetReferenceHighlightSource,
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
  ranges: ConditionalFormatRange[],
  separator?: string,
): string {
  return getSession().formatConditionalFormatRanges(ranges, separator);
}

function parseConditionalFormatRangeText(
  text: string,
  separator?: string,
): SelectionRange[] | null {
  return getSession().parseConditionalFormatRangeText(text, separator);
}

function conditionalFormatRulesIntersectRanges(
  rules: ConditionalFormatRule[],
  ranges: SelectionRange[],
): boolean {
  return getSession().conditionalFormatRulesIntersectRanges(rules, ranges);
}

function formatConditionalFormulaReferenceRanges(
  ranges: ConditionalFormatRange[],
  refSheetId: string,
  separator?: string,
  editingSheetId?: string | null,
): string {
  return getSession().formatConditionalFormulaReferenceRanges(
    ranges,
    refSheetId,
    separator,
    editingSheetId,
  );
}

function isConditionalFormulaOperandInput(value: string): boolean {
  return getSession().isConditionalFormulaOperandInput(value);
}

function normalizeConditionalFormulaInputForUi(value: string): string | null {
  return getSession().normalizeConditionalFormulaInputForUi(value);
}

function isValidConditionalFormulaOperandInput(value: string): boolean {
  return getSession().isValidConditionalFormulaOperandInput(value);
}

function localizeConditionalFormulaForUi(formula: string): string {
  return getSession().localizeConditionalFormulaForUi(formula);
}

function startConditionalFormulaReferenceEdit(
  input: FormulaReferenceEditInput,
): FormulaReferenceEditOutput {
  return getSession().startConditionalFormulaReferenceEdit(input);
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
  return getSession().dispatchReferenceHighlightCommand(command);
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
