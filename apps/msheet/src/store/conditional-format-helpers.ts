import type {
  ConditionalFormatRule,
  FormulaReferenceEditInput,
  FormulaReferenceEditOutput,
  SelectionRange,
  SpreadsheetReferenceHighlightSource,
} from "@msheet/session";
import { session } from "./spreadsheet-runtime";

type ConditionalFormatRange = Pick<SelectionRange, "start" | "end">;

export function getConditionalFormatFormulaArgumentSeparator(): string {
  return session.getFormulaArgumentSeparator();
}

export function formatConditionalFormatRanges(
  ranges: ConditionalFormatRange[],
  separator?: string,
): string {
  return session.formatConditionalFormatRanges(ranges, separator);
}

export function parseConditionalFormatRangeText(
  text: string,
  separator?: string,
): SelectionRange[] | null {
  return session.parseConditionalFormatRangeText(text, separator);
}

export function conditionalFormatRulesIntersectRanges(
  rules: ConditionalFormatRule[],
  ranges: SelectionRange[],
): boolean {
  return session.conditionalFormatRulesIntersectRanges(rules, ranges);
}

export function formatConditionalFormulaReferenceRanges(
  ranges: ConditionalFormatRange[],
  refSheetId: string,
  separator?: string,
  editingSheetId?: string | null,
): string {
  return session.formatConditionalFormulaReferenceRanges(
    ranges,
    refSheetId,
    separator,
    editingSheetId,
  );
}

export function isConditionalFormulaOperandInput(value: string): boolean {
  return session.isConditionalFormulaOperandInput(value);
}

export function normalizeConditionalFormulaInputForUi(value: string): string | null {
  return session.normalizeConditionalFormulaInputForUi(value);
}

export function isValidConditionalFormulaOperandInput(value: string): boolean {
  return session.isValidConditionalFormulaOperandInput(value);
}

export function localizeConditionalFormulaForUi(formula: string): string {
  return session.localizeConditionalFormulaForUi(formula);
}

export function startConditionalFormulaReferenceEdit(
  input: FormulaReferenceEditInput,
): FormulaReferenceEditOutput {
  return session.startConditionalFormulaReferenceEdit(input);
}

export function setConditionalFormatReferenceHighlightSource(
  source: SpreadsheetReferenceHighlightSource,
): void {
  session.setReferenceHighlightSource(source);
}

export function clearConditionalFormatReferenceHighlightSource(): void {
  session.clearReferenceHighlightSource("conditionalFormat");
}
