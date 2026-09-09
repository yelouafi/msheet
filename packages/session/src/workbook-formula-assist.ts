import { CalculationLimitError, type WorkbookFormulaAssist } from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";
export type WorkbookFormulaAssistReadModel =
  | {readonly status: "available"; readonly result: WorkbookFormulaAssist; readonly autocompleteIndex: number; readonly signatureOptionIndex: number}
  | {readonly status: "inactive" | "calculationLimit"};
export function getWorkbookFormulaAssistReadModel(snapshot: WorkbookSessionSnapshot): WorkbookFormulaAssistReadModel {
  const edit = snapshot.editing;
  if (!edit || edit.reference || edit.status !== "editing" || edit.selectionStart !== edit.selectionEnd) return Object.freeze({status: "inactive"});
  const sheet = snapshot.workbook.sheets.find(sheet => sheet.id === edit.sheetId && sheet.visibility === "visible");
  if (!sheet || edit.cell.row >= sheet.rows || edit.cell.col >= sheet.columns) return Object.freeze({status: "inactive"});
  try {
    const raw = snapshot.workbook.formulaAssist(edit.sheetId, edit.cell, edit.input, edit.selectionEnd);
    const result = edit.autocompleteDismissed ? Object.freeze({...raw, autocomplete: null}) : raw;
    const help = result.signature;
    const options = help && help.activeParameterIndex !== null ? help.signature.parameters[help.activeParameterIndex]?.options ?? [] : [];
    const current = help ? edit.input.slice(help.argumentStart, help.argumentEnd).trim() : "";
    const matched = options.findIndex(option => option.value === current);
    return Object.freeze({status: "available", result,
      autocompleteIndex: result.autocomplete?.suggestions.length ? Math.min(edit.autocompleteIndex, result.autocomplete.suggestions.length - 1) : -1,
      signatureOptionIndex: options.length ? edit.signatureOptionIndex >= 0 ? Math.min(edit.signatureOptionIndex, options.length - 1) : Math.max(0, matched) : -1});
  }
  catch (error) { if (error instanceof CalculationLimitError) return Object.freeze({status: "calculationLimit"}); throw error; }
}
