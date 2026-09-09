import { CalculationLimitError, type WorkbookFormulaReferences } from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";

export type WorkbookFormulaReferencesReadModel =
  | {readonly status: "available"; readonly refs: WorkbookFormulaReferences}
  | {readonly status: "inactive" | "calculationLimit"};

/** Logical edit references remain tied to the editing worksheet while the
 * active worksheet can change during reference picking. */
export function getWorkbookFormulaReferencesReadModel(snapshot: WorkbookSessionSnapshot): WorkbookFormulaReferencesReadModel {
  const edit = snapshot.editing;
  if (!edit || edit.status !== "editing") return Object.freeze({status: "inactive"});
  const sheet = snapshot.workbook.sheets.find(sheet => sheet.id === edit.sheetId && sheet.visibility === "visible");
  if (!sheet || edit.cell.row >= sheet.rows || edit.cell.col >= sheet.columns) return Object.freeze({status: "inactive"});
  try {
    return Object.freeze({status: "available", refs: snapshot.workbook.formulaReferences(edit.sheetId, edit.cell, edit.input)});
  } catch (error) {
    if (error instanceof CalculationLimitError) return Object.freeze({status: "calculationLimit"});
    throw error;
  }
}
