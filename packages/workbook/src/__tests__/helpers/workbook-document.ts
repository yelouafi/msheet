import type { WorkbookDocument } from "../../SpreadsheetEngine";

/** Simulates a detached persistence boundary without choosing a file format. */
export function roundTripWorkbookDocument(document: WorkbookDocument): WorkbookDocument {
  return JSON.parse(JSON.stringify(document)) as WorkbookDocument;
}
