import {CalculationLimitError} from "@msheet/workbook-runtime";
import {normalizeBounds} from "@msheet/core/bounds";
import {serializeDelimitedText, type DelimitedTextDelimiter} from "@msheet/core/delimited-text";
import {getWorkbookCellReadModels} from "./workbook-cell-read-model";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export const WORKBOOK_DELIMITED_TEXT_MAX_LENGTH = 8_000_000;
export const WORKBOOK_DELIMITED_TEXT_MAX_FIELDS = 250_000;

/** Export the published used region as displayed values, independent of selection. */
export function getWorkbookDelimitedTextExportReadModel(snapshot: WorkbookSessionSnapshot, delimiter: DelimitedTextDelimiter) {
  const unavailable = (reason: "editing" | "textLimit" | "calculationLimit") => ({status: "unavailable" as const, reason});
  if (snapshot.editing) return unavailable("editing");
  const sheetId = snapshot.activeSheetId, sheetName = snapshot.workbook.sheet(sheetId).name;
  try {
    const range = snapshot.workbook.usedRange(sheetId);
    if (!range) return {status: "available" as const, sheetId, sheetName, text: ""};
    // Used range includes merged regions, so the cell reader cannot expand this
    // bounded region through a merge outside its checked dimensions.
    const bounds = normalizeBounds(range), {topLeft: start, bottomRight: end} = bounds;
    const width = end.col - start.col + 1, height = end.row - start.row + 1;
    const count = width * height;
    if (!Number.isSafeInteger(count) || count > WORKBOOK_DELIMITED_TEXT_MAX_FIELDS) return unavailable("textLimit");
    const rows = Array.from({length: height}, () => Array<string>(width).fill(""));
    let length = 0;
    for (const model of getWorkbookCellReadModels(snapshot, bounds)) {
      length += model.display.text.length;
      if (length > WORKBOOK_DELIMITED_TEXT_MAX_LENGTH) return unavailable("textLimit");
      rows[model.coord.row - start.row][model.coord.col - start.col] = model.display.text;
    }
    const text = serializeDelimitedText(rows, {delimiter, preserveFieldLineEndings: true});
    if (text.length > WORKBOOK_DELIMITED_TEXT_MAX_LENGTH) return unavailable("textLimit");
    return {status: "available" as const, sheetId, sheetName, text};
  } catch (error) {
    if (error instanceof CalculationLimitError) return unavailable("calculationLimit");
    throw error;
  }
}
