import type {CellRange} from "@msheet/core/types";
import {normalizeBounds} from "@msheet/core/bounds";
import type {WorkbookSnapshot} from "@msheet/workbook-runtime";

const SAMPLE_ROWS = 20, SAMPLE_COLS = 64;

/**
 * Default for a "my data has headers" checkbox, from a bounded sample (the first row, up to 20 rows below it and the
 * first 64 columns). Headers when the first row holds text and no typed value (blank cells are neutral) over typed values
 * (number, date, boolean, error) below. All-text or all-typed samples, and single-row ranges, keep the dialogs' previous
 * default (headers). Anything else (a typed first-row cell in a sample mixing text and typed values) means no headers.
 */
export function detectWorkbookRangeHeaders(workbook: WorkbookSnapshot, sheetId: string, range: CellRange): boolean {
  const {topLeft: start, bottomRight: end} = normalizeBounds(range);
  const lastRow = Math.min(end.row, start.row + SAMPLE_ROWS), lastCol = Math.min(end.col, start.col + SAMPLE_COLS - 1);
  if (lastRow === start.row) return true;
  const kind = (row: number, col: number) => {
    const value = workbook.cell(sheetId, {row, col})?.value;
    return value === null || value === undefined || value === "" ? 0 : typeof value === "string" ? 1 : 2;
  };
  let header = 0, seen = 0;
  for (let col = start.col; col <= lastCol; col++) {
    header |= 1 << kind(start.row, col);
    for (let row = start.row; row <= lastRow; row++) seen |= 1 << kind(row, col);
  }
  // Bit 0: blank seen, bit 1: text seen, bit 2: typed seen. A first row of text and blanks is a header whatever lies
  // below it; otherwise only an all-text or all-typed sample keeps the previous default.
  return (header & 6) === 2 || (seen & 6) !== 6;
}
