import {normalizeBounds} from "@msheet/core/bounds";
import {ownData} from "@msheet/core/owned-data";
import type {CellRange} from "@msheet/core/types";
import type {WorkbookSnapshot} from "@msheet/workbook-runtime";
import {detectWorkbookRangeHeaders} from "./workbook-header-detection";

const MAX_DISTANCE = 3, SAMPLE_ROWS = 500, MAX_ITEMS = 500, REGION_CELL_LIMIT = 100_000;

/**
 * A list source to offer (never apply) for a validation target: the nearest column outside the target's data region
 * (left first, then right, up to three columns away) holding a contiguous run of at least two nonblank cells. The run
 * is the column's first such run starting within the first 500 rows; a first cell on the target's header row (the row
 * just above the target, or the top row of its data region when that region has headers) is a header, not an item.
 * The run stops at a blank or after 500 items, so the work is bounded whatever the sheet size. Columns of the target's
 * own data region are row data, not a list.
 */
export function getWorkbookDataValidationListSuggestion(workbook: WorkbookSnapshot, sheetId: string,
  ranges: readonly Readonly<CellRange>[]): {sheetId: string; range: CellRange} | null {
  const sheet = workbook.sheets.find(candidate => candidate.id === sheetId);
  if (!sheet || !ranges.length) return null;
  const target = normalizeBounds(ranges[0]);
  const found = workbook.currentRegionWithinCellLimit(sheetId, target.topLeft, REGION_CELL_LIMIT).range;
  const region = found ? normalizeBounds(found) : null;
  const left = Math.min(target.topLeft.col, region?.topLeft.col ?? Infinity);
  const right = Math.max(target.bottomRight.col, region?.bottomRight.col ?? -Infinity);
  const headerRows = new Set([target.topLeft.row - 1]);
  if (found && region && detectWorkbookRangeHeaders(workbook, sheetId, found)) headerRows.add(region.topLeft.row);
  const covered = (col: number) => ranges.some(range => {const bounds = normalizeBounds(range); return col >= bounds.topLeft.col && col <= bounds.bottomRight.col;});
  const filled = (row: number, col: number) => {
    const cell = workbook.cell(sheetId, {row, col});
    return !!cell && (cell.input.trim() !== "" || (cell.value !== null && cell.value !== undefined && cell.value !== ""));
  };
  const lastSampleRow = Math.min(sheet.rows, SAMPLE_ROWS) - 1;
  for (let distance = 1; distance <= MAX_DISTANCE; distance++) {
    for (const col of [left - distance, right + distance]) {
      if (col < 0 || col >= sheet.columns || covered(col)) continue;
      for (let first = 0; first <= lastSampleRow; first++) {
        if (!filled(first, col)) continue;
        const start = headerRows.has(first) && first + 1 < sheet.rows && filled(first + 1, col) ? first + 1 : first;
        let end = start;
        while (end + 1 < sheet.rows && end + 1 < start + MAX_ITEMS && filled(end + 1, col)) end++;
        if (end > start) return ownData({sheetId, range: {start: {row: start, col}, end: {row: end, col}}});
        first = end;
      }
    }
  }
  return null;
}
