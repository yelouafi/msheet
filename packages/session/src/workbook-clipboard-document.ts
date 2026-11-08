import {ownData} from "@msheet/core/owned-data";
import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import {CalculationLimitError, importWorkbookRangeDocuments} from "@msheet/workbook-runtime";
import type {WorkbookClipboardSource} from "./workbook-clipboard";
import {WORKBOOK_TEXT_PASTE_MAX_FIELDS} from "./workbook-text-paste";

/** Portable content is always a detached copy. Region geometry remains semantic
 * session data; browser transport never constructs selection or paste commands. */
export function prepareWorkbookClipboardDocuments(input: unknown) {
  try {
    const captures = importWorkbookRangeDocuments(input, {maxMaterializedCells: 1_000_000, maxCellReads: 1_000_000, maxExpressionSteps: 8_000_000});
    const sheetId = captures[0].sheetId, ranges = captures.map(source => source.range);
    if (captures.some(source => source.sheetId !== sheetId)) throw new TypeError("Clipboard regions must share a source worksheet.");
    const range = {start: {row: Infinity, col: Infinity}, end: {row: 0, col: 0}};
    for (let index = 0; index < ranges.length; index++) {
      const selected = ranges[index], bounds = normalizeBounds(selected);
      for (let previous = 0; previous < index; previous++) {
        if (doBoundsIntersect(bounds, normalizeBounds(ranges[previous]))) throw new TypeError("Clipboard regions must not overlap.");
      }
      range.start.row = Math.min(range.start.row, selected.start.row); range.start.col = Math.min(range.start.col, selected.start.col);
      range.end.row = Math.max(range.end.row, selected.end.row); range.end.col = Math.max(range.end.col, selected.end.col);
    }
    const rows = range.end.row - range.start.row + 1, cols = range.end.col - range.start.col + 1;
    if (rows > WORKBOOK_TEXT_PASTE_MAX_FIELDS / cols) throw new RangeError("Clipboard selection exceeds the paste limit.");
    const readModel = ownData({mode: "copy" as const, sheetId, range, ranges, rows, cols, ...(captures.length === 1 && captures[0].axis ? {axis: captures[0].axis} : {})});
    const source: WorkbookClipboardSource = Object.freeze({readModel, captures});
    return {status: "prepared" as const, source};
  } catch (error) {
    if (error instanceof RangeError || error instanceof CalculationLimitError)
      return {status: "rejected" as const, code: "clipboardLimit", message: error.message};
    if (error instanceof TypeError)
      return {status: "rejected" as const, code: "invalidClipboardDocument", message: error.message};
    throw error;
  }
}
