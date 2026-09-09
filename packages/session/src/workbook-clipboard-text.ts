import { CalculationLimitError } from "@msheet/workbook-runtime";
import { ownData } from "@msheet/core/owned-data";
import { normalizeBounds } from "@msheet/core/bounds";
import { getWorkbookCellReadModels } from "./workbook-cell-read-model";
import { stringifyTSV } from "./clipboard-text";
import { WORKBOOK_TEXT_PASTE_MAX_FIELDS, WORKBOOK_TEXT_PASTE_MAX_LENGTH } from "./workbook-text-paste";
import type { WorkbookSessionSnapshot } from "./workbook-session";

/** Formatted text projection only. Rich transfers retain their own metadata and
 * provenance; the browser owns writing this string to the system clipboard. */
export function getWorkbookClipboardTextReadModel(snapshot: WorkbookSessionSnapshot) {
  const unavailable = (reason: "editing" | "emptySelection" | "mergedSelection" | "clipboardLimit" | "calculationLimit") =>
    ownData({status: "unavailable" as const, reason});
  if (snapshot.editing) return unavailable("editing");
  const ranges = snapshot.selection.ranges;
  if (!ranges.length) return unavailable("emptySelection");
  let top = Infinity, left = Infinity, bottom = -Infinity, right = -Infinity;
  for (const range of ranges) {
    const bounds = normalizeBounds(range);
    top = Math.min(top, bounds.topLeft.row); left = Math.min(left, bounds.topLeft.col);
    bottom = Math.max(bottom, bounds.bottomRight.row); right = Math.max(right, bounds.bottomRight.col);
  }
  const width = right - left + 1, height = bottom - top + 1, count = width * height;
  if (!Number.isSafeInteger(count) || count > WORKBOOK_TEXT_PASTE_MAX_FIELDS
    || count * ranges.length > WORKBOOK_TEXT_PASTE_MAX_LENGTH) return unavailable("clipboardLimit");
  const sheetId = snapshot.activeSheetId, bounds = {topLeft: {row: top, col: left}, bottomRight: {row: bottom, col: right}};
  for (const merge of Object.values(snapshot.workbook.sheet(sheetId).merges ?? {})) {
    const merged = normalizeBounds(merge);
    if (merged.topLeft.row <= bottom && merged.bottomRight.row >= top && merged.topLeft.col <= right && merged.bottomRight.col >= left)
      return unavailable("mergedSelection");
  }
  try {
    const models = getWorkbookCellReadModels(snapshot, bounds), rows = Array.from({length: height}, () => Array<string>(width).fill(""));
    let length = 0;
    for (const model of models) {
      if (!model.isSelected) continue;
      const text = model.display.text;
      length += text.length;
      if (length > WORKBOOK_TEXT_PASTE_MAX_LENGTH) return unavailable("clipboardLimit");
      rows[model.coord.row - top][model.coord.col - left] = text;
    }
    const text = stringifyTSV(rows);
    if (text.length > WORKBOOK_TEXT_PASTE_MAX_LENGTH) return unavailable("clipboardLimit");
    return ownData({status: "available" as const, sheetId, bounds, text});
  } catch (error) {
    if (error instanceof CalculationLimitError) return unavailable("calculationLimit");
    throw error;
  }
}
export type WorkbookClipboardTextReadModel = ReturnType<typeof getWorkbookClipboardTextReadModel>;
