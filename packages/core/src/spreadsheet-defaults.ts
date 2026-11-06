import type {Worksheet} from "./types";

/** Physical-column bound shared by sheet text runs and print overflow context. */
export const SHEET_TEXT_COLUMN_CAP = 256;

export const DEFAULT_ROWS = 100;
export const DEFAULT_COLS = 26;
export const DEFAULT_COL_WIDTH = 100;
export const DEFAULT_ROW_HEIGHT = 24;
export const MIN_ROW_HEIGHT = 4;

export function resolveWorksheetDefaultRowHeight(sheet: Readonly<Pick<Worksheet, "defaultRowHeight">>): number {
  return sheet.defaultRowHeight ?? DEFAULT_ROW_HEIGHT;
}
