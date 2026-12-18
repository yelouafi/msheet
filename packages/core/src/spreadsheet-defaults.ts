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

export const WORKSHEET_ZOOM_MIN = 10;
export const WORKSHEET_ZOOM_MAX = 400;
export const WORKSHEET_ZOOM_DEFAULT = 100;
export const WORKSHEET_ZOOM_STEP = 10;

/** Normalize finite zoom inputs; callers validate their input boundary. */
export function normalizeWorksheetZoom(zoom: number): number {
  if (!Number.isFinite(zoom)) throw new TypeError("Worksheet zoom must be finite.");
  return Math.max(WORKSHEET_ZOOM_MIN, Math.min(WORKSHEET_ZOOM_MAX, Math.round(zoom)));
}
