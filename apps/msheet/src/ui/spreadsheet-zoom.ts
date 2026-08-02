export const MIN_SPREADSHEET_ZOOM = 50;
export const MAX_SPREADSHEET_ZOOM = 200;
export const SPREADSHEET_ZOOM_STEP = 10;

export function clampSpreadsheetZoom(value: number): number {
  if (!Number.isFinite(value)) return 100;
  return Math.min(
    MAX_SPREADSHEET_ZOOM,
    Math.max(MIN_SPREADSHEET_ZOOM, Math.round(value)),
  );
}

export function stepSpreadsheetZoom(value: number, direction: -1 | 1): number {
  return clampSpreadsheetZoom(value + (direction * SPREADSHEET_ZOOM_STEP));
}
