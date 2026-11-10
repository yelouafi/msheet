import type { CellCoord, CellRange } from "./types";

export const MAX_ROWS = 2 ** 20;
export const MAX_COLS = 2 ** 14;

/** Worksheet-space endpoints used to encode whole-axis clear command ranges. */
export const WHOLE_AXIS_END = Object.freeze({row: MAX_ROWS - 1, col: MAX_COLS - 1});
/** Whole coverage is derived from worksheet endpoints, never the current grid. */
export function spansWholeAxis(range: Readonly<CellRange>, axis: "row" | "col"): boolean {
  return Math.min(range.start[axis], range.end[axis]) === 0
    && Math.max(range.start[axis], range.end[axis]) === WHOLE_AXIS_END[axis];
}
export const MAX_SHEET_COUNT = 2 ** 19;
const CELL_KEY_SPACE = 2 ** 34;
declare const cellKeyBrand: unique symbol;
declare const workbookCellKeyBrand: unique symbol;
export type CellKey = number & {readonly [cellKeyBrand]: true};
export type WorkbookCellKey = number & {readonly [workbookCellKeyBrand]: true};

export function isCellCoordinate(row: number, col: number): boolean {
  return Number.isInteger(row) && row >= 0 && row < MAX_ROWS && Number.isInteger(col) && col >= 0 && col < MAX_COLS;
}
export function isGridSize(rows: number, cols: number): boolean {
  return Number.isInteger(rows) && rows > 0 && rows <= MAX_ROWS && Number.isInteger(cols) && cols > 0 && cols <= MAX_COLS;
}
/** Arithmetic position keys; existing string keys below remain wire/map APIs. */
export function packCellKey(row: number, col: number): CellKey {
  if (!isCellCoordinate(row, col)) throw new RangeError("Cell coordinates exceed worksheet limits.");
  return (row * MAX_COLS + col) as CellKey;
}
function assertCellKey(key: number): void {
  if (!Number.isInteger(key) || key < 0 || key >= CELL_KEY_SPACE) throw new RangeError("Invalid packed cell key.");
}
export function cellKeyRow(key: number): number {assertCellKey(key); return Math.floor(key / MAX_COLS);}
export function cellKeyCol(key: number): number {assertCellKey(key); return key % MAX_COLS;}
export function packWorkbookCellKey(sheetOrdinal: number, row: number, col: number): WorkbookCellKey {
  if (!Number.isInteger(sheetOrdinal) || sheetOrdinal < 0 || sheetOrdinal >= MAX_SHEET_COUNT) throw new RangeError("Invalid worksheet ordinal.");
  return (sheetOrdinal * CELL_KEY_SPACE + packCellKey(row, col)) as WorkbookCellKey;
}
function assertWorkbookCellKey(key: number): void {
  if (!Number.isSafeInteger(key) || key < 0) throw new RangeError("Invalid packed workbook cell key.");
}
export function workbookCellKeySheet(key: number): number {assertWorkbookCellKey(key); return Math.floor(key / CELL_KEY_SPACE);}
export function workbookCellKeyCell(key: number): CellKey {assertWorkbookCellKey(key); return (key % CELL_KEY_SPACE) as CellKey;}

export function cellKey(row: number, col: number): string {
  return `${row},${col}`;
}

export function sheetCellKey(sheetId: string, row: number, col: number): string {
  return `${sheetId}!${row},${col}`;
}

/**
 * Decode a key produced by `sheetCellKey` into its sheet and coordinate parts.
 *
 * The sheet component is unconstrained: worksheet names may legally contain
 * `!` (Excel forbids only `\ / ? * [ ] :`), and imported documents may supply
 * any sheet id. The coordinate suffix is always `row,col`, so the separator is
 * the LAST `!` in the key. Splitting on the first one silently corrupts every
 * key belonging to such a sheet.
 *
 * Returns the whole key as the sheet part when no separator is present, so
 * callers that look the sheet up and skip on a miss keep their existing
 * behavior for malformed keys.
 */
export function parseSheetCellKey(key: string): [sheetKey: string, coordKey: string] {
  const separatorIndex = key.lastIndexOf("!");
  if (separatorIndex < 0) return [key, ""];
  return [key.slice(0, separatorIndex), key.slice(separatorIndex + 1)];
}

export function parseKey(key: string): CellCoord {
  const [r, c] = key.split(",");
  return { row: parseInt(r, 10), col: parseInt(c, 10) };
}

export function colToLetter(col: number): string {
  let result = "";
  let c = col;
  while (c >= 0) {
    result = String.fromCharCode(65 + (c % 26)) + result;
    c = Math.floor(c / 26) - 1;
  }
  return result;
}

export function letterToCol(letters: string): number {
  let result = 0;
  for (let i = 0; i < letters.length; i++) {
    result = result * 26 + (letters.charCodeAt(i) - 64);
  }
  return result - 1;
}

export function coordToLabel(coord: CellCoord): string {
  return `${colToLetter(coord.col)}${coord.row + 1}`;
}

export function labelToCoord(label: string): CellCoord | null {
  const match = label.match(/^([A-Z]+)(\d+)$/i);
  if (!match) return null;
  return {
    col: letterToCol(match[1].toUpperCase()),
    row: parseInt(match[2], 10) - 1,
  };
}
