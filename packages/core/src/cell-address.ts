import type { CellCoord } from "./types";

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
