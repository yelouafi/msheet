import type { CellCoord } from "./types";

export function cellKey(row: number, col: number): string {
  return `${row},${col}`;
}

export function sheetCellKey(sheetId: string, row: number, col: number): string {
  return `${sheetId}!${row},${col}`;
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
