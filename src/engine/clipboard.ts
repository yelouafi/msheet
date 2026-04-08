import { colToLetter, letterToCol } from "./core/cell-address";
import { SpreadsheetError } from "./core/errors";
import type { CellCoord, CellFormat, CellValue } from "./core/types";
import { tokenize } from "./formula/tokenizer";
import { TokenType } from "./formula/tokens";

export const SPREADSHEET_CLIPBOARD_MIME = "application/x-msheet";

export interface SpreadsheetClipboardCell {
  input: string;
  format?: CellFormat;
}

export interface SpreadsheetClipboard {
  cells: Record<string, SpreadsheetClipboardCell | null>;
  bounds: { topLeft: CellCoord; bottomRight: CellCoord };
  sourceSheetId: string;
}

export interface SpreadsheetClipboardPayload {
  clipboard: SpreadsheetClipboard;
  clipboardMode: "copy" | "cut";
}

const CELL_REF_RE = /^(\$?)([A-Z]+)(\$?)(\d+)$/i;

export function cloneClipboardCell(
  cell: SpreadsheetClipboardCell | null,
): SpreadsheetClipboardCell | null {
  if (!cell) return null;
  return {
    input: cell.input,
    format: cell.format ? { ...cell.format } : undefined,
  };
}

export function cloneClipboard(
  clipboard: SpreadsheetClipboard,
): SpreadsheetClipboard {
  const cells: Record<string, SpreadsheetClipboardCell | null> = {};
  for (const [key, cell] of Object.entries(clipboard.cells)) {
    cells[key] = cloneClipboardCell(cell);
  }
  return {
    cells,
    bounds: {
      topLeft: { ...clipboard.bounds.topLeft },
      bottomRight: { ...clipboard.bounds.bottomRight },
    },
    sourceSheetId: clipboard.sourceSheetId,
  };
}

export function cloneClipboardPayload(
  payload: SpreadsheetClipboardPayload,
): SpreadsheetClipboardPayload {
  return {
    clipboard: cloneClipboard(payload.clipboard),
    clipboardMode: payload.clipboardMode,
  };
}

function shiftCellRefToken(
  token: string,
  rowOffset: number,
  colOffset: number,
): string {
  const match = token.match(CELL_REF_RE);
  if (!match) return token;

  const absCol = match[1] === "$";
  const col = letterToCol(match[2].toUpperCase());
  const absRow = match[3] === "$";
  const row = parseInt(match[4], 10) - 1;

  const nextCol = absCol ? col : Math.max(0, col + colOffset);
  const nextRow = absRow ? row : Math.max(0, row + rowOffset);

  return `${absCol ? "$" : ""}${colToLetter(nextCol)}${absRow ? "$" : ""}${nextRow + 1}`;
}

export function translateFormulaReferences(
  input: string,
  rowOffset: number,
  colOffset: number,
): string {
  if (rowOffset === 0 && colOffset === 0) return input;

  const trimmed = input.trimStart();
  if (!trimmed.startsWith("=")) return input;

  const eqPos = input.indexOf("=");
  if (eqPos < 0) return input;

  const prefix = input.slice(0, eqPos + 1);
  const body = input.slice(eqPos + 1);

  let tokens;
  try {
    tokens = tokenize(body);
  } catch {
    return input;
  }

  let cursor = 0;
  let changed = false;
  let result = "";

  for (const token of tokens) {
    if (token.type !== TokenType.CellRef) continue;
    result += body.slice(cursor, token.position);
    const nextRef = shiftCellRefToken(token.value, rowOffset, colOffset);
    result += nextRef;
    cursor = token.position + token.value.length;
    changed ||= nextRef !== token.value;
  }

  if (!changed) return input;

  result += body.slice(cursor);
  return `${prefix}${result}`;
}

function escapeTSVField(value: string): string {
  if (/[\"\t\r\n]/.test(value)) {
    return `"${value.replace(/"/g, "\"\"")}"`;
  }
  return value;
}

export function stringifyTSV(rows: string[][]): string {
  return rows.map((row) => row.map(escapeTSVField).join("\t")).join("\n");
}

export function parseTSV(text: string): string[][] {
  if (text === "") return [];

  const rows: string[][] = [[]];
  let current = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];

    if (inQuotes) {
      if (ch === "\"") {
        if (i + 1 < text.length && text[i + 1] === "\"") {
          current += "\"";
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        current += ch;
      }
      continue;
    }

    if (ch === "\"" && current === "") {
      inQuotes = true;
      continue;
    }

    if (ch === "\t") {
      rows[rows.length - 1].push(current);
      current = "";
      continue;
    }

    if (ch === "\r" || ch === "\n") {
      rows[rows.length - 1].push(current);
      current = "";
      if (ch === "\r" && i + 1 < text.length && text[i + 1] === "\n") {
        i++;
      }
      rows.push([]);
      continue;
    }

    current += ch;
  }

  rows[rows.length - 1].push(current);

  const lastRow = rows[rows.length - 1];
  if (lastRow.length === 1 && lastRow[0] === "" && /(?:\r?\n)$/.test(text)) {
    rows.pop();
  }

  return rows;
}

export function cellValueToClipboardText(value: CellValue): string {
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number") return String(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (value instanceof SpreadsheetError) return value.toString();
  return "";
}
