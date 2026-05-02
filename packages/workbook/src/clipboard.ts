import { colToLetter, letterToCol } from "@msheet/core/cell-address";
import { ErrorType } from "@msheet/core/errors";
import { SpreadsheetError } from "@msheet/core/errors";
import type {
  BorderEdge,
  CellCoord,
  CellFormat,
  CellValue,
  ConditionalFormatRule,
  SelectionRange,
} from "@msheet/core/types";
import { cloneCellFormat } from "@msheet/core/cell-format";
import { cloneConditionalFormatRules } from "./conditional-formatting";
import { cloneBorderEdges } from "@msheet/core/borders";
import { getFormulaInputParts } from "@msheet/formula-language";
import { tokenize } from "@msheet/formula/tokenizer";
import { TokenType } from "@msheet/formula/tokens";
import { isNumericValue, numericToCanonicalString } from "@msheet/core/numeric";

export const SPREADSHEET_CLIPBOARD_MIME = "application/x-msheet";
export type SpreadsheetPasteSpecialMode =
  | "values"
  | "formats"
  | "formula"
  | "column-width";

export interface SpreadsheetClipboardCell {
  input: string;
  format?: CellFormat;
  valueText?: string;
}

export interface SpreadsheetClipboard {
  cells: Record<string, SpreadsheetClipboardCell | null>;
  borderEdges?: Record<string, BorderEdge>;
  conditionalFormats?: ConditionalFormatRule[];
  columnWidths?: Record<number, number | null>;
  ranges?: SelectionRange[];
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
    format: cloneCellFormat(cell.format),
    valueText: cell.valueText,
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
    borderEdges: cloneBorderEdges(clipboard.borderEdges),
    conditionalFormats: cloneConditionalFormatRules(clipboard.conditionalFormats),
    columnWidths: clipboard.columnWidths ? { ...clipboard.columnWidths } : undefined,
    ranges: clipboard.ranges?.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    })),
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
): { value: string; valid: boolean } {
  const match = token.match(CELL_REF_RE);
  if (!match) return { value: token, valid: true };

  const absCol = match[1] === "$";
  const col = letterToCol(match[2].toUpperCase());
  const absRow = match[3] === "$";
  const row = parseInt(match[4], 10) - 1;

  const nextCol = absCol ? col : col + colOffset;
  const nextRow = absRow ? row : row + rowOffset;

  if (nextCol < 0 || nextRow < 0) {
    return { value: ErrorType.REF, valid: false };
  }

  return {
    value: `${absCol ? "$" : ""}${colToLetter(nextCol)}${absRow ? "$" : ""}${nextRow + 1}`,
    valid: true,
  };
}

export function translateFormulaReferences(
  input: string,
  rowOffset: number,
  colOffset: number,
): string {
  if (rowOffset === 0 && colOffset === 0) return input;

  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  const prefix = input.slice(0, formula.prefixIndex + 1);
  const body = formula.expression;

  let tokens;
  try {
    tokens = tokenize(body);
  } catch {
    return input;
  }

  let cursor = 0;
  let changed = false;
  let result = "";

  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];

    if (
      token.type === TokenType.Identifier &&
      tokens[i + 1]?.type === TokenType.Exclamation &&
      tokens[i + 2]?.type === TokenType.CellRef
    ) {
      const firstRef = tokens[i + 2];
      const isRange =
        tokens[i + 3]?.type === TokenType.Colon &&
        tokens[i + 4]?.type === TokenType.CellRef;

      if (isRange) {
        const secondRef = tokens[i + 4];
        const nextFirst = shiftCellRefToken(firstRef.value, rowOffset, colOffset);
        const nextSecond = shiftCellRefToken(secondRef.value, rowOffset, colOffset);

        if (!nextFirst.valid || !nextSecond.valid) {
          result += body.slice(cursor, token.position);
          result += ErrorType.REF;
          cursor = secondRef.position + secondRef.value.length;
          changed = true;
        } else {
          result += body.slice(cursor, firstRef.position);
          result += nextFirst.value;
          cursor = firstRef.position + firstRef.value.length;
          result += body.slice(cursor, secondRef.position);
          result += nextSecond.value;
          cursor = secondRef.position + secondRef.value.length;
          changed ||= nextFirst.value !== firstRef.value || nextSecond.value !== secondRef.value;
        }
        i += 4;
        continue;
      }

      const nextRef = shiftCellRefToken(firstRef.value, rowOffset, colOffset);
      result += body.slice(cursor, token.position);
      result += nextRef.valid ? body.slice(token.position, firstRef.position) + nextRef.value : ErrorType.REF;
      cursor = firstRef.position + firstRef.value.length;
      changed ||= !nextRef.valid || nextRef.value !== firstRef.value;
      i += 2;
      continue;
    }

    if (token.type !== TokenType.CellRef) continue;

    const isRange =
      tokens[i + 1]?.type === TokenType.Colon &&
      tokens[i + 2]?.type === TokenType.CellRef;

    if (isRange) {
      const secondRef = tokens[i + 2];
      const nextFirst = shiftCellRefToken(token.value, rowOffset, colOffset);
      const nextSecond = shiftCellRefToken(secondRef.value, rowOffset, colOffset);

      if (!nextFirst.valid || !nextSecond.valid) {
        result += body.slice(cursor, token.position);
        result += ErrorType.REF;
        cursor = secondRef.position + secondRef.value.length;
        changed = true;
      } else {
        result += body.slice(cursor, token.position);
        result += nextFirst.value;
        cursor = token.position + token.value.length;
        result += body.slice(cursor, secondRef.position);
        result += nextSecond.value;
        cursor = secondRef.position + secondRef.value.length;
        changed ||= nextFirst.value !== token.value || nextSecond.value !== secondRef.value;
      }
      i += 2;
      continue;
    }

    result += body.slice(cursor, token.position);
    const nextRef = shiftCellRefToken(token.value, rowOffset, colOffset);
    result += nextRef.value;
    cursor = token.position + token.value.length;
    changed ||= !nextRef.valid || nextRef.value !== token.value;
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
  if (isNumericValue(value)) return numericToCanonicalString(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (value instanceof SpreadsheetError) return value.toString();
  return "";
}
