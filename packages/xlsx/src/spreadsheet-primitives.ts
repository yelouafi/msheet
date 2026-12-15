export interface SpreadsheetCoord {
  readonly row: number;
  readonly col: number;
}

const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const IDENTIFIER_RE = /^[\p{L}_\\][\p{L}\p{N}_.]*$/u;
const A1_CELL_REF_RE = /^\$?([A-Z]+)\$?(\d+)$/i;
const R1C1_CELL_REF_RE = /^R(?:\[-?\d+\]|\d+)?C(?:\[-?\d+\]|\d+)?$/i;
const TABLE_R1C1_CELL_REF_RE = /^R\d+C\d+$/i;

export function colToLetter(col: number): string {
  let result = "";
  let current = col;
  while (current >= 0) {
    result = String.fromCharCode(65 + (current % 26)) + result;
    current = Math.floor(current / 26) - 1;
  }
  return result;
}

export function letterToCol(letters: string): number {
  let result = 0;
  for (let index = 0; index < letters.length; index += 1) {
    result = result * 26 + (letters.charCodeAt(index) - 64);
  }
  return result - 1;
}

export function coordToLabel(coord: SpreadsheetCoord): string {
  return `${colToLetter(coord.col)}${coord.row + 1}`;
}

export function labelToCoord(label: string): SpreadsheetCoord | null {
  const match = label.match(/^([A-Z]+)(\d+)$/i);
  if (!match) return null;
  return {
    col: letterToCol(match[1]!.toUpperCase()),
    row: Number.parseInt(match[2]!, 10) - 1,
  };
}

function isConcreteA1CellReference(name: string): boolean {
  const match = name.match(A1_CELL_REF_RE);
  if (!match || match[1]!.length > 3) return false;
  const coord = labelToCoord(`${match[1]}${match[2]}`);
  return !!coord
    && coord.row >= 0
    && coord.row < MAX_XLSX_ROWS
    && coord.col >= 0
    && coord.col < MAX_XLSX_COLUMNS;
}

export function isValidXlsxDefinedName(name: string): boolean {
  const trimmed = name.trim();
  const upper = trimmed.toUpperCase();
  return trimmed.length > 0
    && trimmed.length <= 255
    && IDENTIFIER_RE.test(trimmed)
    && !isConcreteA1CellReference(trimmed)
    && !R1C1_CELL_REF_RE.test(trimmed)
    && upper !== "R"
    && upper !== "C"
    && upper !== "TRUE"
    && upper !== "FALSE";
}

export function isValidXlsxTableName(name: string): boolean {
  const trimmed = name.trim();
  const upper = trimmed.toUpperCase();
  return trimmed.length > 0
    && trimmed.length <= 255
    && IDENTIFIER_RE.test(trimmed)
    && !isConcreteA1CellReference(trimmed)
    && !TABLE_R1C1_CELL_REF_RE.test(trimmed)
    && upper !== "R"
    && upper !== "C";
}

export const MAX_XLSX_CUSTOM_COLORS = 18;

export function normalizeXlsxColor(value: string | null | undefined): string | undefined {
  if (typeof value !== "string") return undefined;
  const trimmed = value.trim();
  const shortMatch = trimmed.match(/^#([\da-f]{3})$/i);
  if (shortMatch) {
    const [red, green, blue] = shortMatch[1]!;
    return `#${red}${red}${green}${green}${blue}${blue}`.toLowerCase();
  }
  const fullMatch = trimmed.match(/^#([\da-f]{6})$/i);
  return fullMatch ? `#${fullMatch[1]}`.toLowerCase() : undefined;
}

export function normalizeXlsxCustomColors(
  colors: Iterable<string> | null | undefined,
): string[] {
  const result: string[] = [];
  if (!colors) return result;
  for (const color of colors) {
    const normalized = normalizeXlsxColor(color);
    if (!normalized || result.includes(normalized)) continue;
    result.push(normalized);
    if (result.length >= MAX_XLSX_CUSTOM_COLORS) break;
  }
  return result;
}

export const MAX_XLSX_THREADED_COMMENTS_PER_SHEET = 100_000;
export const MAX_XLSX_THREADED_COMMENT_PERSONS = 100_000;
export const MAX_XLSX_THREADED_COMMENT_MENTIONS = 1_000;
export const MAX_XLSX_THREADED_COMMENT_TEXT_LENGTH = 32_767;

const UUID_RE = /^(?:\{)?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})(?:\})?$/i;
const ISO_TIMESTAMP_RE = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?(?:Z|([+-])(\d{2}):(\d{2}))?$/;

export function normalizeXlsxUuid(value: unknown): string | undefined {
  if (typeof value !== "string") return undefined;
  return value.trim().match(UUID_RE)?.[1]?.toLowerCase();
}

export function normalizeXlsxTimestamp(value: unknown): string | undefined {
  if (typeof value !== "string") return undefined;
  const trimmed = value.trim();
  const match = trimmed.match(ISO_TIMESTAMP_RE);
  if (!match) return undefined;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const hour = Number(match[4]);
  const minute = Number(match[5]);
  const second = Number(match[6]);
  const offsetHour = Number(match[8] ?? 0);
  const offsetMinute = Number(match[9] ?? 0);
  const daysInMonth = new Date(Date.UTC(year, month, 0)).getUTCDate();
  if (
    month < 1
    || month > 12
    || day < 1
    || day > daysInMonth
    || hour > 23
    || minute > 59
    || second > 59
    || offsetHour > 14
    || offsetMinute > 59
    || (offsetHour === 14 && offsetMinute !== 0)
  ) return undefined;
  const timestamp = new Date(/[zZ]|[+-]\d{2}:\d{2}$/.test(trimmed) ? trimmed : `${trimmed}Z`);
  return Number.isFinite(timestamp.getTime()) ? timestamp.toISOString() : undefined;
}

interface ParsedFormulaReference {
  readonly end: number;
  readonly absoluteColumn: boolean;
  readonly column: number;
  readonly absoluteRow: boolean;
  readonly row: number;
}

function parseFormulaReference(expression: string, start: number): ParsedFormulaReference | null {
  const before = expression[start - 1];
  if (before && /[A-Za-z0-9_.]/.test(before)) return null;
  let index = start;
  const absoluteColumn = expression[index] === "$";
  if (absoluteColumn) index += 1;
  const lettersStart = index;
  while (/[A-Za-z]/.test(expression[index] ?? "")) index += 1;
  const letters = expression.slice(lettersStart, index);
  if (letters.length < 1 || letters.length > 3) return null;
  const absoluteRow = expression[index] === "$";
  if (absoluteRow) index += 1;
  const rowStart = index;
  while (/\d/.test(expression[index] ?? "")) index += 1;
  if (rowStart === index || expression[rowStart] === "0") return null;
  const after = expression[index];
  if (after && /[A-Za-z0-9_.]/.test(after)) return null;
  let next = index;
  while (/\s/.test(expression[next] ?? "")) next += 1;
  if (expression[next] === "(" || expression[next] === "!") return null;
  const column = letterToCol(letters.toUpperCase());
  const row = Number.parseInt(expression.slice(rowStart, index), 10) - 1;
  if (column >= MAX_XLSX_COLUMNS || row >= MAX_XLSX_ROWS) return null;
  return { end: index, absoluteColumn, column, absoluteRow, row };
}

function shiftFormulaReference(
  reference: ParsedFormulaReference,
  rowOffset: number,
  colOffset: number,
): string {
  const column = reference.absoluteColumn ? reference.column : reference.column + colOffset;
  const row = reference.absoluteRow ? reference.row : reference.row + rowOffset;
  if (column < 0 || row < 0 || column >= MAX_XLSX_COLUMNS || row >= MAX_XLSX_ROWS) {
    return "#REF!";
  }
  return `${reference.absoluteColumn ? "$" : ""}${colToLetter(column)}${
    reference.absoluteRow ? "$" : ""
  }${row + 1}`;
}

/** Translates relative A1 references while leaving strings, sheet names, and structured refs intact. */
export function translateXlsxFormulaReferences(
  input: string,
  rowOffset: number,
  colOffset: number,
): string {
  if (rowOffset === 0 && colOffset === 0) return input;
  let result = "";
  let index = 0;
  while (index < input.length) {
    const char = input[index]!;
    if (char === '"' || char === "'") {
      const quote = char;
      const start = index;
      index += 1;
      while (index < input.length) {
        if (input[index] !== quote) {
          index += 1;
        } else if (input[index + 1] === quote) {
          index += 2;
        } else {
          index += 1;
          break;
        }
      }
      result += input.slice(start, index);
      continue;
    }
    if (char === "[") {
      const start = index;
      index += 1;
      while (index < input.length && input[index] !== "]") index += 1;
      if (input[index] === "]") index += 1;
      result += input.slice(start, index);
      continue;
    }
    const axes = /[$A-Za-z0-9]/.test(char) && !/[A-Za-z0-9_.]/.test(input[index - 1] ?? "")
      ? input.slice(index).match(/^(?:(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})|(\$?)([1-9]\d{0,6}):(\$?)([1-9]\d{0,6}))(?![A-Za-z0-9_.(!$:])/)
      : null;
    const inside = axes && (axes[2] !== undefined
      ? Math.max(letterToCol(axes[2].toUpperCase()), letterToCol(axes[4]!.toUpperCase())) < MAX_XLSX_COLUMNS
      : Math.max(Number(axes[6]), Number(axes[8])) <= MAX_XLSX_ROWS);
    if (axes && inside) {
      // Whole columns (A:A) and whole rows (1:1) shift along their own axis only.
      const columns = axes[2] !== undefined;
      const shift = (absolute: string, value: string) => {
        const position = columns ? letterToCol(value.toUpperCase()) : Number.parseInt(value, 10) - 1;
        const next = absolute ? position : position + (columns ? colOffset : rowOffset);
        return next < 0 || next >= (columns ? MAX_XLSX_COLUMNS : MAX_XLSX_ROWS) ? null
          : `${absolute}${columns ? colToLetter(next) : next + 1}`;
      };
      const start = columns ? shift(axes[1]!, axes[2]!) : shift(axes[5]!, axes[6]!);
      const end = columns ? shift(axes[3]!, axes[4]!) : shift(axes[7]!, axes[8]!);
      result += start === null || end === null ? "#REF!" : `${start}:${end}`;
      index += axes[0].length;
      continue;
    }
    const reference = (char === "$" || /[A-Za-z]/.test(char))
      ? parseFormulaReference(input, index)
      : null;
    if (!reference) {
      result += char;
      index += 1;
      continue;
    }
    result += shiftFormulaReference(reference, rowOffset, colOffset);
    index = reference.end;
  }
  return result;
}
