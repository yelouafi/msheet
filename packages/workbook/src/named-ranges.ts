import type { CellCoord, NamedRange, Worksheet } from "@msheet/core/types";
import { sheetCellKey } from "@msheet/core/cell-address";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { createReferenceValue, type FormulaResult } from "@msheet/formula/reference-value";

const IDENTIFIER_RE = /^[\p{L}_][\p{L}\p{N}_.]*$/u;
const A1_CELL_REF_RE = /^\$?[A-Z]+\$?\d+$/i;

export interface NamedRangeInput {
  sheetId: string;
  start: CellCoord;
  end?: CellCoord;
}

export function normalizeNamedRangeKey(name: string): string {
  return name.trim().toUpperCase();
}

export function isValidNamedRangeName(name: string): boolean {
  const trimmed = name.trim();
  return (
    trimmed.length > 0
    && IDENTIFIER_RE.test(trimmed)
    && !A1_CELL_REF_RE.test(trimmed)
    && trimmed.toUpperCase() !== "TRUE"
    && trimmed.toUpperCase() !== "FALSE"
  );
}

export function normalizeNamedRangeBounds(
  start: CellCoord,
  end: CellCoord = start,
): Pick<NamedRange, "start" | "end"> {
  return {
    start: {
      row: Math.min(start.row, end.row),
      col: Math.min(start.col, end.col),
    },
    end: {
      row: Math.max(start.row, end.row),
      col: Math.max(start.col, end.col),
    },
  };
}

export function createNamedRange(
  name: string,
  input: NamedRangeInput,
): NamedRange {
  const bounds = normalizeNamedRangeBounds(input.start, input.end ?? input.start);
  return {
    name: name.trim(),
    sheetId: input.sheetId,
    start: bounds.start,
    end: bounds.end,
  };
}

export function cloneNamedRanges(
  namedRanges: Record<string, NamedRange>,
): Record<string, NamedRange> {
  const result: Record<string, NamedRange> = {};
  for (const [key, namedRange] of Object.entries(namedRanges)) {
    result[key] = {
      ...namedRange,
      start: { ...namedRange.start },
      end: { ...namedRange.end },
    };
  }
  return result;
}

export function findNamedRangeForBounds(
  namedRanges: Record<string, NamedRange>,
  sheetId: string,
  start: CellCoord,
  end: CellCoord = start,
): NamedRange | undefined {
  const bounds = normalizeNamedRangeBounds(start, end);
  return Object.values(namedRanges).find((namedRange) =>
    namedRange.sheetId === sheetId
    && namedRange.start.row === bounds.start.row
    && namedRange.start.col === bounds.start.col
    && namedRange.end.row === bounds.end.row
    && namedRange.end.col === bounds.end.col,
  );
}

export function getNamedRangeDependencyKeys(
  namedRange: NamedRange | undefined,
  sheets: Record<string, Worksheet>,
): string[] {
  if (!namedRange || !sheets[namedRange.sheetId]) return [];

  const keys: string[] = [];
  for (let row = namedRange.start.row; row <= namedRange.end.row; row += 1) {
    for (let col = namedRange.start.col; col <= namedRange.end.col; col += 1) {
      keys.push(sheetCellKey(namedRange.sheetId, row, col));
    }
  }
  return keys;
}

export function resolveNamedRangeFormulaResult(
  namedRange: NamedRange | undefined,
  sheets: Record<string, Worksheet>,
  getRangeValues: (
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ) => ReturnType<typeof createReferenceValue>["values"],
): FormulaResult | undefined {
  if (!namedRange) return undefined;

  const sheet = sheets[namedRange.sheetId];
  if (!sheet) return new SpreadsheetError(ErrorType.REF);

  const { start, end } = namedRange;
  return createReferenceValue({
    sheet: sheet.name,
    startRow: start.row,
    startCol: start.col,
    height: (end.row - start.row) + 1,
    width: (end.col - start.col) + 1,
    values: getRangeValues(sheet.name, start.row, start.col, end.row, end.col),
  });
}
