import type {
  CellCoord,
  CellData,
  CellRange,
  NamedRange,
  Worksheet,
} from "@msheet/core/types";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
export { normalizeDocumentColor } from "@msheet/core/document-colors";
import { createReferenceValue, type FormulaResult } from "@msheet/formula/reference-value";

export interface RectBounds {
  topLeft: CellCoord;
  bottomRight: CellCoord;
}

export function normalizeBounds(range: CellRange | RectBounds): RectBounds {
  const start = "start" in range ? range.start : range.topLeft;
  const end = "end" in range ? range.end : range.bottomRight;
  return {
    topLeft: {
      row: Math.min(start.row, end.row),
      col: Math.min(start.col, end.col),
    },
    bottomRight: {
      row: Math.max(start.row, end.row),
      col: Math.max(start.col, end.col),
    },
  };
}

export function normalizeNamedRangeKey(name: string): string {
  return name.trim().toUpperCase();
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
  ) => CellData["value"][][],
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
