import type { NamedRange, Worksheet } from "@msheet/core/types";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { createReferenceValue, type FormulaResult } from "@msheet/formula/reference-value";

export {
  cloneNamedRanges,
  createNamedRange,
  findNamedRangeForBounds,
  getNamedRangeDependencyKeys,
  isValidNamedRangeName,
  normalizeNamedRangeBounds,
  normalizeNamedRangeKey,
} from "@msheet/core/named-ranges";
export type { NamedRangeInput } from "@msheet/core/named-ranges";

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
