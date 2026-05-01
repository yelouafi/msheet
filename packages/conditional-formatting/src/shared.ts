import type {
  CellValue,
  NamedRange,
  Worksheet,
} from "@msheet/core/types";
export { normalizeBounds } from "@msheet/core/bounds";
export type { RectBounds } from "@msheet/core/bounds";
export { normalizeDocumentColor } from "@msheet/core/document-colors";
export { normalizeNamedRangeKey } from "@msheet/core/named-ranges";
import {
  resolveNamedRangeFormulaResult as resolveFormulaNamedRangeFormulaResult,
} from "@msheet/formula/grid-runtime";
import type { FormulaResult } from "@msheet/formula/reference-value";

export function resolveNamedRangeFormulaResult(
  namedRange: NamedRange | undefined,
  sheets: Record<string, Worksheet>,
  getRangeValues: (
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ) => CellValue[][],
): FormulaResult | undefined {
  return resolveFormulaNamedRangeFormulaResult(namedRange, sheets, getRangeValues);
}
