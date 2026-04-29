import type { CellValue } from "@msheet/engine/core/types";
import { isNumericValue, numericToApproxNumber } from "@msheet/engine/numeric";
import { materializeFormulaResult, type FormulaResult } from "@msheet/engine/formula/reference-value";

export function unwrapCellValue(value: CellValue | FormulaResult): string | number | boolean | null | object {
  value = materializeFormulaResult(value);
  if (isNumericValue(value)) return numericToApproxNumber(value);
  return value;
}
