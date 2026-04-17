import type { CellValue } from "../engine/core/types";
import { isNumericValue, numericToApproxNumber } from "../engine/numeric";
import { materializeFormulaResult } from "../engine/formula/reference-value";

export function unwrapCellValue(value: CellValue): string | number | boolean | null | object {
  value = materializeFormulaResult(value);
  if (isNumericValue(value)) return numericToApproxNumber(value);
  return value;
}
