import type { CellValue } from "../engine/core/types";
import { isNumericValue, numericToApproxNumber } from "../engine/numeric";

export function unwrapCellValue(value: CellValue): string | number | boolean | null | object {
  if (isNumericValue(value)) return numericToApproxNumber(value);
  return value;
}
