import type { CellValue } from "@msheet/core/types";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import {
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/workbook/formula/reference-value";

export function unwrapCellValue(
  value: CellValue | FormulaResult,
): string | number | boolean | null | object {
  const materialized = materializeFormulaResult(value);
  return isNumericValue(materialized)
    ? numericToApproxNumber(materialized)
    : materialized;
}
