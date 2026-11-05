import {formatNumberAsFormulaText} from "@msheet/formula/coercion";
import type {NumericBackend} from "@msheet/core/numeric";
import type { DeepReadonly } from "@msheet/core/readonly";
import { isError } from "@msheet/core/errors";
import {
  isNumericValue,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import type { CellData } from "@msheet/core/types";

export function cellValueToComparableNumber(cell: DeepReadonly<CellData> | undefined): number | null {
  const value = cell?.value ?? null;
  if (typeof value === "number") return Number.isFinite(value) ? value : null;
  if (isNumericValue(value)) {
    const numeric = numericToApproxNumber(value);
    return Number.isFinite(numeric) ? numeric : null;
  }
  return null;
}

export function cellValueToComparableText(cell: DeepReadonly<CellData> | undefined, numeric: NumericBackend): string {
  const value = cell?.value ?? null;
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number") return Number.isFinite(value) ? formatNumberAsFormulaText(numeric.fromNumber(value), numeric) : "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) return formatNumberAsFormulaText(value, numeric);
  if (isError(value)) return value.toString();
  return "";
}

export function cellHasComparableContent(cell: DeepReadonly<CellData> | undefined, numeric: NumericBackend): boolean {
  return cellValueToComparableText(cell, numeric).length > 0;
}
