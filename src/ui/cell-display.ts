import type { CellData } from "../engine/core/types";
import { isError } from "../engine/core/errors";
import {
  formatNumericForDisplay,
  isNumericValue,
} from "../engine/numeric";

export function formatCellValue(cell: CellData | undefined): string {
  if (!cell) return "";
  const value = cell.value;
  if (value === null || value === undefined) return "";
  if (isError(value)) return value.toString();
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) {
    return formatNumericForDisplay(value, cell.format?.numberFormat);
  }
  return String(value);
}
