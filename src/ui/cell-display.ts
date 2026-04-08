import type { CellData } from "../engine/core/types";
import { isError } from "../engine/core/errors";

export function formatCellValue(cell: CellData | undefined): string {
  if (!cell) return "";
  const value = cell.value;
  if (value === null || value === undefined) return "";
  if (isError(value)) return value.toString();
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") {
    if (cell.format?.numberFormat) {
      return value.toLocaleString();
    }
    return String(value);
  }
  return String(value);
}
