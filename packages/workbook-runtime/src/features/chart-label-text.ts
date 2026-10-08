import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type { WorkbookCellSnapshot } from "../model/reference-read";
import { restoreValue } from "../model/value";

/** Spreadsheet label semantics shared by source headers and explicit labels. */
export function chartLabelText(cell: WorkbookCellSnapshot | null | undefined): string | undefined {
  if (!cell) return undefined;
  const value = restoreValue(cell.value);
  if (typeof value === "string" && value.trim()) return value.trim();
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) return String(numericToApproxNumber(value));
  return cell.input.trim() || undefined;
}
