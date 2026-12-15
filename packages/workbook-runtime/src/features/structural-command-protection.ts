import type { SelectionRange } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredSheet } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CommandRejection } from "../command-rejection";

import { checkEditableRangeProtection } from "./editable-range-protection";

/** Authorize against the source snapshot, before moving cells or editable ranges.
 * Deletion needs both axis permission and editable coverage of the entire band,
 * including default-locked blank cells. Password ranges are not access grants. */
export function checkStructuralCommandProtection(sheet: Immutable<Pick<AuthoredSheet, "protection" | "cells" | "gridRows" | "gridCols" | "rowFormats" | "columnFormats">>,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget): CommandRejection | undefined {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  const band: SelectionRange = {start: {row: 0, col: 0}, end: {row: sheet.gridRows - 1, col: sheet.gridCols - 1}};
  band.start[axis] = splice.index; band.end[axis] = splice.index + splice.count - 1;
  return checkStructuralRangeProtection(sheet, axis, splice.kind, band, budget);
}

/** Axis permission and original editable coverage for structural bands. */
export function checkStructuralRangeProtection(sheet: Immutable<Pick<AuthoredSheet, "protection" | "cells" | "gridRows" | "gridCols" | "rowFormats" | "columnFormats">>,
  axis: "row" | "col", kind: "insert" | "delete", band: Immutable<SelectionRange>, budget: CalculationBudget): CommandRejection | undefined {
  const protection = sheet.protection;
  if (!protection) return undefined;
  const permission = axis === "row" ? kind === "insert" ? "insertRows" : "deleteRows"
    : kind === "insert" ? "insertColumns" : "deleteColumns";
  const denied = (): CommandRejection => ({status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit this structural edit."});
  budget.charge("maxCellReads", 1);
  if (!protection.permissions[permission]) return denied();
  if (kind === "insert") return undefined;
  return checkEditableRangeProtection(sheet, band, budget);
}
