import type {AuthoredFormatSource} from "./authored-format-base";
import type { WorksheetProtection } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type { CellStore } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CommandRejection } from "../command-rejection";
import { isProtectedCellEditable } from "./cell-command-protection";

/** Sorting can move values and metadata only through editable cells. Header and
 * total rows outside the validated body do not participate in the permutation. */
export function checkSortProtection(protection: Immutable<WorksheetProtection> | undefined, cells: CellStore<AuthoredCell>,
  body: {readonly topLeft: {readonly row: number; readonly col: number}; readonly bottomRight: {readonly row: number; readonly col: number}},
  budget: CalculationBudget, axes: Pick<AuthoredFormatSource, "rowFormats" | "columnFormats"> = {}): CommandRejection | undefined {
  if (!protection) return undefined;
  const denied = (): CommandRejection => ({status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit sorting this range."});
  if (!protection.permissions.sort) return denied();
  for (let row = body.topLeft.row; row <= body.bottomRight.row; row++) for (let col = body.topLeft.col; col <= body.bottomRight.col; col++)
    if (!isProtectedCellEditable(protection, cells, row, col, budget, axes)) return denied();
  return undefined;
}
